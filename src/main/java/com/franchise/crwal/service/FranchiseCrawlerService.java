package com.franchise.crwal.service;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jsoup.Connection;
import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.nodes.Element;
import org.jsoup.select.Elements;
import org.springframework.stereotype.Service;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.*;
import java.util.concurrent.*;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

@Service
public class FranchiseCrawlerService {

    private static final String LIST_URL =
            "https://franchise.ftc.go.kr/mnu/00013/program/userRqst/list.do";

    private static final String DETAIL_BASE =
            "https://franchise.ftc.go.kr/mnu/00013/program/userRqst/view.do?encFirMstSn=";

    /** 화면에서 pageUnit 변경 가능하면 50 또는 100 으로 올려서 페이지 수 줄이기 */
    private static final String PAGE_UNIT = "10";

    /** 목록 병렬 요청 스레드 개수 */
    private static final int LIST_PARALLELISM = 6;

    /**
     * 상세는 WAF/봇탐지에 걸리기 쉬워서 낮게(1~2 권장)
     * 대부분 406이면 여기부터 낮추는 게 정답
     */
    private static final int DETAIL_PARALLELISM = 2;

    /** Jsoup 타임아웃 (ms) */
    private static final int TIMEOUT_MS = 30_000;

    /** 요청 리트라이 횟수 */
    private static final int MAX_RETRY = 3;

    /** 일반 리트라이 사이 대기(ms) */
    private static final int RETRY_SLEEP_MS = 1_500;

    /** 406일 때 백오프(ms) */
    private static final int RETRY_406_BASE_SLEEP_MS = 4_000;

    /** pageIndex 파싱 실패 시 사용할 최대 페이지 힌트 */
    private static final int FALLBACK_TOTAL_PAGES = 1300;

    /** LIST 요청 간 랜덤 지연 (ms) */
    private static final int LIST_MIN_JITTER_MS = 50;
    private static final int LIST_MAX_JITTER_MS = 250;

    /** DETAIL 요청 간 랜덤 지연 (ms) — “사람처럼” */
    private static final int DETAIL_MIN_JITTER_MS = 500;
    private static final int DETAIL_MAX_JITTER_MS = 1500;

    /** User-Agent */
    private static final String UA =
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36";

    /**
     * 한 페이지의 데이터 구조
     * - 목록: 번호/상호/영업표지/대표자/업종/최초등록일 + detailUrl
     * - 상세: 대표번호(repPhone)
     */
    private record FranchiseRow(
            String no,
            String shop,
            String sign,
            String owner,
            String type,
            String firstRegDate,
            String detailUrl,
            String repPhone
    ) { }

    /** 세션 유지용 쿠키 저장소 (병렬 접근 대비) */
    private final Map<String, String> cookies = new ConcurrentHashMap<>();

    public byte[] crawlAndExport() {

        ExecutorService listExecutor = Executors.newFixedThreadPool(LIST_PARALLELISM);
        ExecutorService detailExecutor = Executors.newFixedThreadPool(DETAIL_PARALLELISM);

        try (Workbook workbook = new XSSFWorkbook();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            // 1) 1페이지 먼저: 쿠키 확보 + 총 페이지 수 추정
            Document firstDoc = fetchListPageWithRetry(1);
            if (firstDoc == null) {
                throw new RuntimeException("1페이지 크롤링 실패: 응답 없음");
            }

            int totalPages = resolveTotalPages(firstDoc);
            System.out.println("총 페이지 수 추정: " + totalPages);

            // 2) 목록 페이지 병렬 크롤링 (detailUrl까지 수집)
            Map<Integer, List<FranchiseRow>> pageDataMap = new ConcurrentHashMap<>();
            pageDataMap.put(1, parseListPage(firstDoc, 1));

            List<Callable<Void>> listTasks = new ArrayList<>(Math.max(0, totalPages - 1));
            AtomicInteger listDone = new AtomicInteger(1);

            for (int page = 2; page <= totalPages; page++) {
                final int p = page;
                listTasks.add(() -> {
                    Document doc = fetchListPageWithRetry(p);
                    if (doc == null) {
                        throw new RuntimeException("LIST page=" + p + " 크롤링 실패 (응답 없음)");
                    }
                    pageDataMap.put(p, parseListPage(doc, p));

                    int d = listDone.incrementAndGet();
                    if (d % 50 == 0 || d == totalPages) {
                        System.out.println("list progress: " + d + "/" + totalPages);
                    }
                    return null;
                });
            }

            List<Future<Void>> listFutures = listExecutor.invokeAll(listTasks);
            for (Future<Void> f : listFutures) {
                try {
                    f.get();
                } catch (ExecutionException ee) {
                    throw new RuntimeException("목록 크롤링 중 실패: " + ee.getCause().getMessage(), ee.getCause());
                }
            }

            // 3) 상세 페이지(대표번호) 크롤링
            //    - 같은 detailUrl 중복 요청 방지 캐시
            ConcurrentHashMap<String, String> repPhoneCache = new ConcurrentHashMap<>();

            List<Callable<Void>> detailTasks = new ArrayList<>();
            for (int page = 1; page <= totalPages; page++) {
                List<FranchiseRow> rows = pageDataMap.getOrDefault(page, Collections.emptyList());
                for (int i = 0; i < rows.size(); i++) {
                    final int p = page;
                    final int idx = i;

                    detailTasks.add(() -> {
                        FranchiseRow r = pageDataMap.get(p).get(idx);
                        String url = nvl(r.detailUrl());

                        if (url.isBlank() || url.toLowerCase().startsWith("javascript")) {
                            return null;
                        }

                        // 캐시 우선
                        String cached = repPhoneCache.get(url);
                        if (cached != null) {
                            pageDataMap.get(p).set(idx, new FranchiseRow(
                                    r.no(), r.shop(), r.sign(), r.owner(), r.type(),
                                    r.firstRegDate(), r.detailUrl(), cached
                            ));
                            return null;
                        }

                        Document detailDoc = fetchDetailPageWithRetry(url);
                        if (detailDoc == null) {
                            repPhoneCache.put(url, "");
                            pageDataMap.get(p).set(idx, new FranchiseRow(
                                    r.no(), r.shop(), r.sign(), r.owner(), r.type(),
                                    r.firstRegDate(), r.detailUrl(), ""
                            ));
                            return null;
                        }

                        String repPhone = parseRepPhone(detailDoc);
                        repPhoneCache.put(url, repPhone);

                        pageDataMap.get(p).set(idx, new FranchiseRow(
                                r.no(), r.shop(), r.sign(), r.owner(), r.type(),
                                r.firstRegDate(), r.detailUrl(), repPhone
                        ));
                        return null;
                    });
                }
            }

            List<Future<Void>> detailFutures = detailExecutor.invokeAll(detailTasks);
            for (Future<Void> f : detailFutures) {
                try {
                    f.get();
                } catch (ExecutionException ee) {
                    throw new RuntimeException("상세 크롤링 중 실패: " + ee.getCause().getMessage(), ee.getCause());
                }
            }

            // 4) 엑셀 작성
            Sheet sheet = workbook.createSheet("가맹점 목록");
            createHeaderRow(sheet);

            int rowIndex = 1;
            for (int page = 1; page <= totalPages; page++) {
                List<FranchiseRow> rows = pageDataMap.getOrDefault(page, Collections.emptyList());
                for (FranchiseRow r : rows) {
                    Row excelRow = sheet.createRow(rowIndex++);
                    int col = 0;
                    excelRow.createCell(col++).setCellValue(nvl(r.no()));
                    excelRow.createCell(col++).setCellValue(nvl(r.shop()));
                    excelRow.createCell(col++).setCellValue(nvl(r.sign()));
                    excelRow.createCell(col++).setCellValue(nvl(r.owner()));
                    excelRow.createCell(col++).setCellValue(nvl(r.type()));
                    excelRow.createCell(col++).setCellValue(nvl(r.firstRegDate()));
                    excelRow.createCell(col++).setCellValue(nvl(r.repPhone())); // 대표번호
                    // 디버깅용(원하면 제거)
                    excelRow.createCell(col++).setCellValue(nvl(r.detailUrl()));
                }
            }

            for (int i = 0; i < 8; i++) {
                sheet.autoSizeColumn(i);
            }

            workbook.write(out);
            return out.toByteArray();

        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
            throw new RuntimeException("크롤링이 인터럽트되었습니다.", e);
        } catch (Exception e) {
            throw new RuntimeException("크롤링/엑셀 생성 중 오류: " + e.getMessage(), e);
        } finally {
            listExecutor.shutdownNow();
            detailExecutor.shutdownNow();
        }
    }

    // --------------------------------------------------------------------------------------------
    // LIST: total page / parse
    // --------------------------------------------------------------------------------------------

    private int resolveTotalPages(Document doc) {
        int maxPage = 1;
        Pattern pattern = Pattern.compile("pageIndex=(\\d+)");
        for (Element a : doc.select("a[href*='pageIndex=']")) {
            String href = a.attr("href");
            Matcher m = pattern.matcher(href);
            if (m.find()) {
                int page = Integer.parseInt(m.group(1));
                if (page > maxPage) maxPage = page;
            }
        }
        if (maxPage == 1) {
            System.out.println("페이지 링크 파싱 실패. fallback=" + FALLBACK_TOTAL_PAGES);
            return FALLBACK_TOTAL_PAGES;
        }
        return maxPage;
    }

    private List<FranchiseRow> parseListPage(Document doc, int page) {
        Element table = findTargetTable(doc);
        if (table == null) {
            throw new RuntimeException("LIST page=" + page + " 목록 테이블을 찾지 못했습니다.");
        }

        Map<String, Integer> colIdx = resolveColumnIndex(table);

        Integer noIdx      = colIdx.get("번호");
        Integer shopIdx    = colIdx.get("상호");
        Integer signIdx    = colIdx.get("영업표지");
        Integer ownerIdx   = colIdx.get("대표자");
        Integer typeIdx    = colIdx.get("업종");
        Integer regDateIdx = colIdx.get("최초등록일");

        if (noIdx == null || shopIdx == null || signIdx == null
                || ownerIdx == null || typeIdx == null || regDateIdx == null) {
            throw new RuntimeException("LIST page=" + page + " 헤더 매핑 실패: " + colIdx);
        }

        Elements rows = table.select("tbody tr");
        List<FranchiseRow> result = new ArrayList<>(rows.size());

        for (Element tr : rows) {
            Elements tds = tr.select("td");
            if (tds.isEmpty()) continue;
            if (tds.size() == 1 && tr.text().contains("자료가 없습니다")) continue;

            int maxIdx = max(noIdx, shopIdx, signIdx, ownerIdx, typeIdx, regDateIdx);
            if (tds.size() <= maxIdx) continue;

            String no        = tds.get(noIdx).text().trim();
            String shop      = tds.get(shopIdx).text().trim();
            String sign      = tds.get(signIdx).text().trim();
            String owner     = tds.get(ownerIdx).text().trim();
            String type      = tds.get(typeIdx).text().trim();
            String firstDate = tds.get(regDateIdx).text().trim();

            Element a = tds.get(shopIdx).selectFirst("a");
            String detailUrl = buildDetailUrlFromRow(tr, a);

            if (no.isEmpty() && shop.isEmpty()) continue;

            result.add(new FranchiseRow(
                    no, shop, sign, owner, type, firstDate,
                    detailUrl,
                    ""
            ));
        }

        if (!result.isEmpty()) {
            System.out.println("LIST page=" + page + " rows=" + result.size() + " sampleDetail=" + result.get(0).detailUrl());
        } else {
            System.out.println("LIST page=" + page + " rows=0");
        }

        return result;
    }

    private int max(Integer... vals) {
        int m = Integer.MIN_VALUE;
        for (Integer v : vals) m = Math.max(m, v);
        return m;
    }

    private Element findTargetTable(Document doc) {
        for (Element table : doc.select("table")) {
            Elements ths = table.select("thead tr th");
            if (ths.isEmpty()) continue;

            Set<String> headers = new HashSet<>();
            for (Element th : ths) {
                String h = normalizeHeader(th.text());
                if (!h.isEmpty()) headers.add(h);
            }

            if (headers.contains("번호")
                    && headers.contains("상호")
                    && headers.contains("영업표지")
                    && headers.contains("대표자")
                    && headers.contains("업종")
                    && headers.contains("최초등록일")) {
                return table;
            }
        }
        return null;
    }

    private Map<String, Integer> resolveColumnIndex(Element table) {
        Map<String, Integer> map = new HashMap<>();
        Elements ths = table.select("thead tr th");
        for (int i = 0; i < ths.size(); i++) {
            String name = normalizeHeader(ths.get(i).text());
            if (!name.isEmpty()) map.put(name, i);
        }
        return map;
    }

    private String normalizeHeader(String s) {
        if (s == null) return "";
        s = s.replace("\u00A0", " ").trim();
        if (s.equals("등록일")) return "최초등록일";
        if (s.equals("최초 등록일")) return "최초등록일";
        return s;
    }

    // --------------------------------------------------------------------------------------------
    // DETAIL URL builder (javascript:void(0) 대응 + enc 인코딩(+ 보존))
    // --------------------------------------------------------------------------------------------

    private String buildDetailUrlFromRow(Element tr, Element a) {
        // 1) href가 view.do면 그대로 사용
        if (a != null) {
            String href = nvl(a.attr("href")).trim();
            if (!href.isBlank() && href.contains("view.do")) {
                String abs = a.absUrl("href");
                return abs.isBlank() ? href : abs;
            }
        }

        // 2) onclick에서 encFirMstSn 추출
        String onclick = (a == null) ? "" : nvl(a.attr("onclick"));
        String enc = extractEncFromJs(onclick);
        if (!enc.isBlank()) return DETAIL_BASE + urlEncodeForQueryValue(enc);

        // 3) tr 전체 HTML에서 다시 탐색
        String trHtml = (tr == null) ? "" : tr.outerHtml();
        enc = extractEncFromJs(trHtml);
        if (!enc.isBlank()) return DETAIL_BASE + urlEncodeForQueryValue(enc);

        return "";
    }

    private String extractEncFromJs(String s) {
        if (s == null) return "";

        // 1) encFirMstSn= 로 직접 박힌 케이스
        Matcher m1 = Pattern.compile("encFirMstSn\\s*=\\s*([^'\"\\s)&]+)").matcher(s);
        if (m1.find()) {
            return urlDecodeSafe(m1.group(1));
        }

        // 2) 따옴표 문자열: 'F4rg5ILZP/DbLRBWfCk2Xg=='
        Matcher m2 = Pattern.compile("['\"]([A-Za-z0-9+/=%]+)['\"]").matcher(s);
        if (m2.find()) {
            return urlDecodeSafe(m2.group(1));
        }

        // 3) 퍼센트 인코딩 포함 허용
        Matcher m3 = Pattern.compile("['\"]([A-Za-z0-9%+/=]+)['\"]").matcher(s);
        if (m3.find()) {
            return urlDecodeSafe(m3.group(1));
        }

        return "";
    }

    /** + 보존을 위해 URLEncoder 결과의 +를 %2B로 강제 치환 */
    private String urlEncodeForQueryValue(String s) {
        if (s == null) return "";
        try {
            String enc = java.net.URLEncoder.encode(s, java.nio.charset.StandardCharsets.UTF_8);
            return enc.replace("+", "%2B");
        } catch (Exception e) {
            return s;
        }
    }

    private String urlDecodeSafe(String s) {
        try {
            return java.net.URLDecoder.decode(s, java.nio.charset.StandardCharsets.UTF_8);
        } catch (Exception e) {
            return s;
        }
    }

    // --------------------------------------------------------------------------------------------
    // HTTP: list + detail (쿠키 공유 + retry + 406 세션리프레시/백오프)
    // --------------------------------------------------------------------------------------------

    private Document fetchListPageWithRetry(int page) {
        for (int attempt = 1; attempt <= MAX_RETRY; attempt++) {
            try {
                listJitterSleep();
                Document doc = fetchListPage(page);
                if (findTargetTable(doc) == null) {
                    throw new IOException("정상 목록 페이지가 아님(테이블 미발견). title=" + doc.title());
                }
                return doc;
            } catch (Exception e) {
                System.err.println("LIST page=" + page + " attempt=" + attempt + " 실패: " + e.getMessage());
                if (attempt == MAX_RETRY) return null;
                sleepRetry(RETRY_SLEEP_MS);
            }
        }
        return null;
    }

    private Document fetchListPage(int page) throws IOException {
        Connection conn = Jsoup.connect(LIST_URL)
                .userAgent(UA)
                .referrer("https://franchise.ftc.go.kr/")
                .timeout(TIMEOUT_MS)
                .method(Connection.Method.GET)
                .ignoreHttpErrors(true)
                .followRedirects(true)
                .cookies(cookies)
                .data("searchCondition", "")
                .data("searchKeyword", "")
                .data("column", "")
                .data("selUpjong", "")
                .data("selIndus", "")
                .data("pageUnit", PAGE_UNIT)
                .data("pageIndex", String.valueOf(page))
                .header("Accept", "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8")
                .header("Accept-Language", "ko-KR,ko;q=0.9,en;q=0.8");

        Connection.Response res = conn.execute();
        cookies.putAll(res.cookies());

        if (res.statusCode() >= 400) {
            throw new IOException("HTTP " + res.statusCode() + " (" + res.statusMessage() + ")");
        }

        return res.parse();
    }

    private Document fetchDetailPageWithRetry(String detailUrl) {
        for (int attempt = 1; attempt <= MAX_RETRY; attempt++) {
            try {
                detailJitterSleep();
                return fetchDetailPage(detailUrl);

            } catch (Exception e) {
                String msg = e.getMessage() == null ? "" : e.getMessage();
                System.err.println("DETAIL url=" + detailUrl + " attempt=" + attempt + " 실패: " + msg);

                // ★ 406이면 “세션 리프레시 + 백오프” 후 재시도
                if (msg.contains("406")) {
                    sleepRetry(RETRY_406_BASE_SLEEP_MS * attempt);
                    try {
                        fetchListPageWithRetry(1); // 쿠키 갱신 시도
                    } catch (Exception ignored) { }
                } else {
                    sleepRetry(RETRY_SLEEP_MS);
                }
            }
        }
        return null;
    }

    private Document fetchDetailPage(String detailUrl) throws IOException {
        Connection conn = Jsoup.connect(detailUrl)
                .userAgent(UA)
                .referrer(LIST_URL)
                .timeout(TIMEOUT_MS)
                .method(Connection.Method.GET)
                .ignoreHttpErrors(true)
                .followRedirects(true)
                .cookies(cookies)
                .header("Accept", "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8")
                .header("Accept-Language", "ko-KR,ko;q=0.9,en;q=0.8");

        Connection.Response res = conn.execute();
        cookies.putAll(res.cookies());

        int status = res.statusCode();
        if (status >= 400) {
            throw new IOException("DETAIL HTTP " + status + " (" + res.statusMessage() + ")");
        }

        return res.parse();
    }

    private void sleepRetry(long ms) {
        try {
            Thread.sleep(ms);
        } catch (InterruptedException ignored) {
            Thread.currentThread().interrupt();
        }
    }

    private void listJitterSleep() {
        int jitter = ThreadLocalRandom.current().nextInt(LIST_MIN_JITTER_MS, LIST_MAX_JITTER_MS + 1);
        try { Thread.sleep(jitter); } catch (InterruptedException e) { Thread.currentThread().interrupt(); }
    }

    private void detailJitterSleep() {
        int jitter = ThreadLocalRandom.current().nextInt(DETAIL_MIN_JITTER_MS, DETAIL_MAX_JITTER_MS + 1);
        try { Thread.sleep(jitter); } catch (InterruptedException e) { Thread.currentThread().interrupt(); }
    }

    // --------------------------------------------------------------------------------------------
    // DETAIL: 대표번호 파싱 (스샷 구조 기준: td[headers=ceoHp])
    // --------------------------------------------------------------------------------------------

    private String parseRepPhone(Document doc) {
        Element td = doc.selectFirst("td[headers=ceoHp]");
        if (td != null) {
            String normalized = normalizePhone(td.text());
            if (!normalized.isBlank()) return normalized;
        }
        return normalizePhone(extractPhoneByRegex(doc.text()));
    }

    private String normalizePhone(String v) {
        if (v == null) return "";
        v = v.replace('\u00A0', ' '); // nbsp
        v = v.trim();
        if (v.isEmpty()) return "";

        v = v.replaceAll("\\s+", " ").trim();
        v = v.replaceAll("\\s*-\\s*", "-");
        v = v.replaceAll("[^0-9\\-]", "");
        v = v.replaceAll("\\-+", "-").trim();
        v = v.replaceAll("^\\-+", "");
        return v.trim();
    }

    private String extractPhoneByRegex(String text) {
        if (text == null) return "";

        // 콜센터형: 1522-3748 / 1588-0000
        Matcher m1 = Pattern.compile("\\b(1\\d{3})\\s*[- ]\\s*(\\d{4})\\b").matcher(text);
        if (m1.find()) return m1.group(1) + "-" + m1.group(2);

        // 일반: 02-123-4567 / 010-1234-5678
        Matcher m2 = Pattern.compile("\\b(0\\d{1,2})\\s*[- )]\\s*(\\d{3,4})\\s*[- ]\\s*(\\d{4})\\b").matcher(text);
        if (m2.find()) return m2.group(1) + "-" + m2.group(2) + "-" + m2.group(3);

        return "";
    }

    // --------------------------------------------------------------------------------------------
    // Excel
    // --------------------------------------------------------------------------------------------

    private void createHeaderRow(Sheet sheet) {
        Row r = sheet.createRow(0);
        r.createCell(0).setCellValue("번호");
        r.createCell(1).setCellValue("상호");
        r.createCell(2).setCellValue("영업표지");
        r.createCell(3).setCellValue("대표자");
        r.createCell(4).setCellValue("업종");
        r.createCell(5).setCellValue("최초등록일");
        r.createCell(6).setCellValue("대표번호");
        r.createCell(7).setCellValue("상세URL"); // 디버깅용(원하면 제거)
    }

    private String nvl(String s) {
        return s == null ? "" : s;
    }
}
