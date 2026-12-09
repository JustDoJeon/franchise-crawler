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
public class FranchiseCrawlerTempService {

    private static final String LIST_URL =
            "https://franchise.ftc.go.kr/mnu/00013/program/userRqst/list.do";

    /** 화면에서 pageUnit 변경 가능하면 50 또는 100 으로 올려서 페이지 수 줄이기 */
    private static final String PAGE_UNIT = "10";

    /** 병렬 요청 스레드 개수 (너무 높이면 서버에 부담/차단 가능) */
    private static final int PARALLELISM = 6;

    /** Jsoup 타임아웃 (ms) */
    private static final int TIMEOUT_MS = 30_000;

    /** 페이지 요청 리트라이 횟수 */
    private static final int MAX_RETRY = 3;

    /** 리트라이 사이 대기(ms) */
    private static final int RETRY_SLEEP_MS = 1_500;

    /** pageIndex 파싱 실패 시 사용할 최대 페이지 힌트 */
    private static final int FALLBACK_TOTAL_PAGES = 1300;

    /** 서버 부담 완화를 위한 요청 간 랜덤 지연 (ms) */
    private static final int MIN_JITTER_MS = 50;
    private static final int MAX_JITTER_MS = 250;

    /** 한 페이지의 데이터 구조 (★ 최초등록일 포함) */
    private record FranchiseRow(
            String no,
            String shop,
            String sign,
            String owner,
            String type,
            String firstRegDate
    ) { }

    /**
     * 개선 포인트
     * 1) 세션 쿠키 공유: 첫 요청에서 받은 쿠키를 이후 요청에 붙여 pageIndex 정상 동작
     * 2) 헤더 기반 컬럼 인덱스 매핑: td 인덱스 밀려도 정확히 매핑
     * 3) 정상 페이지 검증: 테이블 미발견/차단 페이지면 예외 -> retry
     */
    public byte[] crawlAndExport() {

        ExecutorService executor = Executors.newFixedThreadPool(PARALLELISM);

        try (Workbook workbook = new XSSFWorkbook();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            // 1) 1페이지 먼저: 쿠키 확보 + 총 페이지 수 추정
            Document firstDoc = fetchPageWithRetry(1);
            if (firstDoc == null) {
                throw new RuntimeException("1페이지 크롤링 실패: 응답 없음");
            }

            int totalPages = resolveTotalPages(firstDoc);
            System.out.println("총 페이지 수 추정: " + totalPages);

            // 2) 1페이지 데이터 파싱
            Map<Integer, List<FranchiseRow>> pageDataMap = new ConcurrentHashMap<>();
            pageDataMap.put(1, parsePage(firstDoc, 1));

            // 3) 2페이지 ~ totalPages 병렬 크롤링
            List<Callable<Void>> tasks = new ArrayList<>(Math.max(0, totalPages - 1));
            AtomicInteger done = new AtomicInteger(1);

            for (int page = 2; page <= totalPages; page++) {
                final int p = page;
                tasks.add(() -> {
                    Document doc = fetchPageWithRetry(p);
                    if (doc == null) {
                        throw new RuntimeException("page=" + p + " 크롤링 실패 (응답 없음)");
                    }
                    pageDataMap.put(p, parsePage(doc, p));

                    int d = done.incrementAndGet();
                    if (d % 50 == 0 || d == totalPages) {
                        System.out.println("progress: " + d + "/" + totalPages);
                    }
                    return null;
                });
            }

            List<Future<Void>> futures = executor.invokeAll(tasks);

            // 4) 작업 실패 감지
            for (Future<Void> f : futures) {
                try {
                    f.get();
                } catch (ExecutionException ee) {
                    throw new RuntimeException("크롤링 중 실패 발생: " + ee.getCause().getMessage(), ee.getCause());
                }
            }

            // 5) 엑셀 작성 (페이지 순서대로)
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
                    excelRow.createCell(col++).setCellValue(nvl(r.firstRegDate())); // ★ 최초등록일
                }
            }

            for (int i = 0; i < 6; i++) {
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
            executor.shutdownNow();
        }
    }

    private String nvl(String s) {
        return s == null ? "" : s;
    }

    // --------------------------------------------------------------------------------------------
    // Page resolve / parse
    // --------------------------------------------------------------------------------------------

    /** 총 페이지 수 추정: 1페이지 HTML의 pageIndex 링크에서 최대값 뽑기 */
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

    /** 한 페이지 HTML → FranchiseRow 리스트로 파싱 (헤더 기반 인덱스 매핑, ★최초등록일 포함) */
    private List<FranchiseRow> parsePage(Document doc, int page) {
        Element table = findTargetTable(doc);
        if (table == null) {
            throw new RuntimeException("page=" + page + " 에서 테이블 구조를 찾지 못했습니다.");
        }

        Map<String, Integer> colIdx = resolveColumnIndex(table);

        Integer noIdx      = colIdx.get("번호");
        Integer shopIdx    = colIdx.get("상호");
        Integer signIdx    = colIdx.get("영업표지");
        Integer ownerIdx   = colIdx.get("대표자");
        Integer typeIdx    = colIdx.get("업종");
        Integer regDateIdx = colIdx.get("최초등록일"); // ★ 추가

        if (noIdx == null || shopIdx == null || signIdx == null
                || ownerIdx == null || typeIdx == null || regDateIdx == null) {
            throw new RuntimeException("page=" + page + " 헤더 매핑 실패: " + colIdx);
        }

        Elements rows = table.select("tbody tr");
        List<FranchiseRow> result = new ArrayList<>(rows.size());

        for (Element tr : rows) {
            Elements tds = tr.select("td");
            if (tds.isEmpty()) continue;

            // "자료가 없습니다" 같은 케이스 방어
            if (tds.size() == 1) {
                String txt = tr.text();
                if (txt != null && txt.contains("자료가 없습니다")) {
                    continue;
                }
            }

            int maxIdx = max(noIdx, shopIdx, signIdx, ownerIdx, typeIdx, regDateIdx);
            if (tds.size() <= maxIdx) {
                // 컬럼 수가 맞지 않으면 스킵 (페이지 구조가 다르거나 차단/오류 페이지 가능)
                continue;
            }

            String no        = tds.get(noIdx).text().trim();
            String shop      = tds.get(shopIdx).text().trim();
            String sign      = tds.get(signIdx).text().trim();
            String owner     = tds.get(ownerIdx).text().trim();
            String type      = tds.get(typeIdx).text().trim();
            String firstDate = tds.get(regDateIdx).text().trim(); // ★ 최초등록일

            if (no.isEmpty() && shop.isEmpty()) continue;

            result.add(new FranchiseRow(no, shop, sign, owner, type, firstDate));
        }

        System.out.println("page=" + page + " rows=" + result.size());
        return result;
    }

    private int max(Integer... vals) {
        int m = Integer.MIN_VALUE;
        for (Integer v : vals) m = Math.max(m, v);
        return m;
    }

    /**
     * 타겟 테이블 찾기
     * - 단순 contains가 아니라, th 텍스트 집합이 필수 컬럼을 포함하는지로 판별
     * - ★ 최초등록일 포함
     */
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
                    && headers.contains("최초등록일")) { // ★ 추가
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
            if (!name.isEmpty()) {
                map.put(name, i);
            }
        }
        return map;
    }

    /**
     * 헤더 정규화
     * - nbsp 제거 + trim
     * - 사이트에 따라 "등록일"로 나오는 경우 alias 처리 가능
     */
    private String normalizeHeader(String s) {
        if (s == null) return "";
        s = s.replace("\u00A0", " ").trim();

        // alias 방어 (필요 시)
        if (s.equals("등록일")) return "최초등록일";
        if (s.equals("최초 등록일")) return "최초등록일";

        return s;
    }

    // --------------------------------------------------------------------------------------------
    // HTTP fetch with shared cookies + retry + validation
    // --------------------------------------------------------------------------------------------

    /** 세션 유지용 쿠키 저장소 (병렬 접근 대비) */
    private final Map<String, String> cookies = new ConcurrentHashMap<>();

    /** 리트라이 포함 페이지 요청 */
    private Document fetchPageWithRetry(int page) {
        for (int attempt = 1; attempt <= MAX_RETRY; attempt++) {
            try {
                jitterSleep();
                Document doc = fetchPage(page);

                // 정상 페이지인지 검증: 타겟 테이블 없으면 차단/오류/리다이렉트 가능성이 큼
                if (findTargetTable(doc) == null) {
                    throw new IOException("정상 리스트 페이지가 아님(테이블 미발견). title=" + doc.title());
                }

                return doc;
            } catch (Exception e) {
                System.err.println("page=" + page + " attempt=" + attempt + " 실패: " + e.getMessage());
                if (attempt == MAX_RETRY) {
                    return null;
                }
                try {
                    Thread.sleep(RETRY_SLEEP_MS);
                } catch (InterruptedException ignored) {
                    Thread.currentThread().interrupt();
                    return null;
                }
            }
        }
        return null;
    }

    private void jitterSleep() {
        int jitter = ThreadLocalRandom.current().nextInt(MIN_JITTER_MS, MAX_JITTER_MS + 1);
        try {
            Thread.sleep(jitter);
        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
        }
    }

    /** 실제 HTTP GET 요청 (쿠키 공유) */
    private Document fetchPage(int page) throws IOException {
        Connection connection = Jsoup.connect(LIST_URL)
                .userAgent("Mozilla/5.0")
                .referrer("https://franchise.ftc.go.kr/")
                .timeout(TIMEOUT_MS)
                .method(Connection.Method.GET)
                .ignoreHttpErrors(true)
                .followRedirects(true)
                .cookies(cookies) // ★ 세션 유지
                .data("searchCondition", "")
                .data("searchKeyword", "")
                .data("column", "")
                .data("selUpjong", "")
                .data("selIndus", "")
                .data("pageUnit", PAGE_UNIT)
                .data("pageIndex", String.valueOf(page));

        Connection.Response res = connection.execute();

        // ★ 응답 쿠키 누적(세션 유지/갱신)
        cookies.putAll(res.cookies());

        int status = res.statusCode();
        if (status >= 400) {
            throw new IOException("HTTP " + status + " (" + res.statusMessage() + ")");
        }

        Document doc = res.parse();
        System.out.println("page=" + page + " title=" + doc.title());
        return doc;
    }

    // --------------------------------------------------------------------------------------------
    // Excel
    // --------------------------------------------------------------------------------------------

    /** 엑셀 헤더 (★ 최초등록일 포함) */
    private void createHeaderRow(Sheet sheet) {
        Row r = sheet.createRow(0);
        r.createCell(0).setCellValue("번호");
        r.createCell(1).setCellValue("상호");
        r.createCell(2).setCellValue("영업표지");
        r.createCell(3).setCellValue("대표자");
        r.createCell(4).setCellValue("업종");
        r.createCell(5).setCellValue("최초등록일"); // ★ 추가
    }
}
