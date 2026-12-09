package com.franchise.crwal.controller;

import com.franchise.crwal.service.FranchiseCrawlerTempService;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;

import java.time.LocalDate;
import java.util.Map;
import java.util.concurrent.CompletableFuture;

@RestController
@RequestMapping("/api")
public class CrawlingController {
    private final FranchiseCrawlerTempService crawler;
    private volatile String status = "idle";
    private volatile byte[] result;

    public CrawlingController(FranchiseCrawlerTempService crawler) { this.crawler = crawler; }

    @PostMapping("/jobs")
    public synchronized ResponseEntity<Map<String, String>> start() {
        if (status.equals("running")) return ResponseEntity.status(HttpStatus.CONFLICT).body(Map.of("status", status));
        status = "running";
        result = null;
        CompletableFuture.runAsync(() -> {
            try {
                result = crawler.crawlAndExport();
                status = "complete";
            } catch (Exception e) {
                status = "failed";
            }
        });
        return ResponseEntity.accepted().body(Map.of("status", status));
    }

    @GetMapping("/jobs/current")
    public Map<String, String> status() { return Map.of("status", status); }

    @GetMapping("/jobs/current/download")
    public ResponseEntity<byte[]> download() {
        byte[] file = result;
        if (!status.equals("complete") || file == null) return ResponseEntity.notFound().build();
        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"franchise_list_" + LocalDate.now() + ".xlsx\"")
                .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                .body(file);
    }
}
