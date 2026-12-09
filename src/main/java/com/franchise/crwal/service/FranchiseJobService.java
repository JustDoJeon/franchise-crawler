package com.franchise.crwal.service;

import lombok.RequiredArgsConstructor;
import org.springframework.stereotype.Service;

@Service
@RequiredArgsConstructor
public class FranchiseJobService {

    private final FranchiseCrawlerService crawlerService;
    private final MailService    mailService;

    public void executeAndSend(String email) {

        // 1. 크롤링 + 엑셀 생성
        byte[] excelFile = crawlerService.crawlAndExport();

        // 2. 메일 발송
        mailService.sendExcel(email, excelFile);
    }
}