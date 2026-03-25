package com.report.export.controller;

import java.util.List;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;

import com.report.export.service.PdfExportService;


@RestController
@RequestMapping("/api/export")
public class ReportExportController {
	
	 @Autowired
	 private PdfExportService pdfExportService;

	    @PostMapping("/pdf")
	    public ResponseEntity<byte[]> exportToPdf(@RequestBody List<Long> userIds) {
	        // Service ko IDs pass kar rahe hain PDF banane ke liye
	        byte[] pdfData = pdfExportService.createUsersPdf(userIds);

	        return ResponseEntity.ok()
	                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=Selected_Users.pdf")
	                .contentType(MediaType.APPLICATION_PDF)
	                .body(pdfData);
	    }
	    
	    @PostMapping("/excel")
	    public ResponseEntity<byte[]> exportToExcel(@RequestBody List<Long> userIds) {

	        byte[] excelData = pdfExportService.createUsersExcel(userIds);

	        return ResponseEntity.ok()
	                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=Selected_Users.xlsx")
	                .contentType(MediaType.APPLICATION_OCTET_STREAM)
	                .body(excelData);
	    }
}
