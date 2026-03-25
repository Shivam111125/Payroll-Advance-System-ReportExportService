package com.report.export.service;

import com.itextpdf.kernel.pdf.PdfDocument;
import com.itextpdf.kernel.pdf.PdfWriter;
import com.itextpdf.layout.Document;
import com.itextpdf.layout.element.Cell;
import com.itextpdf.layout.element.Paragraph;
import com.itextpdf.layout.element.Table;
import com.itextpdf.layout.properties.UnitValue;
import com.report.export.dto.User;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.ParameterizedTypeReference;
import org.springframework.http.HttpMethod;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Service;
import org.springframework.web.client.RestTemplate;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;
import java.util.Map;
import java.util.stream.Collectors;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.usermodel.*;

@Service
public class PdfExportService {

	@Autowired
	private RestTemplate restTemplate;
	
	
	public List<User> getUsers() {

	    ResponseEntity<List<User>> response =
	            restTemplate.exchange(
	                    "http://localhost:8083/auth/users",
	                    HttpMethod.GET,
	                    null,
	                    new ParameterizedTypeReference<List<User>>() {}
	            );

	    return response.getBody();
	}

	public byte[] createUsersPdf(List<Long> userIds) {
	    ByteArrayOutputStream out = new ByteArrayOutputStream();
	    try {
	        PdfWriter writer = new PdfWriter(out);
	        PdfDocument pdf = new PdfDocument(writer);
	        Document document = new Document(pdf);

	        document.add(new Paragraph("Detailed Users Advance History Report")
	                .setBold().setFontSize(18).setMarginBottom(10));

	        // 1. Get All Users (Auth Service)
	        ResponseEntity<List<User>> response = restTemplate.exchange(
	                "http://localhost:8083/user/getAll", 
	                HttpMethod.GET, null, 
	                new ParameterizedTypeReference<List<User>>() {});
	        
	        List<User> allUsers = response.getBody();

	        if (allUsers != null) {
	            List<User> selectedUsers = allUsers.stream()
	                    .filter(u -> userIds.contains(u.getId()))
	                    .collect(Collectors.toList());

	            for (User u : selectedUsers) {
	                // --- User Header Section ---
	                document.add(new Paragraph("Name: " + u.getName())
	                        .setBold().setFontSize(12).setMarginTop(10));
	                document.add(new Paragraph("Email: " + u.getEmail()).setFontSize(10));

	                // --- Fetch History for this specific user ---
	                try {
	                    ResponseEntity<List<Map<String, Object>>> historyRes = restTemplate.exchange(
	                            "http://localhost:8083/user/" + u.getId() + "/history",
	                            HttpMethod.GET, null,
	                            new ParameterizedTypeReference<List<Map<String, Object>>>() {});
	                    
	                    List<Map<String, Object>> historyList = historyRes.getBody();

	                    if (historyList != null && !historyList.isEmpty()) {
	                        // Create a table for History
	                        Table historyTable = new Table(UnitValue.createPercentArray(new float[]{4, 3, 3}));
	                        historyTable.setWidth(UnitValue.createPercentValue(100)).setMarginBottom(10);
	                        
	                        historyTable.addHeaderCell(new Cell().add(new Paragraph("Date").setBold()));
	                        historyTable.addHeaderCell(new Cell().add(new Paragraph("Amount").setBold()));
	                        historyTable.addHeaderCell(new Cell().add(new Paragraph("Payment Mode").setBold()));

	                        double totalForThisUser = 0.0;
	                        for (Map<String, Object> h : historyList) {
	                            String date = h.get("date") != null ? h.get("date").toString() : "N/A";
	                            double amt = h.get("amount") != null ? Double.parseDouble(h.get("amount").toString()) : 0.0;
	                            
	                            historyTable.addCell(date);
	                            historyTable.addCell("₹ " + amt);
	                            String mode = h.get("paymentMode") != null ? h.get("paymentMode").toString() : "N/A";
	                            historyTable.addCell(mode.toUpperCase()); 
	                            totalForThisUser += amt;
	                        }
	                        
	                        document.add(historyTable);
	                        document.add(new Paragraph("Total Advance for " + u.getName() + ": ₹ " + totalForThisUser)
	                                .setBold().setFontSize(10).setFontColor(com.itextpdf.kernel.colors.ColorConstants.GREEN));
	                    } else {
	                        document.add(new Paragraph("No history found for this user.").setItalic().setFontSize(9));
	                    }
	                } catch (Exception e) {
	                    document.add(new Paragraph("Error fetching history.").setFontColor(com.itextpdf.kernel.colors.ColorConstants.RED));
	                }
	                
	                document.add(new Paragraph("-----------------------------------------------------------------------"));
	            }
	        }

	        document.close();
	    } catch (Exception e) {
	        e.printStackTrace();
	    }
	    return out.toByteArray();
	}
	
	public byte[] createUsersExcel(List<Long> userIds) {
	    ByteArrayOutputStream out = new ByteArrayOutputStream();

	    try (Workbook workbook = new XSSFWorkbook()) {
	        Sheet sheet = workbook.createSheet("Users Report");

	        // --- 1. STYLES DEFINITION ---
	        CellStyle titleStyle = workbook.createCellStyle();
	        Font titleFont = workbook.createFont();
	        titleFont.setFontHeightInPoints((short) 16);
	        titleFont.setBold(true);
	        titleStyle.setFont(titleFont);

	        CellStyle headerStyle = workbook.createCellStyle();
	        headerStyle.setFillForegroundColor(IndexedColors.CORNFLOWER_BLUE.getIndex());
	        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
	        headerStyle.setBorderBottom(BorderStyle.THIN);
	        Font headerFont = workbook.createFont();
	        headerFont.setColor(IndexedColors.WHITE.getIndex());
	        headerFont.setBold(true);
	        headerStyle.setFont(headerFont);

	        CellStyle userLabelStyle = workbook.createCellStyle();
	        Font boldFont = workbook.createFont();
	        boldFont.setBold(true);
	        userLabelStyle.setFont(boldFont);

	        CellStyle totalStyle = workbook.createCellStyle();
	        totalStyle.setFont(boldFont);
	        totalStyle.setBorderTop(BorderStyle.MEDIUM);

	        int rowNum = 0;

	        // --- 2. TITLE ---
	        Row titleRow = sheet.createRow(rowNum++);
	        org.apache.poi.ss.usermodel.Cell titleCell = titleRow.createCell(0);
	        titleCell.setCellValue("ADVANCE PAYMENT REPORT");
	        titleCell.setCellStyle(titleStyle);
	        rowNum++; 

	        // --- 3. DATA FETCHING ---
	        ResponseEntity<List<User>> response = restTemplate.exchange(
	                "http://localhost:8083/user/getAll",
	                HttpMethod.GET, null,
	                new ParameterizedTypeReference<List<User>>() {}
	        );

	        List<User> allUsers = response.getBody();
	        if (allUsers != null) {
	            List<User> selectedUsers = allUsers.stream()
	                    .filter(u -> userIds.contains(u.getId()))
	                    .collect(Collectors.toList());

	            for (User u : selectedUsers) {
	                // User Info Block
	                Row nameRow = sheet.createRow(rowNum++);
	                org.apache.poi.ss.usermodel.Cell nLabel = nameRow.createCell(0);
	                nLabel.setCellValue("NAME:");
	                nLabel.setCellStyle(userLabelStyle);
	                nameRow.createCell(1).setCellValue(u.getName());

	                // Optional: History Header inside the sheet for clarity
	                Row headerRow = sheet.createRow(rowNum++);
	                String[] columns = {"Date", "Amount", "Payment Mode"};
	                for (int i = 0; i < columns.length; i++) {
	                    org.apache.poi.ss.usermodel.Cell cell = headerRow.createCell(i);
	                    cell.setCellValue(columns[i]);
	                    cell.setCellStyle(headerStyle);
	                }

	                // Fetch History
	                try {
	                    ResponseEntity<List<Map<String, Object>>> historyRes = restTemplate.exchange(
	                            "http://localhost:8083/user/" + u.getId() + "/history",
	                            HttpMethod.GET, null,
	                            new ParameterizedTypeReference<List<Map<String, Object>>>() {}
	                    );

	                    List<Map<String, Object>> historyList = historyRes.getBody();
	                    double total = 0.0;

	                    if (historyList != null && !historyList.isEmpty()) {
	                        for (Map<String, Object> h : historyList) {
	                            Row row = sheet.createRow(rowNum++);
	                            
	                            // Date Column
	                            row.createCell(0).setCellValue(h.get("date") != null ? h.get("date").toString() : "N/A");
	                            
	                            // Amount Column
	                            double amt = h.get("amount") != null ? Double.parseDouble(h.get("amount").toString()) : 0.0;
	                            row.createCell(1).setCellValue(amt);
	                            
	                            // --- UPDATED: Payment Mode Column ---
	                            // History map se 'paymentMode' key nikali
	                            String mode = h.get("paymentMode") != null ? h.get("paymentMode").toString() : "N/A";
	                            row.createCell(2).setCellValue(mode.toUpperCase()); 
	                            
	                            total += amt;
	                        }

	                        // Total Row
	                        Row totalRow = sheet.createRow(rowNum++);
	                        org.apache.poi.ss.usermodel.Cell tLabel = totalRow.createCell(0);
	                        tLabel.setCellValue("USER TOTAL:");
	                        tLabel.setCellStyle(totalStyle);

	                        org.apache.poi.ss.usermodel.Cell tVal = totalRow.createCell(1);
	                        tVal.setCellValue(total);
	                        tVal.setCellStyle(totalStyle);

	                    } else {
	                        Row emptyRow = sheet.createRow(rowNum++);
	                        emptyRow.createCell(0).setCellValue("No transaction history available.");
	                    }
	                } catch (Exception e) {
	                    sheet.createRow(rowNum++).createCell(0).setCellValue("Error loading history.");
	                }

	                rowNum += 2; 
	            }
	        }

	        for (int i = 0; i < 3; i++) {
	            sheet.autoSizeColumn(i);
	        }

	        workbook.write(out);
	    } catch (IOException e) {
	        e.printStackTrace();
	    }
	    return out.toByteArray();
	}
	
}