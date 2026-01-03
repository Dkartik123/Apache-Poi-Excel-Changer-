package com.excelchanger.controller;

import com.excelchanger.service.ExcelService;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.io.ByteArrayResource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.util.Map;

@RestController
@RequestMapping("/api/excel")
@CrossOrigin(origins = "*")
public class ExcelController {

    @Autowired
    private ExcelService excelService;

    @PostMapping("/process")
    public ResponseEntity<?> processExcel(
            @RequestParam("file") MultipartFile file,
            @RequestParam("newValue") double newValue) {
        try {
            byte[] processedFile = excelService.processExcelFile(file, newValue);
            
            ByteArrayResource resource = new ByteArrayResource(processedFile);
            
            String originalFilename = file.getOriginalFilename();
            String newFilename = originalFilename != null ? 
                    originalFilename.replace(".xls", "_processed.xls") : 
                    "processed.xlsx";
            
            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + newFilename + "\"")
                    .contentType(MediaType.APPLICATION_OCTET_STREAM)
                    .contentLength(processedFile.length)
                    .body(resource);
                    
        } catch (Exception e) {
            return ResponseEntity.badRequest()
                    .body(Map.of("error", e.getMessage()));
        }
    }

    @GetMapping("/health")
    public ResponseEntity<Map<String, String>> healthCheck() {
        return ResponseEntity.ok(Map.of("status", "OK", "message", "Excel Changer API is running"));
    }
}
