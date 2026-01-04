package com.excelchanger.controller;

import com.excelchanger.dto.ProcessingResult;
import com.excelchanger.dto.SummaryRow;
import com.excelchanger.service.ExcelService;
import com.fasterxml.jackson.core.type.TypeReference;
import com.fasterxml.jackson.databind.ObjectMapper;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.util.Base64;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

@RestController
@RequestMapping("/api/excel")
@CrossOrigin(origins = "*")
public class ExcelController {

    @Autowired
    private ExcelService excelService;
    
    @Autowired
    private ObjectMapper objectMapper;

    @PostMapping("/process")
    public ResponseEntity<?> processExcel(
            @RequestParam("file") MultipartFile file,
            @RequestParam("newValue") double newValue,
            @RequestParam(value = "editedSummaryRows", required = false) String editedSummaryRowsJson) {
        try {
            List<SummaryRow> editedRows = null;
            if (editedSummaryRowsJson != null && !editedSummaryRowsJson.isEmpty()) {
                editedRows = objectMapper.readValue(editedSummaryRowsJson, 
                        new TypeReference<List<SummaryRow>>() {});
            }
            
            ProcessingResult result = excelService.processExcelFile(file, newValue, editedRows);
            
            String originalFilename = file.getOriginalFilename();
            String newFilename = originalFilename != null ? 
                    originalFilename.replace(".xls", "_processed.xls") : 
                    "processed.xlsx";
            
            // Возвращаем JSON с base64 файлом и итоговыми строками
            Map<String, Object> response = new HashMap<>();
            response.put("fileName", newFilename);
            response.put("fileData", Base64.getEncoder().encodeToString(result.getFileData()));
            response.put("summaryRows", result.getSummaryRows());
            
            return ResponseEntity.ok(response);
                    
        } catch (Exception e) {
            return ResponseEntity.badRequest()
                    .body(Map.of("error", e.getMessage()));
        }
    }

    @PostMapping("/preview")
    public ResponseEntity<?> previewExcel(@RequestParam("file") MultipartFile file) {
        try {
            List<SummaryRow> summaryRows = excelService.previewExcelFile(file);
            return ResponseEntity.ok(Map.of("summaryRows", summaryRows));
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
