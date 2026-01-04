package com.excelchanger.dto;

import java.util.List;

/**
 * Результат обработки Excel файла с итоговыми строками
 */
public class ProcessingResult {
    private byte[] fileData;
    private List<SummaryRow> summaryRows;
    private String fileName;

    public ProcessingResult() {}

    public ProcessingResult(byte[] fileData, List<SummaryRow> summaryRows, String fileName) {
        this.fileData = fileData;
        this.summaryRows = summaryRows;
        this.fileName = fileName;
    }

    public byte[] getFileData() {
        return fileData;
    }

    public void setFileData(byte[] fileData) {
        this.fileData = fileData;
    }

    public List<SummaryRow> getSummaryRows() {
        return summaryRows;
    }

    public void setSummaryRows(List<SummaryRow> summaryRows) {
        this.summaryRows = summaryRows;
    }

    public String getFileName() {
        return fileName;
    }

    public void setFileName(String fileName) {
        this.fileName = fileName;
    }
}
