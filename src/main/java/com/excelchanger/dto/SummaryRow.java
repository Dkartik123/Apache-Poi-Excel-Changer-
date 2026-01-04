package com.excelchanger.dto;

import java.util.List;

/**
 * Представляет итоговую строку (Kokku:) из Excel
 */
public class SummaryRow {
    private String sectionName;  // Название секции (Müügid (Tsekk), Tagastus, и т.д.)
    private List<Double> values; // Значения в строке Kokku

    public SummaryRow() {}

    public SummaryRow(String sectionName, List<Double> values) {
        this.sectionName = sectionName;
        this.values = values;
    }

    public String getSectionName() {
        return sectionName;
    }

    public void setSectionName(String sectionName) {
        this.sectionName = sectionName;
    }

    public List<Double> getValues() {
        return values;
    }

    public void setValues(List<Double> values) {
        this.values = values;
    }
}
