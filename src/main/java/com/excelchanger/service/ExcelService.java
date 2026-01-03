package com.excelchanger.service;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.util.Arrays;
import java.util.List;

@Service
public class ExcelService {

    public byte[] processExcelFile(MultipartFile file, double newValueColumn8) throws Exception {
        try (InputStream inputStream = file.getInputStream()) {
            Workbook workbook = WorkbookFactory.create(inputStream);
            Sheet sheet = workbook.getSheetAt(0);
            
            // Снять защиту листа если она была
            if (sheet instanceof XSSFSheet) {
                XSSFSheet xssfSheet = (XSSFSheet) sheet;
                xssfSheet.protectSheet(null); // Снимаем защиту
            } else {
                sheet.protectSheet(null);
            }

            int lastRowIndex = findLastRowIndexBeforeTagastus(sheet, 8, "tagastus").get(1);
            Cell N = sheet.getRow(sheet.getPhysicalNumberOfRows()).getCell(1);
            Cell V = sheet.getRow(sheet.getPhysicalNumberOfRows() + 1).getCell(1);
            double tagastus = Math.round(sheet.getRow(
                    findLastRowIndexBeforeTagastus(sheet, 1, "Müügid (Arve-Saateleht)").get(0) - 1)
                    .getCell(8).getNumericCellValue() * 100.0) / 100.0;

            if (lastRowIndex != -1) {
                newValueColumn8 = Math.round(newValueColumn8 * 100.0) / 100.0;
                updateCellValue(sheet, lastRowIndex, 8, newValueColumn8);

                double adjacentCellValue = getCellValue(sheet, lastRowIndex, 9);
                double updatedValueColumn7 = Math.round((newValueColumn8 + adjacentCellValue) * 100.0) / 100.0;
                updateCellValue(sheet, lastRowIndex, 7, updatedValueColumn7);

                double difference = Math.round((newValueColumn8 - tagastus) * 100.0) / 100.0;
                String stringValue = String.format("%.2f", difference).replace(",", ".");
                
                if (N != null) N.setCellValue(stringValue);
                if (V != null) V.setCellValue(stringValue);

                double updatedValueColumn6 = Math.round((updatedValueColumn7 * 22.0 / 122.0) * 100.0) / 100.0;
                updateCellValue(sheet, lastRowIndex, 6, updatedValueColumn6);

                double updatedValueColumn4 = Math.round((updatedValueColumn7 - updatedValueColumn6) * 100.0) / 100.0;
                updateCellValue(sheet, lastRowIndex, 4, updatedValueColumn4);

                if (newValueColumn8 == 0) {
                    if (N != null) deleteCell(N);
                    if (V != null) deleteCell(V);
                    deleteCell(sheet, lastRowIndex, 8);
                }
            } else {
                throw new Exception("Строка 'tagastus' не найдена. Не удалось обновить значения.");
            }

            // Свернуть все группы строк до минимального уровня
            collapseAllRowGroups(sheet);

            ByteArrayOutputStream outputStream = new ByteArrayOutputStream();
            workbook.write(outputStream);
            workbook.close();
            
            return outputStream.toByteArray();
        }
    }
    
    /**
     * Сворачивает все группы строк до 1-го уровня
     */
    private void collapseAllRowGroups(Sheet sheet) {
        // Проходим по всем строкам и сворачиваем группы
        for (int i = 0; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row != null) {
                // Если строка имеет уровень группировки > 0, скрываем её
                int outlineLevel = row.getOutlineLevel();
                if (outlineLevel > 0) {
                    row.setZeroHeight(true); // Скрыть строку
                }
            }
        }
        
        // Устанавливаем что группы свёрнуты
        if (sheet instanceof XSSFSheet) {
            XSSFSheet xssfSheet = (XSSFSheet) sheet;
            // Попробуем свернуть все группы через CTSheetFormatPr
            try {
                if (xssfSheet.getCTWorksheet().getSheetFormatPr() != null) {
                    xssfSheet.getCTWorksheet().getSheetFormatPr().setOutlineLevelRow((short) 0);
                }
            } catch (Exception e) {
                // Игнорируем если не получится
            }
        }
    }

    private List<Integer> findLastRowIndexBeforeTagastus(Sheet sheet, int columnIndex, String name) {
        int lastRowIndex = -1;
        int newIndex = 0;
        for (int i = 1; i < sheet.getPhysicalNumberOfRows(); i++) {
            Row row = sheet.getRow(i);
            if (row != null) {
                Cell cell = row.getCell(0);
                if (cell != null && cell.getCellType() == CellType.STRING && 
                        cell.getStringCellValue().trim().equalsIgnoreCase(name)) {
                    newIndex = i;
                    break;
                }
                cell = row.getCell(columnIndex);
                if (cell != null && cell.getCellType() == CellType.NUMERIC) {
                    lastRowIndex = i;
                }
            }
        }
        return Arrays.asList(newIndex, lastRowIndex);
    }

    private double getCellValue(Sheet sheet, int rowIndex, int columnIndex) {
        Row row = sheet.getRow(rowIndex);
        if (row != null) {
            Cell cell = row.getCell(columnIndex);
            if (cell != null && cell.getCellType() == CellType.NUMERIC) {
                return Math.round(cell.getNumericCellValue() * 100.0) / 100.0;
            }
        }
        return 0.0;
    }

    private void updateCellValue(Sheet sheet, int rowIndex, int columnIndex, double newValue) {
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            row = sheet.createRow(rowIndex);
        }

        Cell cell = row.getCell(columnIndex);
        if (cell == null) {
            cell = row.createCell(columnIndex, CellType.NUMERIC);
        }

        CellStyle cellStyle = sheet.getWorkbook().createCellStyle();

        if (cell.getCellStyle() != null) {
            CellStyle originalStyle = cell.getCellStyle();
            cellStyle.cloneStyleFrom(originalStyle);

            Font originalFont = sheet.getWorkbook().getFontAt(originalStyle.getFontIndex());
            Font newFont = sheet.getWorkbook().createFont();
            newFont.setBold(originalFont.getBold());
            newFont.setItalic(originalFont.getItalic());
            newFont.setFontName(originalFont.getFontName());
            newFont.setFontHeightInPoints(originalFont.getFontHeightInPoints());
            newFont.setColor(originalFont.getColor());
            cellStyle.setFont(newFont);
        }

        cellStyle.setBorderTop(BorderStyle.THIN);
        cellStyle.setBorderBottom(BorderStyle.THIN);
        cellStyle.setBorderLeft(BorderStyle.THIN);
        cellStyle.setBorderRight(BorderStyle.THIN);

        cell.setCellValue(Math.round(newValue * 100.0) / 100.0);
        cell.setCellStyle(cellStyle);
    }

    private void deleteCell(Cell cell) {
        Row row = cell.getRow();
        if (row != null) {
            row.removeCell(cell);
        }
    }

    private void deleteCell(Sheet sheet, int rowIndex, int columnIndex) {
        Row row = sheet.getRow(rowIndex);
        if (row != null) {
            Cell cell = row.getCell(columnIndex);
            if (cell != null) {
                row.removeCell(cell);
            }
        }
    }
}
