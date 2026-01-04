package com.excelchanger.service;

import com.excelchanger.dto.ProcessingResult;
import com.excelchanger.dto.SummaryRow;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

@Service
public class ExcelService {

    // Названия секций для поиска
    private static final String[] SECTION_NAMES = {
        "Müügid (Tsekk)",
        "Tagastus",
        "Müügid (Arve-Saateleht)",
        "Müügid (Ettemaks)",
        "Müügid (Arve)"
    };

    /**
     * Предварительный просмотр данных Excel - только чтение итоговых строк
     */
    public List<SummaryRow> previewExcelFile(MultipartFile file) throws Exception {
        try (InputStream inputStream = file.getInputStream()) {
            Workbook workbook = WorkbookFactory.create(inputStream);
            Sheet sheet = workbook.getSheetAt(0);
            
            // Находим индекс строки Müügid (Tsekk)
            int muugidRowIndex = findLastRowIndexBeforeTagastus(sheet, 8, "tagastus").get(1);
            
            List<SummaryRow> summaryRows = extractSummaryRows(sheet, muugidRowIndex);
            workbook.close();
            
            return summaryRows;
        }
    }

    /**
     * Обработка файла без отредактированных значений (обратная совместимость)
     */
    public ProcessingResult processExcelFile(MultipartFile file, double newValueColumn8) throws Exception {
        return processExcelFile(file, newValueColumn8, null);
    }

    public ProcessingResult processExcelFile(MultipartFile file, double newValueColumn8, List<SummaryRow> editedRows) throws Exception {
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
            
            // ВАЖНО: Находим индекс строки ДО применения editedRows, чтобы он не изменился
            int lastRowIndex = findLastRowIndexBeforeTagastus(sheet, 8, "tagastus").get(1);
            
            // Применить отредактированные значения если они есть
            // Передаём lastRowIndex чтобы использовать ту же строку
            if (editedRows != null && !editedRows.isEmpty()) {
                applyEditedValues(sheet, editedRows, lastRowIndex);
            }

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
                    // Очищаем значение, но сохраняем стиль и границы
                    clearCellValue(sheet, lastRowIndex, 8);
                }
            } else {
                throw new Exception("Строка 'tagastus' не найдена. Не удалось обновить значения.");
            }

            // Свернуть все группы строк до минимального уровня
            collapseAllRowGroups(sheet);
            
            // Принудительно пересчитать все формулы перед извлечением данных
            workbook.getCreationHelper().createFormulaEvaluator().evaluateAll();

            // Извлечь итоговые строки (Kokku:) - без Sissetulek для результата
            // Передаём lastRowIndex чтобы читать из правильной строки
            List<SummaryRow> summaryRows = extractSummaryRows(sheet, lastRowIndex);
            summaryRows.removeIf(row -> "Sissetulek".equals(row.getSectionName()));

            ByteArrayOutputStream outputStream = new ByteArrayOutputStream();
            workbook.write(outputStream);
            workbook.close();
            
            return new ProcessingResult(outputStream.toByteArray(), summaryRows, file.getOriginalFilename());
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

    /**
     * Извлекает итоговые строки (Kokku) для секций Müügid и Tagastus, а также Sissetulek
     * @param muugidRowIndex - индекс строки Müügid (Tsekk), найденный ранее
     */
    private List<SummaryRow> extractSummaryRows(Sheet sheet, int muugidRowIndex) {
        List<SummaryRow> summaryRows = new ArrayList<>();
        
        // 1. Строка Kokku для Müügid (Tsekk) - используем переданный индекс
        if (muugidRowIndex != -1) {
            List<Double> values = extractRowValues(sheet, muugidRowIndex);
            summaryRows.add(new SummaryRow("Müügid (Tsekk)", values));
        }
        
        // 2. Строка Kokku перед Müügid (Arve-Saateleht) - это Tagastus Kokku
        List<Integer> beforeArveSaateleht = findLastRowIndexBeforeTagastus(sheet, 1, "Müügid (Arve-Saateleht)");
        int tagastusIndex = beforeArveSaateleht.get(0);
        if (tagastusIndex > 0) {
            // Строка Kokku для Tagastus - на 1 выше секции Müügid (Arve-Saateleht)
            int kokkuTagastusRow = tagastusIndex - 1;
            List<Double> values = extractRowValues(sheet, kokkuTagastusRow);
            summaryRows.add(new SummaryRow("Tagastus", values));
        }
        
        // 3. Sissetulek - ищем строку с текстом "Sissetulek" в колонке A
        int sissetulekRow = findRowByText(sheet, "Sissetulek");
        if (sissetulekRow != -1) {
            // Значение Sissetulek находится в колонке B (индекс 1)
            Row row = sheet.getRow(sissetulekRow);
            if (row != null) {
                Cell cell = row.getCell(1);
                double sissetulekValue = 0.0;
                if (cell != null) {
                    if (cell.getCellType() == CellType.NUMERIC) {
                        sissetulekValue = Math.round(cell.getNumericCellValue() * 100.0) / 100.0;
                    } else if (cell.getCellType() == CellType.STRING) {
                        // Парсим строку типа "-28.95 EUR"
                        String strValue = cell.getStringCellValue().trim().replace(" EUR", "").replace(",", ".");
                        try {
                            sissetulekValue = Double.parseDouble(strValue);
                        } catch (NumberFormatException e) {
                            sissetulekValue = 0.0;
                        }
                    }
                }
                List<Double> values = new ArrayList<>();
                values.add(sissetulekValue);
                summaryRows.add(new SummaryRow("Sissetulek", values));
            }
        }
        
        return summaryRows;
    }
    
    /**
     * Ищет строку по тексту в колонке A
     */
    private int findRowByText(Sheet sheet, String text) {
        for (int i = 0; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row != null) {
                Cell cell = row.getCell(0);
                if (cell != null && cell.getCellType() == CellType.STRING) {
                    if (cell.getStringCellValue().trim().equalsIgnoreCase(text)) {
                        return i;
                    }
                }
            }
        }
        return -1;
    }
    
    /**
     * Ищет название секции выше строки Kokku
     */
    private String findSectionNameAbove(Sheet sheet, int kokkuRowIndex) {
        for (int i = kokkuRowIndex - 1; i >= 0; i--) {
            Row row = sheet.getRow(i);
            if (row != null) {
                Cell cell = row.getCell(0);
                if (cell != null && cell.getCellType() == CellType.STRING) {
                    String value = cell.getStringCellValue().trim();
                    // Если это название секции (содержит "Müügid" или "Tagastus" и т.д.)
                    for (String sectionName : SECTION_NAMES) {
                        if (value.toLowerCase().contains(sectionName.toLowerCase().split(" ")[0])) {
                            return value;
                        }
                    }
                }
            }
        }
        return "Неизвестная секция";
    }

    /**
     * Находит строку с названием секции
     */
    private int findSectionRow(Sheet sheet, String sectionName) {
        for (int i = 0; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row != null) {
                Cell cell = row.getCell(0);
                if (cell != null && cell.getCellType() == CellType.STRING) {
                    String value = cell.getStringCellValue().trim();
                    // Сравниваем игнорируя регистр и используя contains для частичного совпадения
                    if (value.equalsIgnoreCase(sectionName) || 
                        value.toLowerCase().contains(sectionName.toLowerCase()) ||
                        sectionName.toLowerCase().contains(value.toLowerCase())) {
                        return i;
                    }
                }
            }
        }
        return -1;
    }

    /**
     * Находит строку "Kokku:" после указанной строки секции
     */
    private int findKokkuRow(Sheet sheet, int startRow) {
        for (int i = startRow + 1; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row != null) {
                // Проверяем первую или вторую ячейку на "Kokku:"
                for (int col = 0; col <= 1; col++) {
                    Cell cell = row.getCell(col);
                    if (cell != null && cell.getCellType() == CellType.STRING) {
                        String value = cell.getStringCellValue().trim();
                        if (value.equalsIgnoreCase("Kokku:") || value.equalsIgnoreCase("Kokku")) {
                            return i;
                        }
                    }
                }
                // Если встретили следующую секцию - выходим
                Cell firstCell = row.getCell(0);
                if (firstCell != null && firstCell.getCellType() == CellType.STRING) {
                    String value = firstCell.getStringCellValue().trim();
                    for (String section : SECTION_NAMES) {
                        if (value.equalsIgnoreCase(section) && !value.isEmpty()) {
                            return -1;
                        }
                    }
                }
            }
        }
        return -1;
    }

    /**
     * Извлекает числовые значения из строки (колонки 2-10)
     */
    private List<Double> extractRowValues(Sheet sheet, int rowIndex) {
        List<Double> values = new ArrayList<>();
        Row row = sheet.getRow(rowIndex);
        if (row != null) {
            // Берём значения из колонок 2-10 (индексы 2-10)
            for (int col = 2; col <= 10; col++) {
                Cell cell = row.getCell(col);
                if (cell != null) {
                    double value = 0.0;
                    CellType cellType = cell.getCellType();
                    
                    // Пустые ячейки возвращают 0
                    if (cellType == CellType.BLANK) {
                        value = 0.0;
                    } else if (cellType == CellType.NUMERIC) {
                        value = Math.round(cell.getNumericCellValue() * 100.0) / 100.0;
                    } else if (cellType == CellType.FORMULA) {
                        try {
                            value = Math.round(cell.getNumericCellValue() * 100.0) / 100.0;
                        } catch (Exception e) {
                            value = 0.0;
                        }
                    }
                    values.add(value);
                } else {
                    values.add(0.0);
                }
            }
        }
        return values;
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
    
    /**
     * Очищает значение ячейки, но сохраняет стиль и границы
     */
    private void clearCellValue(Sheet sheet, int rowIndex, int columnIndex) {
        Row row = sheet.getRow(rowIndex);
        if (row != null) {
            Cell cell = row.getCell(columnIndex);
            if (cell != null) {
                // Сохраняем текущий стиль
                CellStyle existingStyle = cell.getCellStyle();
                // Очищаем значение, устанавливая пустую строку
                cell.setBlank();
                // Восстанавливаем стиль с границами
                cell.setCellStyle(existingStyle);
            }
        }
    }
    
    /**
     * Применяет отредактированные пользователем значения к Excel листу
     * Применяется только к Müügid (Tsekk), Tagastus не редактируется
     * @param targetRowIndex - индекс строки, найденный ДО вызова этого метода
     */
    private void applyEditedValues(Sheet sheet, List<SummaryRow> editedRows, int targetRowIndex) {
        for (SummaryRow editedRow : editedRows) {
            String sectionName = editedRow.getSectionName();
            List<Double> values = editedRow.getValues();
            
            // Применяем только к Müügid (Tsekk)
            // Sissetulek и Tagastus не редактируются пользователем
            if (!"Müügid (Tsekk)".equals(sectionName)) {
                continue;
            }
            
            if (targetRowIndex != -1) {
                // Колонки 2-10 (индексы 2-10)
                for (int i = 0; i < values.size() && i < 9; i++) {
                    if (values.get(i) != null) {
                        double value = values.get(i);
                        if (value == 0.0) {
                            // Если значение 0 - очищаем ячейку, сохраняя стиль
                            clearCellValue(sheet, targetRowIndex, i + 2);
                        } else {
                            updateCellValue(sheet, targetRowIndex, i + 2, value);
                        }
                    }
                }
            }
        }
    }
}
