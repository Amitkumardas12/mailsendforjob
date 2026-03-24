import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.*;
import java.util.*;

public class RemoveDuplicatesFromExcel {

    public static void main(String[] args) {
        String inputFilePath = "C:\\Users\\amitkumar.das\\Downloads\\emails.xlsx";            // Input Excel file
        String outputFilePath = "C:\\Users\\amitkumar.das\\Downloads\\output_no_duplicates.xlsx";  // Output Excel file

        try (FileInputStream fis = new FileInputStream(inputFilePath);
             Workbook workbook = new XSSFWorkbook(fis)) {

            Sheet sheet = workbook.getSheetAt(0); // Use the first sheet
            Set<String> uniqueRows = new LinkedHashSet<>(); // Preserve order and avoid duplicates

            // Read and store unique rows
            for (Row row : sheet) {
                StringBuilder rowValue = new StringBuilder();
                for (Cell cell : row) {
                    cell.setCellType(CellType.STRING); // Convert all cells to String
                    rowValue.append(cell.getStringCellValue().trim()).append("|"); // Unique key per row
                }
                uniqueRows.add(rowValue.toString());
            }

            // Create a new workbook and write unique rows
            Workbook newWorkbook = new XSSFWorkbook();
            Sheet newSheet = newWorkbook.createSheet("Unique Data");

            int rowIndex = 0;
            for (String rowData : uniqueRows) {
                Row newRow = newSheet.createRow(rowIndex++);
                String[] cells = rowData.split("\\|");
                for (int i = 0; i < cells.length; i++) {
                    newRow.createCell(i).setCellValue(cells[i]);
                }
            }

            // Write to output file
            try (FileOutputStream fos = new FileOutputStream(outputFilePath)) {
                newWorkbook.write(fos);
            }

            newWorkbook.close();
            System.out.println("✅ Duplicates removed successfully!");
            System.out.println("Output file: " + outputFilePath);

        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}

