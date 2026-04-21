import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.*;

public class ExtractEmailsFromPDF {

    public static void main(String[] args) {
        String pdfPath = "C:\\Users\\amitkumar.das\\Downloads\\3-6 Years - 21-Apr.pdf";
        String excelPath = "C:\\Users\\amitkumar.das\\Downloads\\emails.xlsx";

        // Emails to exclude
        Set<String> excludedEmails = new HashSet<>(Arrays.asList(
                "swtestingstudio@gmail.com",
                "puja.patil@pdbtechsolutions.onmicrosoft.com",
                "hr@pdbtechsolutions.com",
                "suneetha.thumuru@pdbtechsolutions.onmicrosoft.com"
        ));

        // Domains to exclude
        Set<String> excludedDomains = new HashSet<>(Arrays.asList(
                "tcs.com",
                "capgemini.com"
        ));


        try {
            // Step 1: Read PDF
            PDDocument document = PDDocument.load(new File(pdfPath));
            PDFTextStripper stripper = new PDFTextStripper();
            String text = stripper.getText(document);
            document.close();

            // Step 2: Extract Emails using Regex
            Pattern emailPattern = Pattern.compile("[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\\.[a-zA-Z]{2,6}");
            Matcher matcher = emailPattern.matcher(text);

            Set<String> emails = new HashSet<>();
            while (matcher.find()) {
                String email = matcher.group().toLowerCase();
                String domain = email.substring(email.indexOf('@') + 1); // Extract domain

                if (!excludedEmails.contains(email) && !excludedDomains.contains(domain)) {
                    emails.add(email);
                }
            }

            System.out.println("Extracted Emails: " + emails);

            // Step 3: Write Emails to Excel (no header row)
            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("Emails");

            int rowNum = 0;  // Start from row 0, no header
            for (String email : emails) {
                Row row = sheet.createRow(rowNum++);
                row.createCell(0).setCellValue(email);
            }

            // Save Excel file
            FileOutputStream fos = new FileOutputStream(excelPath);
            workbook.write(fos);
            workbook.close();
            fos.close();

            System.out.println("Emails written to Excel successfully!");

        } catch (IOException e) {
            System.err.println("Error: " + e.getMessage());;
        }
    }
}