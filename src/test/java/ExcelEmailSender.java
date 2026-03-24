import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import jakarta.mail.*;
import jakarta.mail.internet.*;
import java.io.File;
import java.io.FileInputStream;
import java.util.*;
import java.util.concurrent.ThreadLocalRandom;

public class ExcelEmailSender {

    // 🔹 Read Emails from Excel (first column)
    public static List<String> getEmailsFromExcel(String excelPath) throws Exception {
        List<String> emails = new ArrayList<>();
        FileInputStream fis = new FileInputStream(excelPath);
        Workbook workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0); // first sheet

        for (Row row : sheet) {
            Cell cell = row.getCell(0); // first column
            if (cell != null && cell.getCellType() == CellType.STRING) {
                String email = cell.getStringCellValue().trim();
                if (!email.isEmpty()) {
                    emails.add(email);
                }
            }
        }
        workbook.close();
        fis.close();
        return emails;
    }

    // 🔹 Send Email with optional attachment
    public static void sendEmail(String smtpHost, String fromEmail, String password,
                                 String toEmail, String subject, String body, String attachmentPath) throws Exception {
        Properties props = new Properties();
        props.put("mail.smtp.auth", "true");
        props.put("mail.smtp.starttls.enable", "true");
        props.put("mail.smtp.host", smtpHost);
        props.put("mail.smtp.port", "587");

        Session session = Session.getInstance(props, new Authenticator() {
            protected PasswordAuthentication getPasswordAuthentication() {
                return new PasswordAuthentication(fromEmail, password);
            }
        });

        Message message = new MimeMessage(session);
        message.setFrom(new InternetAddress(fromEmail));
        message.setRecipients(Message.RecipientType.TO, InternetAddress.parse(toEmail));
        message.setSubject(subject);

        // Create multipart (text + attachment)
        Multipart multipart = new MimeMultipart();

        // Part 1: Email body
        MimeBodyPart textPart = new MimeBodyPart();
        textPart.setText(body);
        multipart.addBodyPart(textPart);

        // Part 2: Attachment (if provided)
        if (attachmentPath != null && !attachmentPath.isEmpty()) {
            MimeBodyPart attachmentPart = new MimeBodyPart();
            attachmentPart.attachFile(new File(attachmentPath));
            multipart.addBodyPart(attachmentPart);
        }

        message.setContent(multipart);

        // Send the email
        Transport.send(message);
    }

    // 🔹 Main Method
    public static void main(String[] args) throws Exception {
        // Path to Excel file
        String excelPath = "C:\\Users\\amitkumar.das\\Downloads\\emails.xlsx";

        // Get emails from Excel
        List<String> emails = getEmailsFromExcel(excelPath);

        // SMTP settings
        String smtpHost = "smtp.gmail.com";
        String sender = "amitkumardasit8@gmail.com";          // Your Gmail
        String password = "vhcy ylll miqc gjvs";         // Gmail App Password (NOT normal password)

        // File to attach (optional)
        String attachment = "C:\\Users\\amitkumar.das\\Downloads\\AmitKumardas_resume.pdf";
        String attachment2= "C:\\Users\\amitkumar.das\\Downloads\\amitkumardas_QA_4years.pdf";
        String attachment3="C:\\Users\\amitkumar.das\\Downloads\\amitkumardas_qa_4 yrs.pdf";

        int sentCount = 0;  // 🔸 ADDED: Counter to track successful sends

        // Loop and send
        for (String email : emails) {
            try {
                sendEmail(smtpHost, sender, password, email,
                        " QA engineer || 4 years || Serving notice period ",
                        "Hi,\n" +
                                "\n"+
                                "I came across your job opening for the QA Automation Engineer position and would like to express my interest. \n"+
                                "Please find below a quick summary of my profile : \n"+
                                "\n"+
                                " * Current Role: Quality Analyst\n" +
                                " * Total Experience: 4 years\n" +
                                " * Current Location: Hyderabad\n" +
                                " * Key Skills: Manual & Automation Testing, API Testing, Load Testing, Security Testing \n" +
                                " * Languages: Java, SQL \n" +
                                " * Tools: Selenium, Katalon Studio, Postman, Newman, RestAssured, JMeter, Burp Suite, Azure DevOps, Jira, Docker, Git, Jenkins, OWASP ZAP \n" +
                                " * Certifications: Software Testing (QSpiders), Katalon Certification \n" +
                                " * Availability to Relocate: Yes \n" +
                                "\n" +
                                " Attached is my resume for reference.\n" +
                                "Do let me know in case you need any further information.\n" +
                                "\n" +
                                "Thanks & regards,\n" +
                                "Name- Amit kumar das\n" +
                                "Contact No - 7008486727 \n" +
                                "Linkdin - https://www.linkedin.com/in/amitkumardas25/ ",  // Body
                        attachment3);

                sentCount++; //  ADDED: Increment counter on success
                System.out.println("✅ Mail sent to: " + email);

                //  Add delay (e.g., 5 seconds)
                //Thread.sleep(10000);

                // Random delay between 5–30 seconds
            int delay = ThreadLocalRandom.current().nextInt(25000, 70000);
            System.out.println(" Waiting " + (delay / 1000) + " seconds before next email...");
            Thread.sleep(delay);

            } catch (Exception e) {
                System.out.println("Failed to send email to: " + email + " | Error: " + e.getMessage());
            }
        }
        System.out.println("\n Total emails sent successfully: " + sentCount + " out of " + emails.size());
    }
}
