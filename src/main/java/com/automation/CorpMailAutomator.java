package com.automation;

import org.apache.poi.ss.usermodel.*;
        import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import jakarta.mail.*;
        import jakarta.mail.internet.*;
        import java.io.File;
import java.io.FileInputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Properties;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.TimeUnit;
import java.util.logging.Level;
import java.util.logging.Logger;

public class CorpMailAutomator {

    private static final Logger LOGGER = Logger.getLogger(CorpMailAutomator.class.getName());

    // --- Configuration details loaded from Environment Variables ---
    private static final String SMTP_HOST = "smtp.gmail.com";
    private static final String SMTP_PORT = "587";
    private static final String SENDER_EMAIL = System.getenv("SENDER_EMAIL");
    private static final String SENDER_PASSWORD = System.getenv("SENDER_PASSWORD"); // App Password
    private static final String MANAGER_CC_EMAIL = System.getenv("MANAGER_CC_EMAIL");

    // Limits threads to 5 to avoid being rate-limited by the SMTP provider
    private static final int THREAD_POOL_SIZE = 5;

    public static void main(String[] args) {
        if (SENDER_EMAIL == null || SENDER_PASSWORD == null || MANAGER_CC_EMAIL == null) {
            LOGGER.severe("Environment variables SENDER_EMAIL, SENDER_PASSWORD, or MANAGER_CC_EMAIL are not set. Exiting.");
            return;
        }

        String excelFilePath = "employees.xlsx"; // Path to your Excel file
        List<Employee> employees = readEmployeesFromExcel(excelFilePath);

        if (employees.isEmpty()) {
            LOGGER.warning("No valid employee records found to process.");
            return;
        }

        LOGGER.info("Successfully loaded " + employees.size() + " valid employee records. Starting email dispatch...");
        sendEmailsConcurrently(employees);
    }

    /**
     * Reads the Excel file and extracts valid employee data.
     */
    private static List<Employee> readEmployeesFromExcel(String filePath) {
        List<Employee> employees = new ArrayList<>();

        try (FileInputStream fis = new FileInputStream(new File(filePath));
             Workbook workbook = new XSSFWorkbook(fis)) {

            Sheet sheet = workbook.getSheetAt(0);

            // Assuming Row 0 is the header (Name, Emp ID, Email, Contact, Location)
            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;

                String name = getCellStringValue(row.getCell(0));
                String email = getCellStringValue(row.getCell(2));

                // Basic validation: skip if email is missing or obviously invalid
                if (email.isEmpty() || !email.contains("@")) {
                    LOGGER.warning("Skipping row " + (i + 1) + ": Invalid or empty email address.");
                    continue;
                }

                employees.add(new Employee(name, email));
            }
        } catch (Exception e) {
            LOGGER.log(Level.SEVERE, "Failed to read Excel file: " + e.getMessage(), e);
        }

        return employees;
    }

    private static String getCellStringValue(Cell cell) {
        if (cell == null) return "";
        cell.setCellType(CellType.STRING);
        return cell.getStringCellValue().trim();
    }

    /**
     * Sets up a ThreadPool to send emails concurrently.
     */
    private static void sendEmailsConcurrently(List<Employee> employees) {
        ExecutorService executor = Executors.newFixedThreadPool(THREAD_POOL_SIZE);
        Session mailSession = createMailSession();

        for (Employee emp : employees) {
            executor.submit(() -> sendSingleEmail(mailSession, emp));
        }

        executor.shutdown();
        try {
            // Wait for all threads to finish
            if (!executor.awaitTermination(60, TimeUnit.MINUTES)) {
                executor.shutdownNow();
            }
        } catch (InterruptedException e) {
            executor.shutdownNow();
            Thread.currentThread().interrupt();
        }
        LOGGER.info("All email tasks have completed.");
    }

    /**
     * Configures the SMTP connection using Jakarta Mail.
     */
    private static Session createMailSession() {
        Properties props = new Properties();
        props.put("mail.smtp.auth", "true");
        props.put("mail.smtp.starttls.enable", "true");
        props.put("mail.smtp.host", SMTP_HOST);
        props.put("mail.smtp.port", SMTP_PORT);

        return Session.getInstance(props, new Authenticator() {
            @Override
            protected PasswordAuthentication getPasswordAuthentication() {
                return new PasswordAuthentication(SENDER_EMAIL, SENDER_PASSWORD);
            }
        });
    }

    /**
     * Constructs and sends an individual email to a specific employee, copying the manager.
     */
    private static void sendSingleEmail(Session session, Employee employee) {
        try {
            Message message = new MimeMessage(session);
            message.setFrom(new InternetAddress(SENDER_EMAIL));

            // Send TO the employee individually
            message.setRecipients(Message.RecipientType.TO, InternetAddress.parse(employee.email));

            // Send CC to the manager
            message.setRecipients(Message.RecipientType.CC, InternetAddress.parse(MANAGER_CC_EMAIL));

            message.setSubject("Important Corporate Update");

            // Personalize the email content
            String emailBody = String.format(
                    "Hello %s,\n\n" +
                            "This is an automated notification. Please review the latest company policies on the portal.\n\n" +
                            "Best Regards,\nHR Team",
                    employee.name.isEmpty() ? "Team Member" : employee.name
            );

            message.setText(emailBody);

            Transport.send(message);
            LOGGER.info("SUCCESS: Email sent to " + employee.email);

        } catch (MessagingException e) {
            LOGGER.severe("FAILED: Could not send email to " + employee.email + " - Error: " + e.getMessage());
        }
    }

    // --- Helper POJO Class ---
    private static class Employee {
        String name;
        String email;

        Employee(String name, String email) {
            this.name = name;
            this.email = email;
        }
    }
}