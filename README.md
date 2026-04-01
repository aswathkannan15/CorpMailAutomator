# 🚀 CorpMailAutomator

A multithreaded Java application that automates sending personalized emails to a bulk list of employees from an Excel (`.xlsx`) file. 

## ✨ Features
* **Reads Excel Files:** Uses Apache POI to parse employee data directly from `.xlsx` spreadsheets.
* **Safe Multithreading:** Uses a Fixed Thread Pool to send emails concurrently without triggering spam limits.
* **Privacy Focused:** Sends emails individually (using the `TO` field) so employees do not see each other's email addresses.
* **Automatic CC:** Automatically includes a manager/admin in the `CC` line of every single email.
* **Secure:** Uses System Environment Variables so passwords are never hardcoded into the source code.
* **Fault Tolerant:** Automatically detects and skips empty rows or invalid email addresses without crashing.

## 🛠️ Setup & Installation

1. **Clone the repository:**
   `git clone https://github.com/YourUsername/CorpMailAutomator.git`
2. **Install Dependencies:**
   Ensure you have Maven installed and load the `pom.xml` to download Apache POI and Jakarta Mail.
3. **Set up the Excel File:**
   Place an `employees.xlsx` file in the root directory. Column A must be the Employee Name, and Column C must be the Email Address. (A dummy file is included for testing).

## 🔐 Environment Variables
You must configure the following environment variables on your system or in your IDE before running the application:
* `SENDER_EMAIL`: Your sending email address (e.g., your.email@gmail.com).
* `SENDER_PASSWORD`: Your 16-digit App Password (Do NOT use your standard email password).
* `MANAGER_CC_EMAIL`: The email address that should be copied on all outgoing mail.

## 🚀 How to Run
Run the `main` method in `CorpMailAutomator.java`. The console will log the success or failure of each individual email.
