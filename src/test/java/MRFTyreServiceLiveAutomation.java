import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;
import io.github.bonigarcia.wdm.WebDriverManager;
import java.io.*;
import java.time.Duration;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.List;

public class MRFTyreServiceLiveAutomation {
    private static String outputDir; 
    private static String logDir; 
    private static final String URL = "https://www.mrftyresandservice.com/login-register";
    private static final int WAIT_SEC = 20;

    // **EXCEL LOG VARIABLES**
    private static Workbook excelLogWorkbook;
    private static Sheet excelLogSheet;
    private static int excelRow = 0;
    
    // **STATIC DRIVER VARIABLE FOR SHUTDOWN HOOK**
    private static WebDriver driver; 

    public static void main(String[] args) {
        // **REGISTER SHUTDOWN HOOK** (reduced role, but kept for unexpected JVM termination)
        Runtime.getRuntime().addShutdownHook(new Thread() {
            @Override
            public void run() {
                System.out.println("\n*** SHUTDOWN HOOK ACTIVATED: Saving log... ***");
                finalizeExcelLog();
            }
        });
        
        // --- Setup WebDriver ---
        WebDriverManager.chromedriver().setup();
        ChromeOptions options = new ChromeOptions();
        options.addArguments("--start-maximized");
        options.addArguments("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) " +
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36");
        // **ADDED: Ignore DNS errors and certificate issues**
        options.setAcceptInsecureCerts(true);
        options.addArguments("--ignore-certificate-errors");
        options.addArguments("--disable-web-security");
        options.addArguments("--allow-running-insecure-content");
        
        // **ASSIGN DRIVER TO STATIC VARIABLE**
        driver = new ChromeDriver(options);
        
        JavascriptExecutor js = (JavascriptExecutor) driver;
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(WAIT_SEC));

        // **CREATE Results & Log FOLDERS WITH DATE-TIME STAMP**
        String timestamp = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd_HH-mm-ss"));
        outputDir = "Results/" + timestamp;
        logDir = "Log/" + timestamp;
        File resultsDir = new File(outputDir);
        if (resultsDir.exists() || resultsDir.mkdirs()) {
            System.out.println("Results folder created: " + outputDir);
        }

        // **CREATE EXCEL LOG**
        File logFolder = new File(logDir);
        if (logFolder.exists() || logFolder.mkdirs()) {
            System.out.println("Log folder created: " + logDir);
            createExcelLog(logDir + "/execution_log.xlsx");
        }

        try {
            // Step 1: Open login page (with retry on network errors)
            System.out.println("Opening login page...");
            boolean pageOpened = false;
            for (int attempt = 1; attempt <= 3; attempt++) {
                try {
                    driver.get(URL);
                    wait.until(ExpectedConditions.presenceOfElementLocated(By.tagName("body")));
                    pageOpened = true;
                    break;
                } catch (Exception e) {
                    System.out.println("Attempt " + attempt + " to open login page failed: " + e.getMessage());
                    if (attempt == 3) throw e;
                    Thread.sleep(5000);
                }
            }
            if (!pageOpened) throw new RuntimeException("Failed to open login page after retries.");

            // Click "By Email ID"
            WebElement byEmailIdRadio = wait.until(ExpectedConditions.elementToBeClickable(
                    By.xpath("//label[@for='byEmailID']")));
            byEmailIdRadio.click();
            System.out.println("'By Email ID' radio button clicked successfully!");
            writeExcelLog("Login", "", "", "", "", "", "", "", "", "", "", "Login setup completed", "SUCCESS", timestamp);

            // --- LOGIN BLOCK ---
            System.out.println("Logging in...");
            WebElement emailField = wait.until(ExpectedConditions.visibilityOfElementLocated(
                    By.xpath("//input[@id='usernameLogin']")));
            emailField.sendKeys("uday.teke@helloec.com");
            WebElement passwordField = driver.findElement(By.xpath("//input[@id='passwordLogin']"));
            passwordField.sendKeys("Uday@$#2025");
            WebElement loginButton = driver.findElement(By.xpath("//a[@onclick='loginUser()']"));
//            js.executeScript("arguments[0].scrollIntoView({block: 'center'});", loginButton);
            loginButton.click();
            System.out.println("Login click performed. Current URL: " + driver.getCurrentUrl());
//            writeExcelLog("Login", "", "", "", "", "", "", "", "", "", "", "Login successful", "SUCCESS", timestamp);

            // Step 2: Read Excel
            String excelPath = "Services check.xlsx"; // Ensure this file is in the project root or update to absolute path
            File excelFileDebug = new File(excelPath);
            System.out.println("Looking for Excel at: " + excelFileDebug.getAbsolutePath());
            if (!excelFileDebug.exists()) {
                throw new FileNotFoundException("Excel file not found at " + excelFileDebug.getAbsolutePath() + ". Place it in the working directory or use absolute path.");
            }
            try (FileInputStream fis = new FileInputStream(excelPath);
                 Workbook workbook = new XSSFWorkbook(fis)) {
                Sheet sheet = workbook.getSheet("Sheet2");
                if (sheet == null) throw new RuntimeException("Sheet2 not found in Excel.");
                int rowCount = sheet.getLastRowNum();
                int processedCount = 0; // Track processed rows

                for (int i = 1; i <= rowCount; i++) {
                    Row row = sheet.getRow(i);
                    if (row == null) continue;

                    processedCount++; // Increment for each valid row processed

                    //String make = row.getCell(0).getStringCellValue().trim().toUpperCase();
                    String make = row.getCell(0).getStringCellValue().trim();
                    //String model = row.getCell(1).getStringCellValue().trim().toUpperCase();
                    String model = row.getCell(1).getStringCellValue().trim();
                    // **READ NUMERIC PRICES FROM EXCEL COLUMNS I,J,K**
                    String balancingPrice = getCellValueAsString(row.getCell(8));
                    String alignmentPrice = getCellValueAsString(row.getCell(9));
                    String nitrogenPrice = getCellValueAsString(row.getCell(10));

                    // **READ COLUMN G FOR SCREENSHOT NAME**
                    String screenshotName = getCellValueAsString(row.getCell(6));
                    String safeScreenshotName = screenshotName.replace("/", "_").replace("\\", "_"); // Sanitize filename
                    String fullScreenshotName = outputDir + "/" + safeScreenshotName + ".png";

                    System.out.println("\nPROCESSING: " + make + " " + model + " (Row " + i + ")");
                    System.out.println("Expected Prices - Balancing: ₹" + balancingPrice + " | Alignment: ₹" + alignmentPrice + " | Nitrogen: ₹" + nitrogenPrice);
                    System.out.println("Screenshot Name: " + fullScreenshotName);

                    boolean stepSuccess = true; // Flag to track if critical steps failed
                    String errorMessage = "";

                    try {
                        // **UPDATED SEARCH URL TO MATCH SUBDOMAIN**
                        boolean searchOpened = false;
                        for (int attempt = 1; attempt <= 3; attempt++) {
                            try {
                                driver.get("https://www.mrftyresandservice.com/search");
                                js.executeScript("document.body.style.transform='scale(0.7)';");
                                searchOpened = true;
                                break;
                            } catch (Exception e) {
                                System.out.println("Attempt " + attempt + " to open search page failed: " + e.getMessage());
                                if (attempt == 3) throw e;
                                Thread.sleep(5000);
                            }
                        }
                        if (!searchOpened) throw new RuntimeException("Failed to open search page.");

                        // Select Make
                        Select makeSelect = new Select(wait.until(ExpectedConditions.visibilityOfElementLocated(
                                By.xpath("//select[contains(@aria-label,'Please select make') or @id='make_name']"))));
                        makeSelect.selectByVisibleText(make);

                        // Select Model
                        Select modelSelect = new Select(wait.until(ExpectedConditions.visibilityOfElementLocated(
                                By.xpath("//select[contains(@aria-label,'Pick your model') or @id='ing_1']"))));
                        modelSelect.selectByVisibleText(model);

                        // Click Search
                        WebElement searchButton = wait.until(ExpectedConditions.elementToBeClickable(
                                By.xpath("//a[@class='searchBtn searchBymodel']")));
                        searchButton.click();

                        // Select tyre
                        selectTyre(driver, wait, js, make, model);
                        Thread.sleep(1500);
                        handleContinuePopup(driver, js, wait);

                        // Add to cart (with retry)
                        addToCartFixed(driver, wait, js, make, model);

                        // Select store (with retry on visibility)
                        if (!selectStoreWithRetry(wait, make, model, fullScreenshotName)) {
                            stepSuccess = false;
                            errorMessage = "Store selection failed - skipping to next vehicle.";
                            System.out.println(errorMessage);
                            writeExcelLog("STORE", make + " " + model, balancingPrice, "SKIPPED", "ERROR",
                                          alignmentPrice, "SKIPPED", "ERROR", nitrogenPrice, "SKIPPED", "ERROR",
                                          errorMessage, "ERROR", fullScreenshotName);
                            continue; // Skip remaining steps for this vehicle
                        }

//                        // --- Date & Time Selection (with quick skip on failure) ---
//                        if (!dateTimeSelection(driver, wait, js, make, model)) {
//                            stepSuccess = false;
//                            errorMessage = "Date/Time selection failed after attempts - skipping to next vehicle.";
//                            System.out.println(errorMessage);
//                            writeExcelLog("DATE_TIME", make + " " + model, balancingPrice, "SKIPPED", "ERROR",
//                                          alignmentPrice, "SKIPPED", "ERROR", nitrogenPrice, "SKIPPED", "ERROR",
//                                          errorMessage, "ERROR", fullScreenshotName);
//                            continue; // Skip remaining steps for this vehicle
//                        }
//
//                        // Wait for navigation to 'Your Cart' page after clicking Proceed
//                        wait.until(ExpectedConditions.urlContains("cart"));
//                        System.out.println("Navigated to Your Cart page: " + driver.getCurrentUrl());
//
//                        // --- Click 'Add More' on the Cart Page (with retry) ---
//                        clickAddMoreWithRetry(wait, js);
//
//                        System.out.println("Clicked 'Add More' link. Navigating to Services page.");
//                        
//                        // Wait for the Services page to load and verify the base prices
//                        wait.until(ExpectedConditions.urlContains("services"));
//                        verifyServicePagePrices(wait, balancingPrice, alignmentPrice, nitrogenPrice, make, model);
//
//                        // --- Service Selection + Screenshot (FIXED) ---
//                        selectAdditionalServices(driver, wait, js, balancingPrice, alignmentPrice, nitrogenPrice, make, model, fullScreenshotName);
//
//                        System.out.println("All services selected & verified. Waiting before next vehicle...");
//                        Thread.sleep(3000);
//
//                    } catch (Exception e) {
//                        stepSuccess = false;
//                        errorMessage = "Unexpected error: " + e.getMessage();
//                        System.out.println(make + " " + model + " : ERROR - " + errorMessage);
//                        writeExcelLog("GENERAL", make + " " + model, balancingPrice, "ERROR", "ERROR",
//                                      alignmentPrice, "ERROR", "ERROR", nitrogenPrice, "ERROR", "ERROR",
//                                      errorMessage, "ERROR", fullScreenshotName);
//                        e.printStackTrace();
//                        // Continue to next vehicle
//                    }
//                    Thread.sleep(2000);
//
//                    // Check if this was the last valid row processed
//                    if (processedCount == rowCount) {
//                        System.out.println("\n*** Last make-model processed. Quitting driver now. ***");
//                        if (driver != null) {
//                            try {
//                                driver.quit();
//                                System.out.println("Browser closed successfully after last vehicle.");
//                                driver = null;
//                            } catch (Exception closeEx) {
//                                System.err.println("Could not close the driver gracefully after last vehicle.");
//                                closeEx.printStackTrace();
//                            }
//                        }
//                        break;
//                    }
//                }
//            } catch (IOException e) {
//                System.out.println("Excel read error: " + e.getMessage());
//                writeExcelLog("Excel", "", "", "", "", "", "", "", "", "", "", "Excel error: " + e.getMessage(), "ERROR", excelPath);
//            }
//        } catch (NoSuchSessionException e) {
//            System.err.println("TEST FAILURE: Session terminated unexpectedly.");
//            System.err.println("Error: " + e.getMessage());
//            writeExcelLog("SESSION FAILURE", "", "", "", "", "", "", "", "", "", "", "NoSuchSessionException: " + e.getMessage(), "ERROR", "");
//            e.printStackTrace();
//        } catch (Exception e) {
//            System.err.println("An unexpected error occurred during execution.");
//            System.err.println("Error: " + e.getMessage());
//            writeExcelLog("GENERAL EXCEPTION", "", "", "", "", "", "", "", "", "", "", "Exception: " + e.getMessage(), "ERROR", "");
//            e.printStackTrace();
//        } finally {
//            System.out.println("\n*** Generating Final Log Summary ***");
//            finalizeExcelLog();
//            
//            if (driver != null) {
//                try {
//                    driver.quit();
//                    System.out.println("Browser closed successfully in finally.");
//                } catch (Exception closeEx) {
//                    System.err.println("Could not close the driver gracefully in finally.");
//                    closeEx.printStackTrace();
//                }
//            }
//        }
//    }
//
//// -------------------------------------------------------------------------
//// HELPER METHODS (unchanged from previous, with null-safety)
//// -------------------------------------------------------------------------
//
//    private static String getCellValueAsString(org.apache.poi.ss.usermodel.Cell cell) {
//        if (cell == null) return "0";
//        switch (cell.getCellType()) {
//            case STRING:
//                return cell.getStringCellValue().trim();
//            case NUMERIC:
//                return String.valueOf((long) cell.getNumericCellValue());
//            default:
//                return "0";
//        }
//    }
//
//    private static void handleContinuePopup(WebDriver driver, JavascriptExecutor js, WebDriverWait wait) {
//        try {
//            Thread.sleep(1000);
//            List<WebElement> continueBtns = driver.findElements(By.xpath("//button[contains(text(),'CONTINUE') or contains(text(),'Continue')] | //a[contains(text(),'CONTINUE') or contains(text(),'Continue')]"));
//            if (!continueBtns.isEmpty()) {
//                WebElement btn = continueBtns.get(0);
//                js.executeScript("arguments[0].click();", btn);
//                System.out.println("CONTINUE popup clicked!");
//                Thread.sleep(2000);
//            }
//        } catch (Exception ignored) {}
//    }
//
//    private static void addToCartFixed(WebDriver driver, WebDriverWait wait, JavascriptExecutor js, String make, String model) {
//        int retries = 3;
//        for (int attempt = 1; attempt <= retries; attempt++) {
//            try {
////                WebElement addToCartBtn = wait.withTimeout(Duration.ofSeconds(10))
////                        .until(ExpectedConditions.elementToBeClickable(
////                                By.xpath("//a[normalize-space()='Add to cart']")));
//                
//                WebElement addToCartBtn = wait.withTimeout(Duration.ofSeconds(10))
//                        .until(ExpectedConditions.elementToBeClickable(
//                                By.xpath("//a[@class='btn' and text()='Add to cart']")));
//                js.executeScript("arguments[0].scrollIntoView({block:'center'});", addToCartBtn);
//                js.executeScript("arguments[0].click();", addToCartBtn);
//                System.out.println("'Add to Cart' clicked successfully for " + make + " " + model);
//                return;
//            } catch (StaleElementReferenceException e) {
//                System.out.println("Stale element on Add to Cart (attempt " + attempt + "), retrying...");
//                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
//            } catch (Exception e) {
//                System.out.println("Add to Cart FAILED on attempt " + attempt + ": " + e.getMessage());
//                if (attempt == retries) throw e;
//                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
//            }
//        }
//    }
//
//    private static boolean selectStoreWithRetry(WebDriverWait wait, String make, String model, String fullScreenshotName) {
//        try {
//            WebElement storeDropdown = wait.until(ExpectedConditions.visibilityOfElementLocated(
//                    By.xpath("//select[@id='stores']")));
//            Select storeSelect = new Select(storeDropdown);
//            String[] preferredStores = {
//                "Bopodi - Deccan Tyres",
//                "Chinchwad Gaon - Vishwanath Tyres",
//                "Hinjewadi - SANT KRUPA TYRES",
//                "Katraj-Kondhwa Road - Shree Laxmi Tyres"
//            };
//            for (String store : preferredStores) {
//                try {
//                    storeSelect.selectByVisibleText(store);
//                    System.out.println("Store selected successfully: " + store + " for " + make + " " + model);
//                    return true;
//                } catch (NoSuchElementException ignored) {
//                    System.out.println("Store not available: " + store);
//                }
//            }
//            System.out.println("None of the preferred stores available for " + make + " " + model);
//            return false;
//        } catch (Exception e) {
//            System.out.println("Store selection failed: " + e.getMessage());
//            return false;
//        }
//    }
//
//    private static void clickAddMoreWithRetry(WebDriverWait wait, JavascriptExecutor js) {
//        int retries = 3;
//        for (int attempt = 1; attempt <= retries; attempt++) {
//            try {
//                WebElement addMoreLink = wait.until(ExpectedConditions.elementToBeClickable(
//                        By.xpath("//a[@class='addMoreServices actionLink 1 fwServices']")));
//                js.executeScript("arguments[0].scrollIntoView({block: 'center'});", addMoreLink);
//                js.executeScript("arguments[0].click();", addMoreLink);
//                return;
//            } catch (Exception e) {
//                System.out.println("Add More click failed (attempt " + attempt + "): " + e.getMessage());
//                if (attempt == retries) throw e;
//                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
//            }
//        }
//    }
//
//    private static void selectTyre(WebDriver driver, WebDriverWait wait, JavascriptExecutor js, String make, String model) {
//        try {
//            List<WebElement> overlayLinks = driver.findElements(By.cssSelector("a.overlay, a.ovelay"));
//            if (!overlayLinks.isEmpty()) {
//                js.executeScript("arguments[0].click();", overlayLinks.get(0));
//                System.out.println(make + " " + model + " : Clicked overlay");
//            } else {
//                WebElement selectButton = wait.until(ExpectedConditions.elementToBeClickable(
//                        By.xpath("(//h2[contains(text(),'SELECT')] | //button[contains(translate(text(),'select','SELECT'),'SELECT')])[1]")));
//                js.executeScript("arguments[0].click();", selectButton);
//                System.out.println(make + " " + model + " : Clicked SELECT");
//            }
//        } catch (Exception e) {
//            System.out.println(make + " " + model + " : No SELECT found");
//        }
//    }
//
//    private static boolean dateTimeSelection(WebDriver driver, WebDriverWait wait, JavascriptExecutor js, String make, String model) {
//        System.out.println("Starting Date & Time Selection for " + make + " " + model);
//        int retries = 3;
//        for (int attempt = 1; attempt <= retries; attempt++) {
//            try {
//                WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(10));
//                WebElement dateInput = shortWait.until(ExpectedConditions.elementToBeClickable(
//                    By.xpath("//input[@id='date' or contains(@class,'date')]")));
//                js.executeScript("arguments[0].scrollIntoView({block: 'center'});", dateInput);
//                dateInput.click();
//                System.out.println("Date picker input clicked.");
//
//                LocalDate targetDate = LocalDate.now().plusDays(3);
//                int targetDayOfMonth = targetDate.getDayOfMonth();
//
//                String dateXPath = String.format(
//                    "//button[text()='%d' and not(contains(@class,'is-disabled')) and not(contains(@class,'is-outside-current-month'))]",
//                    targetDayOfMonth);
//
//                WebElement targetDayElement = shortWait.until(ExpectedConditions.elementToBeClickable(By.xpath(dateXPath)));
//                targetDayElement.click();
//                System.out.println("Selected Target Date: " + targetDate.toString());
//                
//                shortWait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(@class, 'time-slot')] | //ul[contains(@class, 'time-slot')] | //div[@class='slot-container'] | //div[contains(@class,'availableSlot')]")));
//                System.out.println("Time slot container is visible. Proceeding to select time.");
//
//                String[] timeSlots = {
//                    "10:00 AM", "10:30 AM", "11:00 AM", "11:30 AM", "12:00 PM", "12:30 PM", "01:00 PM", 
//                    "01:30 PM", "02:00 PM", "02:30 PM", "03:00 PM", 
//                    "03:30 PM", "04:00 PM", "04:30 PM", "05:00 PM", "05:30 PM", 
//                    "06:00 PM", "06:30 PM", "07:00 PM", "07:30 PM"
//                };
//                boolean slotFound = false;
//                String selectedSlot = "";
//
//                WebDriverWait slotWait = new WebDriverWait(driver, Duration.ofSeconds(10)); 
//                
//                for (String slot : timeSlots) {
//                    String robustSlotXPath = String.format("//*[normalize-space()=normalize-space('%s') or contains(text(),'%s') or @value='%s']", slot, slot, slot);
//
//                    try {
//                        WebElement timeSlot = slotWait
//                            .until(ExpectedConditions.visibilityOfElementLocated(By.xpath(robustSlotXPath)));
//                        
//                        if (timeSlot.isEnabled() && timeSlot.isDisplayed()) {
//                             js.executeScript("arguments[0].click();", timeSlot);
//                             selectedSlot = slot;
//                             slotFound = true;
//                             System.out.println("SELECTED TIME SLOT: " + slot);
//                             break;
//                        } else {
//                            throw new TimeoutException("Slot found but not enabled/displayed: " + slot);
//                        }
//                    } catch (TimeoutException e) {
//                        System.out.println("Skipping unavailable slot: " + slot);
//                        continue;
//                    }
//                }
//
//                if (!slotFound) {
//                    System.out.println(make + " " + model + " : ERROR - ALL TIME SLOTS UNAVAILABLE! Skipping.");
//                    return false;
//                }
//
//                WebElement proceedBtn = shortWait.until(ExpectedConditions.elementToBeClickable(
//                        By.xpath("//a[contains(@class,'btn') and (contains(text(),'Proceed') or contains(text(),'PROCEED') or @id='proceed-booking')]")));
//                
//                js.executeScript("arguments[0].scrollIntoView({block: 'center'});", proceedBtn);
//                proceedBtn.click();
//                System.out.println("Proceed clicked for slot: " + selectedSlot);
//                return true;
//
//            } catch (Exception e) {
//                System.out.println("Date/Time selection failed on attempt " + attempt + ": " + e.getMessage());
//                if (attempt == retries) {
//                    return false;
//                }
//                try { Thread.sleep(3000); } catch (InterruptedException ie) {}
//            }
//        }
//        return false;
//    }
//
//    private static void verifyServicePagePrices(WebDriverWait wait, String expBal, String expAlign, String expNitro, String make, String model) {
//        System.out.println("**STARTING SERVICE PAGE PRICE VERIFICATION (Pre-Selection)**");
//        WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(5));
//        
//        String actualBal = getActualPrice(shortWait, "WHEEL BALANCING (Service Page)", 
//            "//span[@id='balancingCostSpan']", "//span[@id='balancingCostSpan']"); 
//        
//        String actualAlign = getActualPrice(shortWait, "WHEEL ALIGNMENT (Service Page)", 
//            "//body/section[@class='content']/div[@class='wrapper']/div[@class='addServices']/div[@id='pickAddServ']/ul[@class='serviceList col-4']/li[3]/div[1]/span[1]",
//            
//            "//label[normalize-space(text())='WHEEL ALIGNMENT']/ancestor::div[contains(@class, 'serviceWrap')]//span"); 
//            
//        String actualNitro = getActualPrice(shortWait, "NITROGEN FILLING (Service Page)", 
//            "//span[@id='nitrogenCostSpan']", "//span[@id='nitrogenCostSpan']"); 
//
//        actualBal = (actualBal == null || actualBal.isEmpty()) ? "NOT_FOUND" : actualBal;
//        actualAlign = (actualAlign == null || actualAlign.isEmpty()) ? "NOT_FOUND" : actualAlign;
//        actualNitro = (actualNitro == null || actualNitro.isEmpty()) ? "NOT_FOUND" : actualNitro;
//            
//        boolean balMatch = actualBal.equals(expBal);
//        boolean alignMatch = actualAlign.equals(expAlign);
//        boolean nitroMatch = actualNitro.equals(expNitro);
//        
//        String overallStatus = (balMatch && alignMatch && nitroMatch) ? "SUCCESS" : "FAIL";
//        String message = String.format("Base Prices Verified. Bal: %s/%s (%s), Align: %s/%s (%s), Nitro: %s/%s (%s)",
//                                       expBal, actualBal, balMatch ? "MATCH" : "MISMATCH",
//                                       expAlign, actualAlign, alignMatch ? "MATCH" : "MISMATCH",
//                                       expNitro, actualNitro, nitroMatch ? "MATCH" : "MISMATCH");
//                                       
//        System.out.println("   " + message);
//        writeExcelLog("BASE PRICE", make + " " + model, expBal, actualBal, balMatch ? "MATCH" : "MISMATCH",
//                      expAlign, actualAlign, alignMatch ? "MATCH" : "MISMATCH", expNitro, actualNitro, 
//                      nitroMatch ? "MATCH" : "MISMATCH", message, overallStatus, driver.getCurrentUrl());
//    }
//
//    private static void selectAdditionalServices(WebDriver driver, WebDriverWait wait, JavascriptExecutor js,
//                                                String balancingPrice, String alignmentPrice, String nitrogenPrice,
//                                                String make, String model, String fullScreenshotName) {
//        System.out.println("Starting Service Selection...");
//        String actualBalancingPrice = "NOT_FOUND";
//        String actualAlignmentPrice = "NOT_FOUND";
//        String actualNitrogenPrice = "NOT_FOUND";
//
//        try {
//            clickServiceCheckboxWithRetry(wait, js, "//label[@for='balancing']", "Wheel Balancing");
//            Thread.sleep(1500);
//            wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@id='balQuant']//div[@class='content']")));
//            System.out.println("Balancing Popup is visible.");
//            
//            clickDoneWithRetry(wait, js, "//a[normalize-space()='Done' and @onclick='balancingSelected()']", "balancing popup");
//            wait.until(ExpectedConditions.invisibilityOfElementLocated(By.xpath("//div[@id='popup']")));
//            System.out.println("Balancing Popup disappeared.");
//            Thread.sleep(1500);
//
//            clickServiceCheckboxWithRetry(wait, js, "//label[@for='alignment']", "Wheel Alignment");
//
//            clickServiceCheckboxWithRetry(wait, js, "//label[@for='nitrogen']", "Nitrogen Filling");
//            Thread.sleep(1500);
//            wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@id='nitQuant']//div[@class='content']")));
//            System.out.println("Nitrogen Filling Popup is visible.");
//            
//            clickDoneWithRetry(wait, js, "//a[normalize-space()='Done' and @onclick='nitrogenSelected()']", "Nitrogen Filling popup");
//            wait.until(ExpectedConditions.invisibilityOfElementLocated(By.xpath("//div[@id='popup']")));
//            System.out.println("Nitrogen Filling Popup disappeared.");
//
//            Thread.sleep(1000);
//            WebElement proceedButton = wait.until(ExpectedConditions.elementToBeClickable(
//                By.xpath("//a[@class='btn'][normalize-space()='Proceed']")
//            ));
//            js.executeScript("arguments[0].scrollIntoView({block: 'center'});", proceedButton);
//            js.executeScript("arguments[0].click();", proceedButton);
//            System.out.println("**PROCEED BUTTON CLICKED SUCCESSFULLY!**");
//            Thread.sleep(1500);
//            
////            System.out.println("**STARTING CART PAGE PRICE VERIFICATION**");
////            js.executeScript("document.body.style.transform='scale(0.7)';");
////            Thread.sleep(1000);
////            wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath("//div[contains(@class,'cart')]")));
////            
////            WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(5)); 
////            
////            actualBalancingPrice = getActualPrice(shortWait, "Wheel Balancing", 
////                "//tr[@class='services_tyre service_0']//td[3]", 
////                "//td[normalize-space()='Wheel Balancing']/following-sibling::td[contains(@class, 'figures')]"); 
////            
////            actualAlignmentPrice = getActualPrice(shortWait, "Wheel Alignment", 
////                "//tr[@class='services_tyre service_1']//td[3]", 
////                "//td[normalize-space()='Wheel Alignment']/following-sibling::td[contains(@class, 'figures')]"); 
////            
////            actualNitrogenPrice = getActualPrice(shortWait, "Nitrogen Filling", 
////                "//tr[@class='services_tyre service_2 service_nitro']//td[3]", 
////                "//td[normalize-space()='Nitrogen Filling']/following-sibling::td[contains(@class, 'figures')]"); 
////
////            actualBalancingPrice = (actualBalancingPrice == null || actualBalancingPrice.isEmpty()) ? "NOT_FOUND" : actualBalancingPrice;
////            actualAlignmentPrice = (actualAlignmentPrice == null || actualAlignmentPrice.isEmpty()) ? "NOT_FOUND" : actualAlignmentPrice;
////            actualNitrogenPrice = (actualNitrogenPrice == null || actualNitrogenPrice.isEmpty()) ? "NOT_FOUND" : actualNitrogenPrice;
////
////            System.out.println(" Balancing: Expected=₹" + balancingPrice + " | Actual=₹" + actualBalancingPrice);
////            System.out.println(" Alignment: Expected=₹" + alignmentPrice + " | Actual=₹" + actualAlignmentPrice);
////            System.out.println(" Nitrogen: Expected=₹" + nitrogenPrice + " | Actual=₹" + actualNitrogenPrice);
////            
////            writePriceRow(make, model, balancingPrice, actualBalancingPrice, alignmentPrice,
////                            actualAlignmentPrice, nitrogenPrice, actualNitrogenPrice, fullScreenshotName);
////
////            Thread.sleep(1000);
//            js.executeScript("document.body.style.zoom='60%';"); 
//            Thread.sleep(500);
//
//            // **NEW: Scroll down by 4% of the page height**
//            js.executeScript("window.scrollTo(0, document.body.scrollHeight * 0.04);");
//            Thread.sleep(300); // Small wait for scroll to settle
//
//            File screenshot = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
//            org.apache.commons.io.FileUtils.copyFile(screenshot, new File(fullScreenshotName));
//            System.out.println("SCREENSHOT SAVED: " + fullScreenshotName + " (zoomed to 60%, scrolled 4% down)");
//            
//        } catch (Exception e) {
//            System.out.println("Service selection/Cart verification failed: " + e.getMessage());
//            writePriceRow(make, model, balancingPrice, "ERROR", alignmentPrice, "ERROR", nitrogenPrice, "ERROR", fullScreenshotName);
//            throw new RuntimeException("Service selection error", e); 
//        }
//    }
//
//    private static void clickServiceCheckboxWithRetry(WebDriverWait wait, JavascriptExecutor js, String xpath, String serviceName) {
//        int retries = 3;
//        for (int attempt = 1; attempt <= retries; attempt++) {
//            try {
//                WebElement checkbox = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(xpath)));
//                js.executeScript("arguments[0].click();", checkbox);
//                System.out.println("Selected " + serviceName + ".");
//                return;
//            } catch (StaleElementReferenceException | TimeoutException e) {
//                System.out.println(serviceName + " checkbox stale/timeout (attempt " + attempt + "), retrying...");
//                if (attempt == retries) throw e;
//                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
//            }
//        }
//    }
//
//    private static void clickDoneWithRetry(WebDriverWait wait, JavascriptExecutor js, String xpath, String buttonName) {
//        int retries = 3;
//        for (int attempt = 1; attempt <= retries; attempt++) {
//            try {
//                WebElement doneButton = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(xpath)));
//                js.executeScript("arguments[0].click();", doneButton);
//                System.out.println("Clicked 'Done' button on " + buttonName + ".");
//                return;
//            } catch (StaleElementReferenceException | TimeoutException e) {
//                System.out.println(buttonName + " Done button stale/timeout (attempt " + attempt + "), retrying...");
//                if (attempt == retries) throw e;
//                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
//            }
//        }
//    }
//
//    private static String getActualPrice(WebDriverWait shortWait, String serviceName, String originalXpath, String backupXpath) {
//        String actualPrice = "NOT_FOUND";
//        
//        try {
//            WebElement priceElement = shortWait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(originalXpath)));
//            actualPrice = cleanPriceText(priceElement.getText());
//        } catch (TimeoutException ignored) {
//            try {
//                WebElement priceElement = shortWait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(backupXpath)));
//                actualPrice = cleanPriceText(priceElement.getText());
//            } catch (TimeoutException e) {
//                System.out.println(" " + serviceName.toUpperCase() + " PRICE: Element not found via Original or Backup XPath.");
//            } catch (Exception e) {
//                 System.out.println(" " + serviceName.toUpperCase() + " PRICE: Error extracting text.");
//            }
//        } catch (Exception e) {
//             System.out.println(" " + serviceName.toUpperCase() + " PRICE: Error using original XPath.");
//        }
//        return actualPrice;
//    }
//
//    private static String cleanPriceText(String text) {
//        if (text == null || text.isEmpty()) return "NOT_FOUND";
//        return text.trim().replace("₹", "").replace(",", "").replaceAll("[^0-9.]", "");
//    }
//    
//    private static void createExcelLog(String filePath) {
//        try {
//            excelLogWorkbook = new XSSFWorkbook();
//            excelLogSheet = excelLogWorkbook.createSheet("Execution Log");
//            Row header = excelLogSheet.createRow(excelRow++);
//            //header.createCell(0).setCellValue("Timestamp");
//            header.createCell(1).setCellValue("Vehicle");
//            header.createCell(2).setCellValue("Expected Balancing Price");
//            header.createCell(3).setCellValue("Actual Balancing Price");
//            //header.createCell(4).setCellValue("Bal Status");
//            header.createCell(5).setCellValue("Expected Alignment Price");
//            header.createCell(6).setCellValue("Actual Alignment Price");
//            //header.createCell(7).setCellValue("Align Status");
//            header.createCell(8).setCellValue("Expected Nitrogen Price");
//            header.createCell(9).setCellValue("Actual Nitrogen Price");
//            //header.createCell(10).setCellValue("Nitro Status");
//            //header.createCell(11).setCellValue("Screenshot/URL");
//            header.createCell(12).setCellValue("Message");
//            header.createCell(13).setCellValue("Status");
//            System.out.println("Excel log created: " + filePath);
//        } catch (Exception e) {
//            e.printStackTrace();
//        }
//    }
//
//    private static void writeExcelLog(String type, String vehicle, String expBal, String actBal, String balStatus,
//                                    String expAlign, String actAlign, String alignStatus, String expNitro,
//                                    String actNitro, String nitroStatus, String message, String status, String screenshotOrUrl) {
//        if (excelLogSheet == null) return;
//        Row row = excelLogSheet.createRow(excelRow++);
//        row.createCell(0).setCellValue(LocalDateTime.now().toString());
//        row.createCell(1).setCellValue(vehicle);
//        row.createCell(2).setCellValue(expBal);
//        row.createCell(3).setCellValue(actBal);
//        row.createCell(4).setCellValue(balStatus);
//        row.createCell(5).setCellValue(expAlign);
//        row.createCell(6).setCellValue(actAlign);
//        row.createCell(7).setCellValue(alignStatus);
//        row.createCell(8).setCellValue(expNitro);
//        row.createCell(9).setCellValue(actNitro);
//        row.createCell(10).setCellValue(nitroStatus);
//        row.createCell(11).setCellValue(screenshotOrUrl);
//        row.createCell(12).setCellValue(message);
//        row.createCell(13).setCellValue(status);
//    }
//
//    private static void writePriceRow(String make, String model, String balancingPrice, String actualBalancingPrice,
//                                    String alignmentPrice, String actualAlignmentPrice, String nitrogenPrice,
//                                    String actualNitrogenPrice, String screenshotPath) {
//        String balStatus = actualBalancingPrice.equals("NOT_FOUND") || !actualBalancingPrice.equals(balancingPrice) ? "MISMATCH" : "MATCH";
//        String alignStatus = actualAlignmentPrice.equals("NOT_FOUND") || !actualAlignmentPrice.equals(alignmentPrice) ? "MISMATCH" : "MATCH";
//        String nitroStatus = actualNitrogenPrice.equals("NOT_FOUND") || !actualNitrogenPrice.equals(nitrogenPrice) ? "MISMATCH" : "MATCH";
//        String overallStatus = (balStatus.equals("MATCH") && alignStatus.equals("MATCH") && nitroStatus.equals("MATCH")) ? "SUCCESS" : "PARTIAL";
//
//        writeExcelLog("CART PRICE", make + " " + model, balancingPrice, actualBalancingPrice, balStatus,
//                    alignmentPrice, actualAlignmentPrice, alignStatus, nitrogenPrice, actualNitrogenPrice,
//                    nitroStatus, "Cart price verification completed", overallStatus, screenshotPath);
//    }
//
//    private static void finalizeExcelLog() {
//        if (excelLogWorkbook == null) return;
//        try (FileOutputStream fos = new FileOutputStream(logDir + "/execution_log.xlsx")) {
//            excelLogWorkbook.write(fos);
//            System.out.println("Excel log saved: " + logDir + "/execution_log.xlsx");
//        } catch (IOException e) {
//            System.out.println("ERROR: Failed to save Excel log!");
//            e.printStackTrace();
//        }
//    }
//}
                     // --- Date & Time Selection (with quick skip on failure) ---
                        if (!dateTimeSelection(driver, wait, js, make, model)) {
                            stepSuccess = false;
                            errorMessage = "Date/Time selection failed after attempts - skipping to next vehicle.";
                            System.out.println(errorMessage);
                            writeExcelLog("DATE_TIME", make + " " + model, balancingPrice, "SKIPPED", "ERROR",
                                          alignmentPrice, "SKIPPED", "ERROR", nitrogenPrice, "SKIPPED", "ERROR",
                                          errorMessage, "ERROR", fullScreenshotName);
                            continue; // Skip remaining steps for this vehicle
                        }

                        // Wait for navigation to 'Your Cart' page after clicking Proceed
                        wait.until(ExpectedConditions.urlContains("cart"));
                        System.out.println("Navigated to Your Cart page: " + driver.getCurrentUrl());

                        // --- Click 'Add More' on the Cart Page (with retry) ---
                        clickAddMoreWithRetry(wait, js);

                        System.out.println("Clicked 'Add More' link. Navigating to Services page.");
                        
                        // Wait for the Services page to load and verify the base prices
                        wait.until(ExpectedConditions.urlContains("services"));
                        verifyServicePagePrices(wait, balancingPrice, alignmentPrice, nitrogenPrice, make, model);

                        // --- Service Selection + Screenshot (FIXED) ---
                        selectAdditionalServices(driver, wait, js, balancingPrice, alignmentPrice, nitrogenPrice, make, model, fullScreenshotName);

                        System.out.println("All services selected & verified. Waiting before next vehicle...");
                        Thread.sleep(3000);

                    } catch (Exception e) {
                        stepSuccess = false;
                        errorMessage = "Unexpected error: " + e.getMessage();
                        System.out.println(make + " " + model + " : ERROR - " + errorMessage);
                        writeExcelLog("GENERAL", make + " " + model, balancingPrice, "ERROR", "ERROR",
                                      alignmentPrice, "ERROR", "ERROR", nitrogenPrice, "ERROR", "ERROR",
                                      errorMessage, "ERROR", fullScreenshotName);
                        e.printStackTrace();
                        // Continue to next vehicle
                    }
                    Thread.sleep(2000);

                    // Check if this was the last valid row processed
                    if (processedCount == rowCount) {
                        System.out.println("\n*** Last make-model processed. Quitting driver now. ***");
                        if (driver != null) {
                            try {
                                driver.quit();
                                System.out.println("Browser closed successfully after last vehicle.");
                                driver = null;
                            } catch (Exception closeEx) {
                                System.err.println("Could not close the driver gracefully after last vehicle.");
                                closeEx.printStackTrace();
                            }
                        }
                        break;
                    }
                }
            } catch (IOException e) {
                System.out.println("Excel read error: " + e.getMessage());
                writeExcelLog("Excel", "", "", "", "", "", "", "", "", "", "", "Excel error: " + e.getMessage(), "ERROR", excelPath);
            }
        } catch (NoSuchSessionException e) {
            System.err.println("TEST FAILURE: Session terminated unexpectedly.");
            System.err.println("Error: " + e.getMessage());
            writeExcelLog("SESSION FAILURE", "", "", "", "", "", "", "", "", "", "", "NoSuchSessionException: " + e.getMessage(), "ERROR", "");
            e.printStackTrace();
        } catch (Exception e) {
            System.err.println("An unexpected error occurred during execution.");
            System.err.println("Error: " + e.getMessage());
            writeExcelLog("GENERAL EXCEPTION", "", "", "", "", "", "", "", "", "", "", "Exception: " + e.getMessage(), "ERROR", "");
            e.printStackTrace();
        } finally {
            System.out.println("\n*** Generating Final Log Summary ***");
            finalizeExcelLog();
            
            if (driver != null) {
                try {
                    driver.quit();
                    System.out.println("Browser closed successfully in finally.");
                } catch (Exception closeEx) {
                    System.err.println("Could not close the driver gracefully in finally.");
                    closeEx.printStackTrace();
                }
            }
        }
    }

// -------------------------------------------------------------------------
// HELPER METHODS (unchanged from previous, with null-safety)
// -------------------------------------------------------------------------

    private static String getCellValueAsString(org.apache.poi.ss.usermodel.Cell cell) {
        if (cell == null) return "0";
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue().trim();
            case NUMERIC:
                return String.valueOf((long) cell.getNumericCellValue());
            default:
                return "0";
        }
    }

    private static void handleContinuePopup(WebDriver driver, JavascriptExecutor js, WebDriverWait wait) {
        try {
            Thread.sleep(1000);
            List<WebElement> continueBtns = driver.findElements(By.xpath("//button[contains(text(),'CONTINUE') or contains(text(),'Continue')] | //a[contains(text(),'CONTINUE') or contains(text(),'Continue')]"));
            if (!continueBtns.isEmpty()) {
                WebElement btn = continueBtns.get(0);
                js.executeScript("arguments[0].click();", btn);
                System.out.println("CONTINUE popup clicked!");
                Thread.sleep(2000);
            }
        } catch (Exception ignored) {}
    }

    private static void addToCartFixed(WebDriver driver, WebDriverWait wait, JavascriptExecutor js, String make, String model) {
        int retries = 3;
        for (int attempt = 1; attempt <= retries; attempt++) {
            try {
//                WebElement addToCartBtn = wait.withTimeout(Duration.ofSeconds(10))
//                        .until(ExpectedConditions.elementToBeClickable(
//                                By.xpath("//a[normalize-space()='Add to cart']")));
                
                WebElement addToCartBtn = wait.withTimeout(Duration.ofSeconds(10))
                        .until(ExpectedConditions.elementToBeClickable(
                                By.xpath("//a[@class='btn' and text()='Add to cart']")));
                js.executeScript("arguments[0].scrollIntoView({block:'center'});", addToCartBtn);
                js.executeScript("arguments[0].click();", addToCartBtn);
                System.out.println("'Add to Cart' clicked successfully for " + make + " " + model);
                return;
            } catch (StaleElementReferenceException e) {
                System.out.println("Stale element on Add to Cart (attempt " + attempt + "), retrying...");
                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
            } catch (Exception e) {
                System.out.println("Add to Cart FAILED on attempt " + attempt + ": " + e.getMessage());
                if (attempt == retries) throw e;
                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
            }
        }
    }

    private static boolean selectStoreWithRetry(WebDriverWait wait, String make, String model, String fullScreenshotName) {
        try {
            WebElement storeDropdown = wait.until(ExpectedConditions.visibilityOfElementLocated(
                    By.xpath("//select[@id='stores']")));
            Select storeSelect = new Select(storeDropdown);
            String[] preferredStores = {
                "Bopodi - Deccan Tyres",
                "Chinchwad Gaon - Vishwanath Tyres",
                "Hinjewadi - SANT KRUPA TYRES",
                "Katraj-Kondhwa Road - Shree Laxmi Tyres",
                "PARWATI, SINHGAD ROAD - RAJGAD TYRES",
                "PAUD ROAD - VINAYAK TYRES",
                "TRIVENI NAGAR - Vikramaditya Tyres",
                "Tathawade - Satguru Tyres",
                "Viman Nagar - Kings Tyres",
                "WADGAON BK - SINHAGAD TYRES",
            };
            for (String store : preferredStores) {
                try {
                    storeSelect.selectByVisibleText(store);
                    System.out.println("Store selected successfully: " + store + " for " + make + " " + model);
                    return true;
                } catch (NoSuchElementException ignored) {
                    System.out.println("Store not available: " + store);
                }
            }
            System.out.println("None of the preferred stores available for " + make + " " + model);
            return false;
        } catch (Exception e) {
            System.out.println("Store selection failed: " + e.getMessage());
            return false;
        }
    }

    private static void clickAddMoreWithRetry(WebDriverWait wait, JavascriptExecutor js) {
        int retries = 3;
        for (int attempt = 1; attempt <= retries; attempt++) {
            try {
                WebElement addMoreLink = wait.until(ExpectedConditions.elementToBeClickable(
                        By.xpath("//a[@class='addMoreServices actionLink 1 fwServices']")));
                js.executeScript("arguments[0].scrollIntoView({block: 'center'});", addMoreLink);
                js.executeScript("arguments[0].click();", addMoreLink);
                return;
            } catch (Exception e) {
                System.out.println("Add More click failed (attempt " + attempt + "): " + e.getMessage());
                if (attempt == retries) throw e;
                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
            }
        }
    }

    private static void selectTyre(WebDriver driver, WebDriverWait wait, JavascriptExecutor js, String make, String model) {
        try {
            List<WebElement> overlayLinks = driver.findElements(By.cssSelector("a.overlay, a.ovelay"));
            if (!overlayLinks.isEmpty()) {
                js.executeScript("arguments[0].click();", overlayLinks.get(0));
                System.out.println(make + " " + model + " : Clicked overlay");
            } else {
                WebElement selectButton = wait.until(ExpectedConditions.elementToBeClickable(
                        By.xpath("(//h2[contains(text(),'SELECT')] | //button[contains(translate(text(),'select','SELECT'),'SELECT')])[1]")));
                js.executeScript("arguments[0].click();", selectButton);
                System.out.println(make + " " + model + " : Clicked SELECT");
            }
        } catch (Exception e) {
            System.out.println(make + " " + model + " : No SELECT found");
        }
    }

//    private static boolean dateTimeSelection(WebDriver driver, WebDriverWait wait, JavascriptExecutor js, String make, String model) {
//        System.out.println("Starting Date & Time Selection for " + make + " " + model);
//        int retries = 3;
//        for (int attempt = 1; attempt <= retries; attempt++) {
//            try {
//                WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(10));
//                WebElement dateInput = shortWait.until(ExpectedConditions.elementToBeClickable(
//                    By.xpath("//input[@id='date' or contains(@class,'date')]")));
//                js.executeScript("arguments[0].scrollIntoView({block: 'center'});", dateInput);
//                dateInput.click();
//                System.out.println("Date picker input clicked.");
//
//                LocalDate today = LocalDate.now(); // Get today's date for comparison
//                LocalDate targetDate = today.plusDays(4);
//                int targetDayOfMonth = targetDate.getDayOfMonth();
//                
//                // --- FIX: MONTH NAVIGATION CHECK ---
//                // If the target date is in a different month, navigate to the next month.
//                // Using ChronoUnit.MONTHS.between is robust for year changes too, though simple monthValue comparison is usually enough for +4 days.
//                if (ChronoUnit.MONTHS.between(today, targetDate) > 0) {
//                    // XPath for the 'Next Month' button (Based on the common 'pika-next' class)
//                    String nextMonthXPath = "//button[@class='pika-next']";
//                    System.out.println("Target date is in the next month. Clicking 'Next Month' button.");
//
//                    WebElement nextMonthButton = shortWait.until(ExpectedConditions.elementToBeClickable(By.xpath(nextMonthXPath)));
//                    nextMonthButton.click();
//                    
//                    // Add a brief wait to allow the calendar to transition
//                    try { Thread.sleep(500); } catch (InterruptedException ie) {}
//                }
//                // ------------------------------------
//
//                String dateXPath = String.format(
//                    "//button[text()='%d' and not(contains(@class,'is-disabled'))]", // Removed is-outside-current-month as the correct month is now visible
//                    targetDayOfMonth);
//
//                WebElement targetDayElement = shortWait.until(ExpectedConditions.elementToBeClickable(By.xpath(dateXPath)));
//                targetDayElement.click();
//                System.out.println("Selected Target Date: " + targetDate.toString());
//                // ... (rest of your date selection and time slot logic)
//                
//                // --- Time Slot Selection (Unchanged) ---
//                shortWait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[contains(@class, 'time-slot')] | //ul[contains(@class, 'time-slot')] | //div[@class='slot-container'] | //div[contains(@class,'availableSlot')]")));
//                System.out.println("Time slot container is visible. Proceeding to select time.");
//
//                String[] timeSlots = {
//                    "10:00 AM", "10:30 AM", "11:00 AM", "11:30 AM", "12:00 PM", "12:30 PM", "01:00 PM", 
//                    "01:30 PM", "02:00 PM", "02:30 PM", "03:00 PM", 
//                    "03:30 PM", "04:00 PM", "04:30 PM", "05:00 PM", "05:30 PM", 
//                    "06:00 PM", "06:30 PM", "07:00 PM", "07:30 PM"
//                };
//                boolean slotFound = false;
//                String selectedSlot = "";
//
//                WebDriverWait slotWait = new WebDriverWait(driver, Duration.ofSeconds(10)); 
//                
//                for (String slot : timeSlots) {
//                    String robustSlotXPath = String.format("//*[normalize-space()=normalize-space('%s') or contains(text(),'%s') or @value='%s']", slot, slot, slot);
//
//                    try {
//                        WebElement timeSlot = slotWait
//                            .until(ExpectedConditions.visibilityOfElementLocated(By.xpath(robustSlotXPath)));
//                        
//                        if (timeSlot.isEnabled() && timeSlot.isDisplayed()) {
//                             js.executeScript("arguments[0].click();", timeSlot);
//                             selectedSlot = slot;
//                             slotFound = true;
//                             System.out.println("SELECTED TIME SLOT: " + slot);
//                             break;
//                        } else {
//                            throw new TimeoutException("Slot found but not enabled/displayed: " + slot);
//                        }
//                    } catch (TimeoutException e) {
//                        System.out.println("Skipping unavailable slot: " + slot);
//                        continue;
//                    }
//                }
//
//                if (!slotFound) {
//                    System.out.println(make + " " + model + " : ERROR - ALL TIME SLOTS UNAVAILABLE! Skipping.");
//                    return false;
//                }
//
//                WebElement proceedBtn = shortWait.until(ExpectedConditions.elementToBeClickable(
//                        By.xpath("//a[contains(@class,'btn') and (contains(text(),'Proceed') or contains(text(),'PROCEED') or @id='proceed-booking')]")));
//                
//                js.executeScript("arguments[0].scrollIntoView({block: 'center'});", proceedBtn);
//                proceedBtn.click();
//                System.out.println("Proceed clicked for slot: " + selectedSlot);
//                return true;
//
//            } catch (Exception e) {
//                System.out.println("Date/Time selection failed on attempt " + attempt + ": " + e.getMessage());
//                if (attempt == retries) {
//                    return false;
//                }
//                try { Thread.sleep(3000); } catch (InterruptedException ie) {}
//            }
//        }
//        return false;
//    }
    
    private static boolean dateTimeSelection(WebDriver driver, WebDriverWait wait, JavascriptExecutor js, String make, String model) {
        System.out.println(">>> DATE-TIME for " + make + " " + model);
        int maxRetries = 3;

        for (int attempt = 1; attempt <= maxRetries; attempt++) {
            try {
                WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(12));

                // 1. Open calendar
                WebElement dateInput = shortWait.until(ExpectedConditions.elementToBeClickable(
                    By.xpath("//input[@id='date' or contains(@class,'date')]")));
                js.executeScript("arguments[0].scrollIntoView({block: 'center'});", dateInput);
                js.executeScript("arguments[0].click();", dateInput);
                System.out.println("Calendar opened");
                Thread.sleep(1200);
                
               // 2. SELECT 4rth NOVEMBER DIRECTLY FROM CALENDER
                String november4thXPath = "//button[@data-pika-year='2025' and @data-pika-month='10' and @data-pika-day='4']";
                
                System.out.println("Attempting to click November 4th...");

                try {
                    // Wait for the element to be clickable
                    WebElement targetDayElement = shortWait.until(
                        ExpectedConditions.elementToBeClickable(By.xpath(november4thXPath))
                    );

                    // Click the element
                    targetDayElement.click();
                    
                    System.out.println("Successfully clicked November 4th (data-pika-day='4').");

                } catch (Exception e) {
                    System.err.println("Failed to click November 4th. Check if the November calendar is visible. Error: " + e.getMessage());
                }
            
                Thread.sleep(800);

                // 3. Select available time slot
                String[] timeSlots = {"10:00 AM", "10:30 AM", "11:00 AM", "11:30 AM", "12:00 PM", "12:30 PM",
                                      "01:00 PM", "01:30 PM", "02:00 PM", "02:30 PM", "03:00 PM", "03:30 PM",
                                      "04:00 PM", "04:30 PM", "05:00 PM", "05:30 PM", "06:00 PM"};

                boolean slotSelected = false;
                for (String slot : timeSlots) {
                    String slotXPath = String.format("//*[normalize-space(text())='%s' and not(contains(@class, 'disabled'))]", slot);
                    try {
                        WebElement timeSlot = shortWait.until(ExpectedConditions.elementToBeClickable(By.xpath(slotXPath)));
                        js.executeScript("arguments[0].click();", timeSlot);
                        System.out.println("Time selected: " + slot);
                        slotSelected = true;
                        break;
                    } catch (TimeoutException ignored) {}
                }

                if (!slotSelected) {
                    System.out.println("No time slot available");
                    if (attempt == maxRetries) return false;
                    continue;
                }

                // 4. Click Proceed
                WebElement proceedBtn = shortWait.until(ExpectedConditions.elementToBeClickable(
                    By.xpath("//a[contains(@class, 'btn') and contains(text(), 'Proceed')]")));
                js.executeScript("arguments[0].click();", proceedBtn);
                System.out.println("Proceed clicked");
                return true;

            } catch (Exception e) {
                System.out.println("Attempt " + attempt + " failed: " + e.getMessage());
                if (attempt == maxRetries) return false;
                try { Thread.sleep(3000); } catch (InterruptedException ignored) {}
            }
        }
        return false;
    }

    private static void verifyServicePagePrices(WebDriverWait wait, String expBal, String expAlign, String expNitro, String make, String model) {
        System.out.println("**STARTING SERVICE PAGE PRICE VERIFICATION (Pre-Selection)**");
        WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(5));
        
        String actualBal = getActualPrice(shortWait, "WHEEL BALANCING (Service Page)", 
            "//span[@id='balancingCostSpan']", "//span[@id='balancingCostSpan']"); 
        
        String actualAlign = getActualPrice(shortWait, "WHEEL ALIGNMENT (Service Page)", 
            "//body/section[@class='content']/div[@class='wrapper']/div[@class='addServices']/div[@id='pickAddServ']/ul[@class='serviceList col-4']/li[3]/div[1]/span[1]",
            
            "//label[normalize-space(text())='WHEEL ALIGNMENT']/ancestor::div[contains(@class, 'serviceWrap')]//span"); 
            
        String actualNitro = getActualPrice(shortWait, "NITROGEN FILLING (Service Page)", 
            "//span[@id='nitrogenCostSpan']", "//span[@id='nitrogenCostSpan']"); 

        actualBal = (actualBal == null || actualBal.isEmpty()) ? "NOT_FOUND" : actualBal;
        actualAlign = (actualAlign == null || actualAlign.isEmpty()) ? "NOT_FOUND" : actualAlign;
        actualNitro = (actualNitro == null || actualNitro.isEmpty()) ? "NOT_FOUND" : actualNitro;
            
        boolean balMatch = actualBal.equals(expBal);
        boolean alignMatch = actualAlign.equals(expAlign);
        boolean nitroMatch = actualNitro.equals(expNitro);
        
        String overallStatus = (balMatch && alignMatch && nitroMatch) ? "SUCCESS" : "FAIL";
        String message = String.format("Base Prices Verified. Bal: %s/%s (%s), Align: %s/%s (%s), Nitro: %s/%s (%s)",
                                       expBal, actualBal, balMatch ? "MATCH" : "MISMATCH",
                                       expAlign, actualAlign, alignMatch ? "MATCH" : "MISMATCH",
                                       expNitro, actualNitro, nitroMatch ? "MATCH" : "MISMATCH");
                                       
        System.out.println("   " + message);
        writeExcelLog("BASE PRICE", make + " " + model, expBal, actualBal, balMatch ? "MATCH" : "MISMATCH",
                      expAlign, actualAlign, alignMatch ? "MATCH" : "MISMATCH", expNitro, actualNitro, 
                      nitroMatch ? "MATCH" : "MISMATCH", message, overallStatus, driver.getCurrentUrl());
    }

    private static void selectAdditionalServices(WebDriver driver, WebDriverWait wait, JavascriptExecutor js,
                                                String balancingPrice, String alignmentPrice, String nitrogenPrice,
                                                String make, String model, String fullScreenshotName) {
        System.out.println("Starting Service Selection...");
        try {
            clickServiceCheckboxWithRetry(wait, js, "//label[@for='balancing']", "Wheel Balancing");
            Thread.sleep(1500);
            wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@id='balQuant']//div[@class='content']")));
            System.out.println("Balancing Popup is visible.");
            
            clickDoneWithRetry(wait, js, "//a[normalize-space()='Done' and @onclick='balancingSelected()']", "balancing popup");
            wait.until(ExpectedConditions.invisibilityOfElementLocated(By.xpath("//div[@id='popup']")));
            System.out.println("Balancing Popup disappeared.");
            Thread.sleep(1500);

            clickServiceCheckboxWithRetry(wait, js, "//label[@for='alignment']", "Wheel Alignment");

            clickServiceCheckboxWithRetry(wait, js, "//label[@for='nitrogen']", "Nitrogen Filling");
            Thread.sleep(1500);
            wait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath("//div[@id='nitQuant']//div[@class='content']")));
            System.out.println("Nitrogen Filling Popup is visible.");
            
            clickDoneWithRetry(wait, js, "//a[normalize-space()='Done' and @onclick='nitrogenSelected()']", "Nitrogen Filling popup");
            wait.until(ExpectedConditions.invisibilityOfElementLocated(By.xpath("//div[@id='popup']")));
            System.out.println("Nitrogen Filling Popup disappeared.");

            Thread.sleep(1000);
            WebElement proceedButton = wait.until(ExpectedConditions.elementToBeClickable(
                By.xpath("//a[@class='btn'][normalize-space()='Proceed']")
            ));
            js.executeScript("arguments[0].scrollIntoView({block: 'center'});", proceedButton);
            js.executeScript("arguments[0].click();", proceedButton);
            System.out.println("**PROCEED BUTTON CLICKED SUCCESSFULLY!**");
            Thread.sleep(1500);
            
//            System.out.println("**STARTING CART PAGE PRICE VERIFICATION**");
//            js.executeScript("document.body.style.transform='scale(0.7)';");
//            Thread.sleep(1000);
//            wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath("//div[contains(@class,'cart')]")));
//            
//            WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(5)); 
//            
//            actualBalancingPrice = getActualPrice(shortWait, "Wheel Balancing", 
//                "//tr[@class='services_tyre service_0']//td[3]", 
//                "//td[normalize-space()='Wheel Balancing']/following-sibling::td[contains(@class, 'figures')]"); 
//            
//            actualAlignmentPrice = getActualPrice(shortWait, "Wheel Alignment", 
//                "//tr[@class='services_tyre service_1']//td[3]", 
//                "//td[normalize-space()='Wheel Alignment']/following-sibling::td[contains(@class, 'figures')]"); 
//            
//            actualNitrogenPrice = getActualPrice(shortWait, "Nitrogen Filling", 
//                "//tr[@class='services_tyre service_2 service_nitro']//td[3]", 
//                "//td[normalize-space()='Nitrogen Filling']/following-sibling::td[contains(@class, 'figures')]"); 
//
//            actualBalancingPrice = (actualBalancingPrice == null || actualBalancingPrice.isEmpty()) ? "NOT_FOUND" : actualBalancingPrice;
//            actualAlignmentPrice = (actualAlignmentPrice == null || actualAlignmentPrice.isEmpty()) ? "NOT_FOUND" : actualAlignmentPrice;
//            actualNitrogenPrice = (actualNitrogenPrice == null || actualNitrogenPrice.isEmpty()) ? "NOT_FOUND" : actualNitrogenPrice;
//
//            System.out.println(" Balancing: Expected=₹" + balancingPrice + " | Actual=₹" + actualBalancingPrice);
//            System.out.println(" Alignment: Expected=₹" + alignmentPrice + " | Actual=₹" + actualAlignmentPrice);
//            System.out.println(" Nitrogen: Expected=₹" + nitrogenPrice + " | Actual=₹" + actualNitrogenPrice);
//            
//            writePriceRow(make, model, balancingPrice, actualBalancingPrice, alignmentPrice,
//                            actualAlignmentPrice, nitrogenPrice, actualNitrogenPrice, fullScreenshotName);
//
//            Thread.sleep(1000);
            js.executeScript("document.body.style.zoom='60%';"); 
            Thread.sleep(500);

            // **NEW: Scroll down by 4% of the page height**
            js.executeScript("window.scrollTo(0, document.body.scrollHeight * 0.04);");
            Thread.sleep(300); // Small wait for scroll to settle

            File screenshot = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
            org.apache.commons.io.FileUtils.copyFile(screenshot, new File(fullScreenshotName));
            System.out.println("SCREENSHOT SAVED: " + fullScreenshotName + " (zoomed to 60%, scrolled 4% down)");
            
        } catch (Exception e) {
            System.out.println("Service selection/Cart verification failed: " + e.getMessage());
            writePriceRow(make, model, balancingPrice, "ERROR", alignmentPrice, "ERROR", nitrogenPrice, "ERROR", fullScreenshotName);
            throw new RuntimeException("Service selection error", e); 
        }
    }

    private static void clickServiceCheckboxWithRetry(WebDriverWait wait, JavascriptExecutor js, String xpath, String serviceName) {
        int retries = 3;
        for (int attempt = 1; attempt <= retries; attempt++) {
            try {
                WebElement checkbox = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(xpath)));
                js.executeScript("arguments[0].click();", checkbox);
                System.out.println("Selected " + serviceName + ".");
                return;
            } catch (StaleElementReferenceException | TimeoutException e) {
                System.out.println(serviceName + " checkbox stale/timeout (attempt " + attempt + "), retrying...");
                if (attempt == retries) throw e;
                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
            }
        }
    }

    private static void clickDoneWithRetry(WebDriverWait wait, JavascriptExecutor js, String xpath, String buttonName) {
        int retries = 3;
        for (int attempt = 1; attempt <= retries; attempt++) {
            try {
                WebElement doneButton = wait.until(ExpectedConditions.elementToBeClickable(By.xpath(xpath)));
                js.executeScript("arguments[0].click();", doneButton);
                System.out.println("Clicked 'Done' button on " + buttonName + ".");
                return;
            } catch (StaleElementReferenceException | TimeoutException e) {
                System.out.println(buttonName + " Done button stale/timeout (attempt " + attempt + "), retrying...");
                if (attempt == retries) throw e;
                try { Thread.sleep(2000); } catch (InterruptedException ie) {}
            }
        }
    }

    private static String getActualPrice(WebDriverWait shortWait, String serviceName, String originalXpath, String backupXpath) {
        String actualPrice = "NOT_FOUND";
        
        try {
            WebElement priceElement = shortWait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(originalXpath)));
            actualPrice = cleanPriceText(priceElement.getText());
        } catch (TimeoutException ignored) {
            try {
                WebElement priceElement = shortWait.until(ExpectedConditions.visibilityOfElementLocated(By.xpath(backupXpath)));
                actualPrice = cleanPriceText(priceElement.getText());
            } catch (TimeoutException e) {
                System.out.println(" " + serviceName.toUpperCase() + " PRICE: Element not found via Original or Backup XPath.");
            } catch (Exception e) {
                 System.out.println(" " + serviceName.toUpperCase() + " PRICE: Error extracting text.");
            }
        } catch (Exception e) {
             System.out.println(" " + serviceName.toUpperCase() + " PRICE: Error using original XPath.");
        }
        return actualPrice;
    }

    private static String cleanPriceText(String text) {
        if (text == null || text.isEmpty()) return "NOT_FOUND";
        return text.trim().replace("₹", "").replace(",", "").replaceAll("[^0-9.]", "");
    }
    
    private static void createExcelLog(String filePath) {
        try {
            excelLogWorkbook = new XSSFWorkbook();
            excelLogSheet = excelLogWorkbook.createSheet("Execution Log");
            Row header = excelLogSheet.createRow(excelRow++);
            //header.createCell(0).setCellValue("Timestamp");
            header.createCell(1).setCellValue("Vehicle");
            header.createCell(2).setCellValue("Expected Balancing Price");
            header.createCell(3).setCellValue("Actual Balancing Price");
            //header.createCell(4).setCellValue("Bal Status");
            header.createCell(5).setCellValue("Expected Alignment Price");
            header.createCell(6).setCellValue("Actual Alignment Price");
            //header.createCell(7).setCellValue("Align Status");
            header.createCell(8).setCellValue("Expected Nitrogen Price");
            header.createCell(9).setCellValue("Actual Nitrogen Price");
            //header.createCell(10).setCellValue("Nitro Status");
            //header.createCell(11).setCellValue("Screenshot/URL");
            header.createCell(12).setCellValue("Message");
            header.createCell(13).setCellValue("Status");
            System.out.println("Excel log created: " + filePath);
        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    private static void writeExcelLog(String type, String vehicle, String expBal, String actBal, String balStatus,
                                    String expAlign, String actAlign, String alignStatus, String expNitro,
                                    String actNitro, String nitroStatus, String message, String status, String screenshotOrUrl) {
        if (excelLogSheet == null) return;
        Row row = excelLogSheet.createRow(excelRow++);
        row.createCell(0).setCellValue(LocalDateTime.now().toString());
        row.createCell(1).setCellValue(vehicle);
        row.createCell(2).setCellValue(expBal);
        row.createCell(3).setCellValue(actBal);
        row.createCell(4).setCellValue(balStatus);
        row.createCell(5).setCellValue(expAlign);
        row.createCell(6).setCellValue(actAlign);
        row.createCell(7).setCellValue(alignStatus);
        row.createCell(8).setCellValue(expNitro);
        row.createCell(9).setCellValue(actNitro);
        row.createCell(10).setCellValue(nitroStatus);
        row.createCell(11).setCellValue(screenshotOrUrl);
        row.createCell(12).setCellValue(message);
        row.createCell(13).setCellValue(status);
    }

    private static void writePriceRow(String make, String model, String balancingPrice, String actualBalancingPrice,
                                    String alignmentPrice, String actualAlignmentPrice, String nitrogenPrice,
                                    String actualNitrogenPrice, String screenshotPath) {
        String balStatus = actualBalancingPrice.equals("NOT_FOUND") || !actualBalancingPrice.equals(balancingPrice) ? "MISMATCH" : "MATCH";
        String alignStatus = actualAlignmentPrice.equals("NOT_FOUND") || !actualAlignmentPrice.equals(alignmentPrice) ? "MISMATCH" : "MATCH";
        String nitroStatus = actualNitrogenPrice.equals("NOT_FOUND") || !actualNitrogenPrice.equals(nitrogenPrice) ? "MISMATCH" : "MATCH";
        String overallStatus = (balStatus.equals("MATCH") && alignStatus.equals("MATCH") && nitroStatus.equals("MATCH")) ? "SUCCESS" : "PARTIAL";

        writeExcelLog("CART PRICE", make + " " + model, balancingPrice, actualBalancingPrice, balStatus,
                    alignmentPrice, actualAlignmentPrice, alignStatus, nitrogenPrice, actualNitrogenPrice,
                    nitroStatus, "Cart price verification completed", overallStatus, screenshotPath);
    }

    private static void finalizeExcelLog() {
        if (excelLogWorkbook == null) return;
        try (FileOutputStream fos = new FileOutputStream(logDir + "/execution_log.xlsx")) {
            excelLogWorkbook.write(fos);
            System.out.println("Excel log saved: " + logDir + "/execution_log.xlsx");
        } catch (IOException e) {
            System.out.println("ERROR: Failed to save Excel log!");
            e.printStackTrace();
        }
    }
}