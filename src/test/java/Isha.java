
// Selenium core classes
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.io.FileHandler;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

// Java IO
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.time.Duration;
import java.util.List;

// Apache POI for Excel
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Isha {

    public static void main(String[] args) {
        WebDriver driver = null;
        Workbook workbook = null;
        FileOutputStream fos = null;

        try {
            // 1. Launch the application in the specified browser
            driver = new ChromeDriver();
            WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
            WebDriverWait shortWait = new WebDriverWait(driver, Duration.ofSeconds(5));
            Actions actions = new Actions(driver);

            driver.manage().window().maximize();
            driver.get("https://ishahomes.com");

            // Optional: wait for DOM ready (helps with early interactions)
            waitUntilPageReady(driver);

            // 2. Handle any popups and the live chat that may appear (safe, non-blocking)
            try {
                WebElement popupClose = shortWait.until(
                        ExpectedConditions.elementToBeClickable(By.id("popup-close"))
                );
                popupClose.click();
                System.out.println("Popup closed");
            } catch (TimeoutException te) {
                System.out.println("No popup found");
            } catch (NoSuchElementException ne) {
                System.out.println("Popup element not present");
            }

            // 3. Navigate to “Completed Projects” page
            By completedProjectsLink = By.xpath("//li[@id='menu-item-25810']//a[normalize-space()='Completed Projects']");
            wait.until(ExpectedConditions.elementToBeClickable(completedProjectsLink)).click();

            // 4. Extract Completed Projects
            By projectCards = By.xpath("//div[@id='module_properties']//a[@role='link']");
            List<WebElement> projects = wait.until(ExpectedConditions.presenceOfAllElementsLocatedBy(projectCards));
            System.out.println("Total Projects: " + projects.size());

            // 5. Display the names of first five completed projects to the console
            for (int i = 0; i < Math.min(5, projects.size()); i++) {
                System.out.println("Project " + (i + 1) + ": " + projects.get(i).getText());
            }

            // 6. Scroll down and click on “Enquire Now” button (if present)
            By enquireNowBtn = By.xpath("//a[normalize-space()='Enquire Now']");
            List<WebElement> enquireButtons = driver.findElements(enquireNowBtn);
            if (!enquireButtons.isEmpty()) {
                WebElement enquire = wait.until(ExpectedConditions.elementToBeClickable(enquireNowBtn));
                scrollIntoView(driver, enquire);
                enquire.click();
                System.out.println("'Enquire Now' clicked");
            } else {
                System.out.println("'Enquire Now' button not found; continuing…");
            }

            // Navigate via menu: Hover “More” → Click “Contact Us”
            By moreMenu = By.xpath("(//a[normalize-space()='More'])[1]");
            WebElement more = wait.until(ExpectedConditions.visibilityOfElementLocated(moreMenu));
            actions.moveToElement(more).perform();

            By contactUs = By.xpath("(//a[normalize-space()='More']/following::ul[@class='dropdown-menu']/li/a[normalize-space()='Contact Us'])[1]");
            wait.until(ExpectedConditions.elementToBeClickable(contactUs)).click();

            // 7. Verify if “Contact Info” text is displayed on the page
            By contactInfoText = By.xpath("//*[contains(normalize-space(), 'Contact Info')]");
            boolean contactInfoVisible = !driver.findElements(contactInfoText).isEmpty() &&
                    wait.until(ExpectedConditions.visibilityOfElementLocated(contactInfoText)).isDisplayed();
            System.out.println("Is 'Contact Info' visible? " + contactInfoVisible);

            // 8. Read and display the email address for contact to console (mailto links)
            By emailLocator = By.xpath("//a[starts-with(@href,'mailto:')]");
            List<WebElement> emailLinks = driver.findElements(emailLocator);
            if (!emailLinks.isEmpty()) {
                for (WebElement emailLink : emailLinks) {
                    String email = emailLink.getText().trim();
                    if (email.isEmpty()) {
                        // sometimes link text is empty; get href and parse
                        String href = emailLink.getAttribute("href");
                        if (href != null && href.startsWith("mailto:")) {
                            email = href.replace("mailto:", "");
                        }
                    }
                    System.out.println("Email: " + email);
                }
            } else {
                System.out.println("No email addresses found with mailto links.");
            }

            // 8b. Collect the list of contact info <p> elements (your original lis XPath)
            By lisXpath = By.xpath("//*[@id='main-wrap']/div/section[3]/div/div[2]/div/div[*]/div/p");
            List<WebElement> lis = wait.until(ExpectedConditions.presenceOfAllElementsLocatedBy(lisXpath));

            // 9. Capture the Screenshot of the result
            File screenshot = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);
            File screenshotDest = new File("contact-page.png");
            FileHandler.copy(screenshot, screenshotDest);
            System.out.println("Screenshot saved at: " + screenshotDest.getAbsolutePath());

            // Write the lis elements to Excel
            workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("Contact Info");
            // Optional: header row
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("Line #");
            header.createCell(1).setCellValue("Text");

            int rowIndex = 1;
            for (int i = 0; i < lis.size(); i++) {
                WebElement el = lis.get(i);
                String text = el.getText().trim();

                Row row = sheet.createRow(rowIndex++);
                row.createCell(0, CellType.NUMERIC).setCellValue(i + 1);
                row.createCell(1, CellType.STRING).setCellValue(text);

                // Debug output to console
                System.out.println(text);
            }

            // Autosize columns
            sheet.autoSizeColumn(0);
            sheet.autoSizeColumn(1);

            // Save Excel to disk
            File excelFile = new File("contact-info.xlsx");
            fos = new FileOutputStream(excelFile);
            workbook.write(fos);
            System.out.println("Excel saved at: " + excelFile.getAbsolutePath());

        } catch (Exception e) {
            e.printStackTrace();
        } finally {
            // Close Excel resources
            if (fos != null) {
                try { fos.close(); } catch (IOException ignored) {}
            }
            if (workbook != null) {
                try { workbook.close(); } catch (IOException ignored) {}
            }
            // 10. Close the browser
            if (driver != null) {
                driver.quit();
            }
        }
    }

    // Helper: Wait for document.readyState === 'complete'
    private static void waitUntilPageReady(WebDriver driver) {
        new WebDriverWait(driver, Duration.ofSeconds(15)).until(d ->
                ((JavascriptExecutor) d).executeScript("return document.readyState").equals("complete"));
    }

    // Helper: Smooth scroll into view
    private static void scrollIntoView(WebDriver driver, WebElement el) {
        ((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView({behavior:'smooth',block:'center'});", el);
    }
}
