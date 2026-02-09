import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.interactions.Actions;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.testng.annotations.AfterClass;
import org.testng.annotations.BeforeClass;
import org.testng.annotations.Test;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.List;

public class IshaHomesTestNG {
    WebDriver driver;

    @BeforeClass
    public void setup() {
        // 1. Launch the application
        driver = new ChromeDriver();
        driver.manage().window().maximize();
        driver.get("https://ishahomes.com");
    }

    @Test(priority = 1)
    public void handlePopupsAndNavigate() throws InterruptedException {
        Thread.sleep(3000);

        // 2. Handle popups
        try {
            WebElement popup = driver.findElement(By.id("popup-close"));
            popup.click();
            System.out.println("Popup closed");
        } catch (Exception e) {
            System.out.println("No popup found");
        }

        // 3. Navigate to Completed Projects
        driver.findElement(By.xpath("//a[@class='livprop_close']/b")).click();
        driver.findElement(By.xpath("//li[@id='menu-item-25810']//a[text()='Completed Projects']")).click();

        // 4. Extract Projects
        List<WebElement> projects = driver.findElements(By.xpath("//div[@id='module_properties']//a[@role='link']"));
        System.out.println("Total Projects: " + projects.size());

        for (int i = 0; i < Math.min(5, projects.size()); i++) {
            System.out.println("Project " + (i + 1) + ": " + projects.get(i).getText());
        }
    }

    @Test(priority = 2)
    public void extractAddressesToExcel() throws IOException, InterruptedException {
        // 6. Navigate to Contact Us via Hover
        WebElement more = driver.findElement(By.xpath("(//a[text()='More'])[1]"));
        Actions actions = new Actions(driver);
        actions.moveToElement(more).perform();
        Thread.sleep(3000);

        WebElement contact = driver.findElement(By.xpath("(//a[text()='More']/following::ul[@class='dropdown-menu']/li/a[text()='Contact Us'])[1]"));
        contact.click();

        // 7. Capture the list of addresses
        List<WebElement> lis = driver.findElements(By.xpath("//*[@id=\"main-wrap\"]/div/section[3]/div/div[2]/div/div[*]/div/p"));

        // --- EXCEL WRITING LOGIC ---
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("Contact Addresses");

            // Create Header Row
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("S.No");
            header.createCell(1).setCellValue("Address Details");

            // Loop through the List and write to rows
            int rowNum = 1;
            for (WebElement ij : lis) {
                String addressText = ij.getText();
                System.out.println("Writing to Excel: " + addressText);

                Row row = sheet.createRow(rowNum++);
                row.createCell(0).setCellValue(rowNum - 1);
                row.createCell(1).setCellValue(addressText);
            }

            sheet.autoSizeColumn(1);

            // Save the file
            try (FileOutputStream fileOut = new FileOutputStream("IshaHomes_Addresses.xlsx")) {
                workbook.write(fileOut);
            }
        }
        System.out.println("Excel file created successfully!");
    }

    @AfterClass
    public void tearDown() {
        // Close resources
        if (driver != null) {
            driver.quit();
        }
    }
}