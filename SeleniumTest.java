package com.test;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.List;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;

public class AmazonLaptopSearchAutomation {

    public static void main(String[] args) throws IOException {
        // Start WebDriver
        WebDriver driver = new ChromeDriver();
        driver.manage().window().maximize();
        driver.get("https://www.amazon.in");

        // Search for laptops
        WebElement searchBox = driver.findElement(By.id("twotabsearchtextbox"));
        searchBox.sendKeys("laptops");
        searchBox.submit();

        // Extract laptop details
        List<WebElement> laptopNames = driver.findElements(By.cssSelector("span.a-size-medium.a-color-base.a-text-normal"));
        List<WebElement> laptopPrices = driver.findElements(By.cssSelector("span.a-price-whole"));
        List<WebElement> laptopSpecs = driver.findElements(By.cssSelector("div.a-section.a-spacing-small.s-padding-left-small.s-padding-right-small"));

        // Create Excel Workbook
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Amazon Laptop Search 2025");

        // Create header row
        Row headerRow = sheet.createRow(0);
        headerRow.createCell(0).setCellValue("Model");
        headerRow.createCell(1).setCellValue("Price");
        headerRow.createCell(2).setCellValue("Specifications");

        // Write laptop data (limit to avoid Amazon blocks)
        int rowNum = 1;
        for (int i = 0; i < laptopNames.size() && i < laptopPrices.size() && i < laptopSpecs.size(); i++) {
            Row row = sheet.createRow(rowNum++);
            row.createCell(0).setCellValue(laptopNames.get(i).getText());
            row.createCell(1).setCellValue("₹" + laptopPrices.get(i).getText());
            row.createCell(2).setCellValue(laptopSpecs.get(i).getText());
        }

        // Auto-size columns
        for (int i = 0; i < 3; i++) {
            sheet.autoSizeColumn(i);
        }

        // Save Excel file
        FileOutputStream fileOut = new FileOutputStream("AmazonLaptopSearch2025.xlsx");
        workbook.write(fileOut);
        fileOut.close();
        workbook.close();

        System.out.println("✅ Laptop details exported to AmazonLaptopSearch2025.xlsx");

        // Close browser
        driver.quit();
    }
}
