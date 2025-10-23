package GrafanaSingleCase;

import java.io.*;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.time.Duration;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.*;
import org.openqa.selenium.NoSuchElementException;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.support.ui.*;
import org.testng.ITestContext;
import org.testng.annotations.*;

public class Base {
    private WebDriver driver;
    private String baseDir = "/Users/604550803/Documents/Automation/JDK ARM file(for Apple silicon chip)/SingleGrafana/Data/";
    
    private String adRequestPath = baseDir + "ActualAdRequest.txt";
    private String adResponsePath = baseDir + "ActualAdResponse.txt";
    private boolean adRequestFetched = false;
    private boolean adResponseFetched = false;
    private Map<String, String> utilityData;

    @BeforeSuite
    public void setUp() throws IOException {
        File directory = new File(baseDir);
        if (!directory.exists()) {
            directory.mkdirs();
        }
        utilityData = readUtilityInput("./data/Input.xlsx");
    }

    @BeforeMethod
    public void setUpDriver() {
        ChromeOptions options = new ChromeOptions();
        options.addArguments("--allow-file-access-from-files");
        driver = new ChromeDriver(options);
        driver.manage().window().maximize();
    }

    @Test(dataProvider = "DropdownData", dataProviderClass = Excel.class)
    public void runGrafana(String envInput, String regionInput, String queryInput, String sessionInput, String fromDate, String toDate, String coppa, String accountType, String expectedAdRequest, String vam) throws IOException, InterruptedException {
        driver.get("https://d3q7rt0kr5fynf.cloudfront.net/ad-tools/mediatailor-logs-query-builder.html");

        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(30));
        JavascriptExecutor js = (JavascriptExecutor) driver;

        new Select(driver.findElement(By.id("envInput"))).selectByVisibleText(envInput);
        new Select(driver.findElement(By.id("regionInput"))).selectByVisibleText(regionInput);
        new Select(driver.findElement(By.id("queryInput"))).selectByVisibleText(queryInput);
        driver.findElement(By.id("sessionInput")).sendKeys(sessionInput);
        driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
        driver.findElement(By.id("button-mt")).click();

        Set<String> windowHandles = driver.getWindowHandles();
        List<String> allWindows = new ArrayList<>(windowHandles);
        driver.switchTo().window(allWindows.get(1));

        driver.findElement(By.xpath("//span[@class='css-1ueg5w']//span[1]")).click();
        WebElement fromDateInput = driver.findElement(By.xpath("//input[@aria-label='Time Range from field']"));
        fromDateInput.clear();
        fromDateInput.sendKeys(fromDate);

        WebElement toDateInput = driver.findElement(By.xpath("//input[@aria-label='Time Range to field']"));
        toDateInput.clear();
        toDateInput.sendKeys(toDate);

        Thread.sleep(1000);
        driver.findElement(By.xpath("//span[text()='Apply time range']")).click();

        wait.until(ExpectedConditions.visibilityOfAllElementsLocatedBy(By.xpath("//button[contains(@class, 'css-5se5b3')]")));

        int prevSize = 0;
        while (true) {
            List<WebElement> buttons = driver.findElements(By.xpath("//button[contains(@class, 'css-5se5b3')]"));
            if (buttons.size() == prevSize) break; // Exit loop if no new elements are found
            prevSize = buttons.size();
            js.executeScript("window.scrollBy(0, 1000);"); // Scroll more aggressively
            Thread.sleep(2000); // Allow time for elements to load
        }
        while (true) {
            try {
                WebElement loadMore = driver.findElement(By.xpath("//button[text()='Load More']"));
                if (loadMore.isDisplayed()) {
                    loadMore.click();
                    Thread.sleep(2000);
                } else {
                    break;
                }
            } catch (NoSuchElementException e) {
                break;
            }
        }
        List<WebElement> finalButtons = driver.findElements(By.xpath("//button[contains(@class, 'css-5se5b3')]"));
       // System.out.println("Total Ad Requests Found: " + finalButtons.size());

        for (WebElement button : finalButtons) {
            String text = button.getText().trim();
            if (!text.isEmpty()) {
                System.out.println("Extracted Button Text: " + text);
                if (queryInput.contains("⬅️ Raw Logs - FW Ad Responses")) {
                	 saveToFile(adResponsePath, text, true); 
                    adResponseFetched = true;
                } else {
                	saveToFile(adRequestPath, text, false);
                    adRequestFetched = true;
                }
            }
        }
    

        Thread.sleep(5000);
        //driver.quit();
    }

    private void saveToFile(String filePath, String content, boolean isAdResponse) {
        try (FileOutputStream fos = new FileOutputStream(filePath, isAdResponse ? false : true);
             OutputStreamWriter osw = new OutputStreamWriter(fos);
             BufferedWriter writer = new BufferedWriter(osw)) {

            // Extract only the first matching ad response
        	 String finalContent = isAdResponse ? extractRecentAdResponse(content) : content;

        	 if (!finalContent.isEmpty()) {
                 writer.write(finalContent);
                 writer.newLine();
                 System.out.println("Saved to file: " + filePath);
             } else {
                 System.out.println("No valid content found for: " + filePath);
             }

        } catch (IOException e) {
            e.printStackTrace();
        }
    }
    private String extractRecentAdResponse(String content) {
        // Define start and end markers
        String startMarker = "\"rawAdsResponse\":\"<vmap:";
        String endMarker = "</vmap:VMAP>\",\"rawAdsResponseIndex\":0}";

        // Find the first occurrence of the start marker
        int startIndex = content.indexOf(startMarker);
        if (startIndex == -1) {
            return ""; // Return empty if the start marker is not found
        }

        // Find the first occurrence of the end marker **after** the start marker
        int endIndex = content.indexOf(endMarker, startIndex);
        if (endIndex == -1) {
            return ""; // Return empty if the end marker is not found
        }

        // Extract and return the full response (including the end marker)
        return content.substring(startIndex, endIndex + endMarker.length());
    }

        

    @AfterClass
    public void openIndexHtmlOnce(ITestContext context) throws IOException, InterruptedException {
        if (adRequestFetched && adResponseFetched) {
            if (utilityData == null || utilityData.isEmpty()) {
                System.out.println("Utility data is not loaded.");
                return;
            }

            ChromeOptions options = new ChromeOptions();
            options.addArguments("--allow-file-access-from-files");
            WebDriver indexDriver = new ChromeDriver(options);
            indexDriver.manage().window().maximize();
            indexDriver.get("file:///Users/604550803/Documents/Automation/JDK ARM file(for Apple silicon chip)/AdresProj/index.html");

            WebDriverWait wait = new WebDriverWait(indexDriver, Duration.ofSeconds(10));

            try {
                Alert alert = wait.until(ExpectedConditions.alertIsPresent());
                alert.accept();
                System.out.println("Alert accepted.");
            } catch (TimeoutException e) {
                System.out.println("No alert present.");
            }

            String coppa = utilityData.get("COPPA");
            String account_type = utilityData.get("AccountType");
            String input1 = utilityData.get("Expected adrequest");
            String vamValue = utilityData.get("VAM");

            Select coppaDropdown = new Select(wait.until(ExpectedConditions.elementToBeClickable(By.id("coppa"))));
            coppaDropdown.selectByVisibleText(coppa);

            Select accountDropdown = new Select(indexDriver.findElement(By.id("account_type")));
            accountDropdown.selectByVisibleText(account_type);

            if (input1 != null && !input1.isEmpty()) {
                WebElement expectedAdRequestField = indexDriver.findElement(By.cssSelector("textarea#input1"));
                expectedAdRequestField.clear();
                expectedAdRequestField.sendKeys(input1);
            }

            insertLargeTextIntoTextarea(indexDriver, "input2", adRequestPath);
            insertLargeTextIntoTextarea(indexDriver, "input3", adResponsePath);

            WebElement vamTextArea = indexDriver.findElement(By.cssSelector("textarea#input4"));
            vamTextArea.sendKeys(vamValue);

            WebElement button = wait.until(ExpectedConditions.elementToBeClickable(By.xpath("//button[@class='submit-btn']")));
            button.click();
        }
    }

    private void insertLargeTextIntoTextarea(WebDriver indexDriver, String elementId, String filePath) throws IOException {
        String content = Files.readString(Paths.get(filePath));
        WebElement textArea = indexDriver.findElement(By.xpath("//textarea[@id='" + elementId + "']"));
        JavascriptExecutor js = (JavascriptExecutor) indexDriver;
        js.executeScript("arguments[0].value = arguments[1];", textArea, content);
    }

    public Map<String, String> readUtilityInput(String filePath) {
        Map<String, String> utilityData = new HashMap<>();
        File file = new File(filePath);
        if (!file.exists()) {
            System.out.println("Error: Excel file does not exist at " + file.getAbsolutePath());
            return utilityData;
        }

        try (FileInputStream fis = new FileInputStream(file);
             Workbook workbook = new XSSFWorkbook(fis)) {

            Sheet sheet = workbook.getSheetAt(0);
            Row row = sheet.getRow(1);

            utilityData.put("COPPA", row.getCell(6).getStringCellValue().trim());
            utilityData.put("AccountType", row.getCell(7).getStringCellValue().trim());
            utilityData.put("Expected adrequest", row.getCell(8).getStringCellValue().trim());
            utilityData.put("VAM", row.getCell(9).getStringCellValue().trim());

        } catch (Exception e) {
            e.printStackTrace();
        }
        return utilityData;
    }

    @AfterMethod
    public void tearDown() {
        if (driver != null) {
            //driver.quit();
        }
    }
}
