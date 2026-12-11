package university;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.Duration;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.LinkedBlockingQueue;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.PageLoadStrategy;
import org.openqa.selenium.TimeoutException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

public class UniversityPage {

    // ==========================================================
    // SETTINGS
    // ==========================================================
    private static final String PORTAL_URL   = "https://urls.tnedu.in/";
    private static final String DEFAULT_USER = "dotepdm";
    private static final String DEFAULT_PASS = "LMSERP@@Pmu";

    private static final boolean HEADLESS    = true; // false = show Chrome windows
    private static final int     THREADS     = 3;    // colleges processed at the same time (1 = one by one)
    private static final int     MAX_RETRIES = 2;    // extra attempts for a failed college

    // ADD YOUR COLLEGES HERE:  { "College Name", "college URL" }
    private static final String[][] COLLEGES = {
    		{"Mother Teresa Women's University","https://mtwu.tnedu.in/"},
    		{"Periyar University","https://puniv.tnedu.in/"},
    		{"Alagappa University","https://aluniv.tnedu.in/"},
    		{"Tamil Nadu Teachers Education University","https://tnteu.tnedu.in/"},
    		{"Bharathiar University","https://bu.tnedu.in/"},
    		{"Bharathidasan University","https://bdu.tnedu.in/"},
    		{"Tamil University","https://tamiluniversity.tnedu.in/"},
    		{"University of Madras","https://unom.tnedu.in/"},
    		{"Annamalai University","https://annamalaiuniversity.tnedu.in/"},
    		{"Madurai Kamaraj University","https://mkuniversity.tnedu.in/"},
    		{"Manonmaniam Sundaranar University","https://msuniv.tnedu.in/"}

    };

    // ==========================================================

    private static final Pattern PERCENT = Pattern.compile("(\\d+(?:\\.\\d+)?)");

    private static final String JS_READ_TABLE =
            "return Array.from(document.querySelectorAll('table tbody tr')).map(function(tr){"
          + "  return Array.from(tr.querySelectorAll('td')).map(function(td){"
          + "    return (td.innerText || '').trim();"
          + "  });"
          + "});";

    private static final String JS_TABLE_SIGNATURE =
            "var rows = document.querySelectorAll('table tbody tr');"
          + "if (rows.length === 0) return '';"
          + "return rows.length + '|' + rows[0].innerText + '|' + rows[rows.length-1].innerText;";

    /**
     * The pager is a row of BUTTONS:  «  ‹  1 2 3 4  ›  »
     * (div.standard-table-footer .btn-group, ng-click="fetchData(item)").
     * Find the active page number, click the button for page+1.
     * If that number is not visible in the bar, click the arrow right after
     * the last number (the "›" button).
     * Returns "CLICKED:<page>", "END" or "NO_PAGER".
     */
    private static final String JS_CLICK_NEXT =
            "var root = document.querySelector('.standard-table-footer') || document;"
          + "var btns = Array.from(root.querySelectorAll('button'));"
          + "function num(b){ var t=(b.textContent||'').trim(); return /^\\d+$/.test(t) ? parseInt(t,10) : null; }"
          + "var nums = btns.filter(function(b){ return num(b) !== null; });"
          + "if (nums.length === 0) return 'NO_PAGER';"
          + "var active = nums.find(function(b){ return b.classList.contains('active'); });"
          + "if (!active) return 'NO_PAGER';"
          + "var cur = num(active);"
          + "var target = nums.find(function(b){ return num(b) === cur + 1; });"
          + "if (!target) {"
          + "  var last = nums[nums.length-1];"
          + "  if (num(last) <= cur) {"
          + "    target = btns[btns.indexOf(last) + 1];"
          + "  }"
          + "}"
          + "if (!target || target.disabled || target.classList.contains('disabled')"
          + "    || (target.parentElement && target.parentElement.classList.contains('disabled'))) return 'END';"
          + "target.click(); return 'CLICKED:' + (cur + 1);";

    /** Reads "Total Records : 51" from the footer; -1 if not found. */
    private static final String JS_TOTAL_RECORDS =
            "var m = (document.body.innerText || '').match(/Total Records\\s*:\\s*(\\d+)/i);"
          + "return m ? parseInt(m[1], 10) : -1;";

    /** Number shown on the active page button; -1 if not found. */
    private static final String JS_ACTIVE_PAGE =
            "var root = document.querySelector('.standard-table-footer') || document;"
          + "var b = Array.from(root.querySelectorAll('button.active'))"
          + "  .find(function(x){ return /^\\d+$/.test((x.textContent||'').trim()); });"
          + "return b ? parseInt(b.textContent.trim(), 10) : -1;";

    /** One college to process, with its attempt count. */
    private static class Job {
        final String name;
        final String url;
        int attempt = 1;
        Job(String name, String url) { this.name = name; this.url = url; }
    }

    private static final LinkedBlockingQueue<Job> QUEUE = new LinkedBlockingQueue<>();
    private static final AtomicInteger REMAINING = new AtomicInteger();
    private static final Map<String, String> RESULTS = new ConcurrentHashMap<>();

    // ==========================================================
    // MAIN
    // ==========================================================

    public static void main(String[] args) throws Exception {

        String user = envOrDefault("LMS_USER", DEFAULT_USER);
        String pass = envOrDefault("LMS_PASS", DEFAULT_PASS);

        long startAll = System.currentTimeMillis();

        for (String[] c : COLLEGES) {
            QUEUE.add(new Job(c[0], c[1]));
        }
        REMAINING.set(COLLEGES.length);

        int threadCount = Math.max(1, Math.min(THREADS, COLLEGES.length));
        List<Thread> workers = new ArrayList<>();
        for (int i = 1; i <= threadCount; i++) {
            Thread t = new Thread(() -> runWorker(user, pass), "Worker-" + i);
            workers.add(t);
            t.start();
        }
        for (Thread t : workers) {
            t.join();
        }

        // Summary in the same order as the COLLEGES list
        System.out.println("\n================ SUMMARY ================");
        int ok = 0, failed = 0;
        for (String[] c : COLLEGES) {
            String r = RESULTS.getOrDefault(key(c[0], c[1]), "NOT RUN");
            if (r.startsWith("FAILED")) failed++; else ok++;
            System.out.println(c[0] + " (" + c[1] + "): " + r);
        }
        System.out.println("-----------------------------------------");
        System.out.println("Success: " + ok + "   Failed: " + failed);
        System.out.println("Total time: " + (System.currentTimeMillis() - startAll) / 1000 + "s");
        System.out.println("=========================================");

        openFolder(getDesktopPath());
    }

    // ==========================================================
    // WORKER: own browser, takes colleges from the queue,
    // re-queues a failed college until MAX_RETRIES is used up
    // ==========================================================

    private static void runWorker(String user, String pass) {
        WebDriver driver = null;
        String parentWindow = null;

        while (REMAINING.get() > 0) {
            Job job;
            try {
                job = QUEUE.poll(1, TimeUnit.SECONDS);
            } catch (InterruptedException e) {
                break;
            }
            if (job == null) continue; // another worker may still re-queue a failed job

            long start = System.currentTimeMillis();
            log(job, "Attempt " + job.attempt + " started");

            try {
                if (driver == null) {
                    driver = new ChromeDriver(buildOptions());
                    WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(30));
                    driver.get(PORTAL_URL);
                    login(wait, driver, user, pass);
                    parentWindow = driver.getWindowHandle();
                }

                List<String[]> data = scrapeCollege(driver, parentWindow, job, user, pass);

                String fileName = safeFileName(job.name + "_" + job.url) + ".xlsx";
                Path saved = exportToExcel(data, fileName);

                long secs = (System.currentTimeMillis() - start) / 1000;
                RESULTS.put(key(job.name, job.url), data.size() + " records in " + secs + "s"
                        + (job.attempt > 1 ? " (attempt " + job.attempt + ")" : "")
                        + " -> " + saved);
                log(job, "DONE: " + data.size() + " records in " + secs + "s");
                REMAINING.decrementAndGet();

                closeChildWindows(driver, parentWindow);

            } catch (Exception e) {
                String msg = firstLine(e.getMessage());
                log(job, "Attempt " + job.attempt + " FAILED: " + msg);

                // Throw away this browser; the next job/attempt starts with a fresh one
                quitQuietly(driver);
                driver = null;
                parentWindow = null;

                if (job.attempt <= MAX_RETRIES) {
                    job.attempt++;
                    log(job, "Re-queued for attempt " + job.attempt);
                    QUEUE.add(job);
                } else {
                    RESULTS.put(key(job.name, job.url),
                            "FAILED after " + job.attempt + " attempts - " + msg);
                    REMAINING.decrementAndGet();
                }
            }
        }

        quitQuietly(driver);
    }

    // ==========================================================
    // BROWSER SETUP
    // ==========================================================

    private static ChromeOptions buildOptions() {
        ChromeOptions options = new ChromeOptions();
        options.setPageLoadStrategy(PageLoadStrategy.EAGER);

        Map<String, Object> prefs = new HashMap<>();
        prefs.put("profile.managed_default_content_settings.images", 2);
        options.setExperimentalOption("prefs", prefs);

        options.addArguments("--disable-extensions", "--disable-notifications",
                "--disable-gpu", "--no-first-run");

        if (HEADLESS) {
            options.addArguments("--headless=new", "--window-size=1920,1080");
        } else {
            options.addArguments("--start-maximized");
        }
        return options;
    }

    // ==========================================================
    // SCRAPE ONE COLLEGE
    // ==========================================================

    @SuppressWarnings("unchecked")
    private static List<String[]> scrapeCollege(WebDriver driver, String parentWindow,
            Job job, String user, String pass) {

        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(30));
        JavascriptExecutor js = (JavascriptExecutor) driver;
        List<String[]> rowsOut = new ArrayList<>();

        driver.switchTo().window(parentWindow);
        openUniversityList(driver, wait);

        WebElement link = wait.until(ExpectedConditions.elementToBeClickable(
                By.xpath("//*[contains(text(), '" + job.url + "')]")));
        int windowsBefore = driver.getWindowHandles().size();
        js.executeScript("arguments[0].scrollIntoView({block: 'center'});", link);
        link.click();

        wait.until(ExpectedConditions.numberOfWindowsToBe(windowsBefore + 1));
        Set<String> allWindows = driver.getWindowHandles();
        for (String w : allWindows) {
            if (!w.equals(parentWindow)) {
                driver.switchTo().window(w);
                break;
            }
        }

        By facultyIconBy = By.xpath("(//div[@class='caption ng-binding'])[2]");

        wait.until(ExpectedConditions.or(
                ExpectedConditions.visibilityOfElementLocated(By.id("username")),
                ExpectedConditions.elementToBeClickable(facultyIconBy)));
        List<WebElement> loginBox = driver.findElements(By.id("username"));
        if (!loginBox.isEmpty() && loginBox.get(0).isDisplayed()) {
            login(wait, driver, user, pass);
        }

        wait.until(ExpectedConditions.elementToBeClickable(facultyIconBy)).click();

        wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("a[data-ui-sref='faculties']"))).click();

        wait.until(ExpectedConditions.elementToBeClickable(
                By.xpath("//button[@class='btn btn-primary btn-sm']"))).click();

        wait.until(ExpectedConditions.elementToBeClickable(
                By.xpath("//*[normalize-space()='List View']"))).click();

        wait.until(ExpectedConditions.visibilityOfElementLocated(By.cssSelector("table tbody tr")));
        selectLargestPageSize(driver, wait, js, job);

        int totalRecords = toInt(js.executeScript(JS_TOTAL_RECORDS));
        log(job, "Total Records on portal: " + (totalRecords < 0 ? "unknown" : totalRecords));

        // Faculty Id -> row; keeps order and drops duplicates if a page is read twice
        Map<String, String[]> byId = new LinkedHashMap<>();
        Set<String> seenRaw = new HashSet<>();   // every row seen, used to know when we're done

        int pageNumber = 1;
        int maxPages = 1000;                      // safety stop
        while (pageNumber <= maxPages) {
            wait.until(ExpectedConditions.visibilityOfElementLocated(By.cssSelector("table tbody tr")));

            List<List<String>> table = (List<List<String>>) js.executeScript(JS_READ_TABLE);

            int added = 0;
            for (List<String> cells : table) {
                if (cells.size() < 11) continue;
                String id = cells.get(1);
                seenRaw.add(id + "|" + cells.get(2));

                String completionText = cells.get(10);
                Double pct = parsePercent(completionText);
                if (pct != null && pct <= 100 && !byId.containsKey(id + "|" + cells.get(2))) {
                    byId.put(id + "|" + cells.get(2), new String[] {
                            id,             // Faculty Id
                            cells.get(2),   // Name
                            cells.get(5),   // Department
                            completionText, // Profile Completion %
                            cells.get(8),   // Status
                            cells.get(9)    // Status Type
                    });
                    added++;
                }
            }
            log(job, "Page " + pageNumber + " (portal page " + toInt(js.executeScript(JS_ACTIVE_PAGE))
                    + "): " + table.size() + " rows read, " + added + " new");

            if (totalRecords > 0 && seenRaw.size() >= totalRecords) break; // got everything

            String sig = tableSignature(js);
            Object res = js.executeScript(JS_CLICK_NEXT);
            String r = res == null ? "END" : res.toString();
            if (!r.startsWith("CLICKED")) {
                log(job, "Pager says: " + r);
                break;
            }
            if (!waitForTableChange(driver, js, sig)) {
                log(job, "Table did not change after clicking next page - stopping");
                break;
            }
            pageNumber++;
        }

        if (totalRecords > 0 && seenRaw.size() < totalRecords) {
            log(job, "WARNING: read " + seenRaw.size() + " of " + totalRecords + " records");
        }

        rowsOut.addAll(byId.values());
        return rowsOut;
    }

    // ==========================================================
    // HELPERS
    // ==========================================================

    /**
     * Picks the biggest number in the "per page" dropdown (15 / 25 / 50 / 100 ...)
     * instead of assuming "200" exists. Fewer pages = faster.
     */
    private static void selectLargestPageSize(WebDriver driver, WebDriverWait wait,
            JavascriptExecutor js, Job job) {
        try {
            WebElement dropdown = wait.until(ExpectedConditions.elementToBeClickable(
                    By.cssSelector("select[ng-model='paginationOptions.lengthPerPage']")));
            Select select = new Select(dropdown);

            WebElement best = null;
            int bestVal = -1;
            for (WebElement opt : select.getOptions()) {
                String t = opt.getText().trim();
                if (t.matches("\\d+") && Integer.parseInt(t) > bestVal) {
                    bestVal = Integer.parseInt(t);
                    best = opt;
                }
            }
            if (best == null || best.isSelected()) return;

            String sigBefore = tableSignature(js);
            select.selectByVisibleText(best.getText().trim());
            waitForTableChange(driver, js, sigBefore);
            log(job, "Page size set to " + bestVal);
        } catch (Exception e) {
            log(job, "Could not change page size, keeping default: " + firstLine(e.getMessage()));
        }
    }

    private static int toInt(Object o) {
        if (o instanceof Number) return ((Number) o).intValue();
        try { return Integer.parseInt(String.valueOf(o)); } catch (Exception e) { return -1; }
    }

    private static String tableSignature(JavascriptExecutor js) {
        Object o = js.executeScript(JS_TABLE_SIGNATURE);
        return o == null ? "" : o.toString();
    }

    private static boolean waitForTableChange(WebDriver driver, JavascriptExecutor js, String oldSig) {
        WebDriverWait w = new WebDriverWait(driver, Duration.ofSeconds(15), Duration.ofMillis(200));
        try {
            w.until(d -> {
                String now = tableSignature(js);
                return !now.isEmpty() && !now.equals(oldSig);
            });
            return true;
        } catch (TimeoutException e) {
            return false;
        }
    }

    private static void login(WebDriverWait wait, WebDriver driver, String user, String pass) {
        WebElement usr = wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("username")));
        usr.clear();
        usr.sendKeys(user);
        WebElement pwd = driver.findElement(By.id("password"));
        pwd.clear();
        pwd.sendKeys(pass);
        driver.findElement(By.name("login")).click();
    }

    private static void openUniversityList(WebDriver driver, WebDriverWait wait) {
        List<WebElement> btn = driver.findElements(By.xpath("//button[contains(text(),'University')]"));
        if (!btn.isEmpty() && btn.get(0).isDisplayed()) {
            wait.until(ExpectedConditions.elementToBeClickable(btn.get(0))).click();
        }
    }

    private static void closeChildWindows(WebDriver driver, String parentWindow) {
        for (String w : driver.getWindowHandles()) {
            if (!w.equals(parentWindow)) {
                driver.switchTo().window(w);
                driver.close();
            }
        }
        driver.switchTo().window(parentWindow);
    }

    private static void quitQuietly(WebDriver driver) {
        if (driver == null) return;
        try {
            driver.quit();
        } catch (Exception ignored) {
        }
    }

    private static String envOrDefault(String key, String fallback) {
        String v = System.getenv(key);
        return (v == null || v.trim().isEmpty()) ? fallback : v;
    }

    private static Double parsePercent(String text) {
        Matcher m = PERCENT.matcher(text);
        return m.find() ? Double.valueOf(m.group(1)) : null;
    }

    private static String safeFileName(String s) {
        return s.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
    }

    private static String key(String name, String url) {
        return name + "|" + url;
    }

    private static String firstLine(String s) {
        if (s == null) return "unknown error";
        int i = s.indexOf('\n');
        return i > 0 ? s.substring(0, i) : s;
    }

    private static void log(Job job, String msg) {
        System.out.println("[" + Thread.currentThread().getName() + "] [" + job.name + "] " + msg);
    }

    // ==========================================================
    // EXCEL EXPORT
    // ==========================================================

    private static Path exportToExcel(List<String[]> data, String fileName) throws IOException {

        Path fullPath = getDesktopPath().resolve(fileName);

        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("Faculty Report");

            String[] headers = {
                    "Faculty Id", "Name", "Department",
                    "Profile Completion %", "Status", "Status Type"
            };

            CellStyle headerStyle = workbook.createCellStyle();
            Font font = workbook.createFont();
            font.setBold(true);
            headerStyle.setFont(font);

            Row headerRow = sheet.createRow(0);
            for (int i = 0; i < headers.length; i++) {
                Cell cell = headerRow.createCell(i);
                cell.setCellValue(headers[i]);
                cell.setCellStyle(headerStyle);
            }

            int rowIdx = 1;
            for (String[] record : data) {
                Row row = sheet.createRow(rowIdx++);
                for (int i = 0; i < record.length; i++) {
                    row.createCell(i).setCellValue(record[i]);
                }
            }

            int[] columnWidths = { 4500, 8000, 8000, 5500, 4000, 5000 };
            for (int i = 0; i < headers.length; i++) {
                sheet.setColumnWidth(i, columnWidths[i]);
            }
            sheet.createFreezePane(0, 1);

            try (FileOutputStream fos = new FileOutputStream(fullPath.toFile())) {
                workbook.write(fos);
            }
        }

        return fullPath.toAbsolutePath();
    }

    private static Path getDesktopPath() {
        String home = System.getProperty("user.home");
        String[] candidates = {
                System.getenv("OneDrive") == null ? null : System.getenv("OneDrive") + "\\Desktop\\FacultyReports", home + "\\OneDrive\\Desktop", home + "\\Desktop\\FacultyReports"
        };
        for (String c : candidates) {
            if (c != null && Files.isDirectory(Paths.get(c))) {
                return Paths.get(c);
            }
        }
        return Paths.get(home);
    }

    private static void openFolder(Path folder) {
        try {
            new ProcessBuilder("explorer.exe", folder.toAbsolutePath().toString()).start();
        } catch (Exception ignored) {
        }
    }
}