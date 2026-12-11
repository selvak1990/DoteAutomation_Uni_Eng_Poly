package pages;
import java.time.Duration;
import java.util.Set;

import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.FindBy;
import org.openqa.selenium.support.PageFactory;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import base.BaseClass;

public class LoginPage extends BaseClass {

    WebDriver driver;
    WebDriverWait wait;

    @FindBy(id = "username")
    WebElement username;

    @FindBy(id = "password")
    WebElement password;

    @FindBy(name = "login")
    WebElement loginBtn;

    public LoginPage(WebDriver driver) {

        this.driver = driver;

        PageFactory.initElements(driver, this);

        wait = new WebDriverWait(driver, Duration.ofSeconds(30));
    }

    public void login(String user, String pass) throws Exception {

        // Login to main application

        username.sendKeys(user);
        password.sendKeys(pass);
        loginBtn.click();

        // Wait for institution link

        WebElement cptElement = wait.until(
                ExpectedConditions.elementToBeClickable( By.xpath("//*[contains(text(), 'gptcooty.tnedu.in')]")));

        JavascriptExecutor js = (JavascriptExecutor) driver;

        js.executeScript(
                "arguments[0].scrollIntoView({block: 'center'});", cptElement);

        // Get Parent Window

        String originalWindow = driver.getWindowHandle();

        // Click institution link

        js.executeScript("arguments[0].click();", cptElement);

        // Wait for Child Window

        wait.until(d -> d.getWindowHandles().size() > 1);

        Set<String> allWindows = driver.getWindowHandles();

        // Switch to Child Window

        for (String windowHandle : allWindows) {

            if (!windowHandle.equals(originalWindow)) {

                driver.switchTo().window(windowHandle);

                break;
            }
        }

        // Login to SSO page

        WebElement usernameField = wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("username")));

        usernameField.clear();
        usernameField.sendKeys(user);

        WebElement passwordField = wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("password")));
        

        passwordField.clear();
        passwordField.sendKeys(pass);

        WebElement loginButton = wait.until(ExpectedConditions.elementToBeClickable(By.name("login")));
                 

        loginButton.click();
    }
}