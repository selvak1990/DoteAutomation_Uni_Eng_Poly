package tests;
import java.time.Duration;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.annotations.Test;
import base.BaseClass;
import pages.LoginPage;

public class LoginTest extends BaseClass {

	WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(30));
	JavascriptExecutor js = (JavascriptExecutor) driver;

	@Test
	public void verifyLogin() throws Exception {

		LoginPage loginPage = new LoginPage(driver);

		loginPage.login("username", "password");

		System.out.println("Current URL: " + driver.getCurrentUrl());

		WebElement searchEngg = driver.findElement(By.xpath("//button[contains(text(),'University')]"));
		searchEngg.click();

		WebElement colleageSelct = driver.findElement(By.xpath("//span[contains(text(),'https://bu.tnedu.in/')]"));
		colleageSelct.click();

	}
}
