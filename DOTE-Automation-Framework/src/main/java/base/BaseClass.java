package base;

import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.annotations.Test;



public class BaseClass {
	public static WebDriver driver;
	public static WebDriverWait   wait; 
	@Test
	public void launchBrowser() {
		
		driver=new ChromeDriver();
		driver.manage().window().maximize();
		driver.get("https://urls.tnedu.in/");
		
	}
	  public void closeBrowser() 
	  {

	        if (driver != null) 
	        {
	            driver.quit();
	        }
	  }
}
