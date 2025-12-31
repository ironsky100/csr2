package com.example.scraper.csr2;

import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;

public class WebDriverSetup {
	public static WebDriver initializeDriver() {
		System.setProperty("webdriver.chrome.driver", "path/to/chromedriver");
		ChromeOptions options = new ChromeOptions();
		return new ChromeDriver(options);
	}
}
