package com.example.scraper.csr2;

import java.time.Duration;

import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.nodes.Element;
import org.jsoup.select.Elements;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.support.ui.WebDriverWait;

import io.github.bonigarcia.wdm.WebDriverManager;
import tradeupbit.utils.log.ClassDetector;
import tradeupbit.utils.log.ULog;

public class WebScraper {
	public static void main(String[] args) {
		ULog ulog = ULog.getInstance(true, true);

		// WebDriver 설정
//		System.setProperty("webdriver.chrome.driver", "path/to/chromedriver");
		ChromeOptions options = new ChromeOptions();
		WebDriverManager.chromedriver().setup();
		WebDriver driver = new ChromeDriver(options);

		JavascriptExecutor js = (JavascriptExecutor) driver;
		WebDriverWait wdWait = new WebDriverWait(driver, Duration.ofSeconds(60));

		String outPath = "C:/Users/irons/@UPMU/스크래핑/게임/CSR2/";
		driver.get("file:///" + outPath + "index_i/index 24-09-13.html");

		wdWait.until(d -> js.executeScript("return document.readyState").equals("complete"));

		// HTML 가져오기
		String html = driver.getPageSource();
		System.out.println("HTML 길이: " + html.length());
//		System.out.println(html.substring(0, Math.min(1000, html.length())));
		ulog.log(html);
		driver.quit();

		// 이후 HTML 파싱 로직을 jsoup으로 구현
		// ...
		parseHtml(ulog, html);
		ulog.shutdown();
	}

	public static void parseHtml(ULog log, String html) {
		ULog ulog = ULog.getOrCreate(log, ClassDetector.getCurrentMethodName());
		Document doc = Jsoup.parse(html);
		Elements list = doc.select("dl#gameStats > dd > ul > li > dl");

		for (Element data : list) {
			Elements dt = data.select("dt");
			Elements dd = data.select("dd");

			ulog.log("DT: " + dt.text());
			ulog.log("DD: " + dd.text());
		}
		ulog.shutdown();
	}
}
