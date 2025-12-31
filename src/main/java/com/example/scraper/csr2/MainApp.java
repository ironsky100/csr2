package com.example.scraper.csr2;

import java.util.Map;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.jsoup.nodes.Document;
import org.jsoup.select.Elements;
import org.openqa.selenium.WebDriver;

import tradeupbit.utils.log.ULog;

public class MainApp {
	public static void main(String[] args) {
		ULog ulog = ULog.getInstance(true, true);
		ulog.log("Started");

		// 1. WebDriver 설정
		WebDriver driver = WebDriverSetup.initializeDriver();

		// 2. HTML 파일 로드 및 파싱
		driver.get("C:\\path\\to\\index.html");
		Document doc = HtmlParser.parseHtml(driver.getPageSource());
		driver.quit();

		// 3. 데이터 추출 및 매핑
		Elements gameStats = HtmlParser.extractGameStats(doc);
		Map<String, String> sheetMapping = SheetMapping.getMapping();

		// 4. Excel 생성 및 데이터 삽입
		Workbook workbook = ExcelHandler.createWorkbook();
		Sheet sheet = ExcelHandler.createSheet(workbook, "SHEET1");
		ExcelHandler.addDataToSheet(sheet, gameStats, sheetMapping);

		// 5. 파일 저장
		String filePath = "C:\\path\\to\\output.xlsx";
		ExcelHandler.saveWorkbook(workbook, filePath);

		ulog.log("Process completed successfully!");
		ulog.shutdown();
	}
}
