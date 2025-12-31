package com.example.scraper.csr2;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.util.Date;
import java.util.Locale;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.nodes.Element;
import org.jsoup.select.Elements;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;

import io.github.bonigarcia.wdm.WebDriverManager;
import tradeupbit.utils.log.ClassDetector;
import tradeupbit.utils.log.ULog;
import tradeupbit.utils.time.TimeUtil;

public class ScraperCsr2 {
	private static ULog ulog = ULog.getInstance(true, true);
	private static final String OUT_PATH = "C:/Users/irons/@UPMU/스크래핑/게임/CSR2/";
//	private static final String WORK_YMD = "24-11-25";
//	private static final String WORK_YMD = "25-01-09";
//	private static final String WORK_YMD = "25-01-21";
//	private static final String WORK_YMD = "25-04-08";
	private static final String WORK_YMD = "25-06-03";

	private static WebDriver setUpWebDriver() {
		ChromeOptions options = new ChromeOptions();
		WebDriverManager.chromedriver().setup();
		return new ChromeDriver(options);
	}

	public static void main(String[] args) {
		long startTime = System.currentTimeMillis();
		ulog.log("Started");

		// Set up WebDriver
		WebDriver driver = setUpWebDriver();

		// Open target HTML file
		driver.get(OUT_PATH + "index_i/index " + WORK_YMD + ".html");
		ulog.log("Loaded Web Page");

		// Parse HTML content
		String html = driver.getPageSource();
		driver.quit();

		Document doc = Jsoup.parse(html);

		// Process data into Excel and save it
		String excelFilePath = processExcel(doc);
		// Process data into Excel

		// Adjust columns (Excel automation with Apache POI)
		adjustExcelColumns(excelFilePath);
//		adjustExcelColumns("c:/Users/irons/@UPMU/스크래핑/게임/CSR2/index_o/index 게임 상태 24-11-25.xlsx");

		// 사용하지 않은 에비 업그레이드
		try {
			CarUpgradeProcessor.processCarUpgrades(ulog, excelFilePath);
		} catch (IOException e) {
			// TODO Auto-generated catch block
			e.printStackTrace();
		}

		// 사용하지 않은 퓨전 부품
		File excelFile = new File(excelFilePath);
		try {
			FusionProcessor.processFusionData(ulog, excelFile);
		} catch (IOException e) {
			// TODO Auto-generated catch block
			e.printStackTrace();
		}

		try {
			OwnCarProcessor.processOwnCar(ulog, excelFilePath);
		} catch (IOException e) {
			// TODO Auto-generated catch block
			e.printStackTrace();
		}

		long elapsedTime = System.currentTimeMillis() - startTime;
		ulog.log("%s elapsed(%s)", ClassDetector.getCurrentMethodName(), TimeUtil.secs2Time(elapsedTime / 1000.0));
		ulog.shutdown();
	}

	// Method to handle workbook creation, data insertion, and saving
	private static String processExcel(Document doc) {
		long startTime = System.currentTimeMillis();
		String excelFilePath = "";

		try (Workbook workbook = new XSSFWorkbook()) {
			// Process data into Excel
			makeExcelSheets(doc, workbook);

			// Save workbook to file
			excelFilePath = saveWorkbook(workbook, doc);
		} catch (IOException e) {
			e.printStackTrace();
		}

		long elapsedTime = System.currentTimeMillis() - startTime;
		ulog.log("%s elapsed(%s)", ClassDetector.getCurrentMethodName(), TimeUtil.secs2Time(elapsedTime / 1000.0));
		return excelFilePath;
	}

	private static void makeExcelSheets(Document doc, Workbook workbook) {
		Sheet sheetCur = null;
		String currentDtText = "";

		// 웹페이지에서 dt와 dd를 추출하고 처리
		Elements elements = doc.select("dl#gameStats > dt, dl#gameStats > dd");
		boolean swTitle = false;
		int row = 0;
		int col = 0;

		for (Element data : elements) {
			if (data.tagName().equals("dt")) { // dt인 경우
				currentDtText = data.text();
				swTitle = false;
			} else if (data.tagName().equals("dd") && hasUl(data)) { // dd이고 ul이 있는 경우
				if (!swTitle) {
					sheetCur = workbook.createSheet(currentDtText);
//					System.out.println("시트명:" + currentDtText);
				}

				// ul > li > dl 내부의 dt, dd 추출
				Elements nestedDls = data.select("ul > li > dl");
				for (Element nestedDl : nestedDls) {
					if (!swTitle) {
						row = 0; // 새 시트에서 행 초기화
						col = 0;
						Row sheetRow = sheetCur.createRow(row);
						for (Element nestedDt : nestedDl.select("dt")) {
							sheetRow.createCell(col++).setCellValue(nestedDt.text());
						}
						swTitle = true;
					}
					row++;
					col = 0;
					Row sheetRow = sheetCur.createRow(row);
					for (Element nestedDd : nestedDl.select("dd")) {
						if (isNumeric(nestedDd.text())) {
							sheetRow.createCell(col++).setCellValue(Double.parseDouble(nestedDd.text()));
						} else {
							sheetRow.createCell(col++).setCellValue(nestedDd.text());
						}
					}
				}
			}
		}
	}

	// dd에 ul이 있는지 확인하는 함수
	static boolean hasUl(Element dd) {
		return dd.select("ul").size() > 0;
	}

	// 숫자인지 확인하는 메서드
	private static boolean isNumeric(String str) {
		try {
			Double.parseDouble(str);
			return true;
		} catch (NumberFormatException e) {
			return false;
		}
	}

	private static String saveWorkbook(Workbook workbook, Document doc) {
		String dateString = extractDateString(doc);
		String filePath = OUT_PATH + "index_o/index 게임 상태 " + dateString + ".xlsx";

		try (FileOutputStream outputStream = new FileOutputStream(filePath)) {
			workbook.write(outputStream);
			ulog.log("Workbook(%s) saved", filePath);
		} catch (IOException e) {
			e.printStackTrace();
		}

		return filePath;
	}

	private static String extractDateString(Document doc) {
		Elements dateElements = doc.select("div.details > div.date");
		String rawDate = dateElements.get(0).text(); // HTML에서 추출한 원본 문자열

		// "날짜 : 2024. 11. 25." 형식에서 날짜 부분만 추출
		String cleanedDate = rawDate.replace("날짜 :", "").trim(); // "2024. 11. 25."

		// 입력 및 출력 포맷 정의
		SimpleDateFormat inputFormat = new SimpleDateFormat("yyyy. MM. dd.", Locale.KOREAN);
		SimpleDateFormat outputFormat = new SimpleDateFormat("yy-MM-dd");

		try {
			Date parsedDate = inputFormat.parse(cleanedDate); // 파싱
			return outputFormat.format(parsedDate); // 원하는 형식으로 변환 후 반환
		} catch (ParseException e) {
			e.printStackTrace();
			return null; // 에러 시 null 반환
		}
	}

	private static void adjustExcelColumns(String filePath) {
		long startTime = System.currentTimeMillis();

//		try (Workbook workbook = new XSSFWorkbook(new File(filePath))) { <-- 오류
		try (Workbook workbook = new XSSFWorkbook(new FileInputStream(filePath))) {
			for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
				Sheet sheet = workbook.getSheetAt(i);

				// 첫 번째 행에 대해서만 굵은 글꼴 스타일 적용
				Row firstRow = sheet.getRow(0);
//				System.out.printf("%s - ", sheet.getSheetName());
				if (firstRow != null) {
					for (int j = 0; j < firstRow.getPhysicalNumberOfCells(); j++) {
						Cell cell = firstRow.getCell(j);
						CellStyle style = workbook.createCellStyle();
						Font font = workbook.createFont();
						font.setBold(true); // 굵은 글꼴 설정
						style.setFont(font);
						cell.setCellStyle(style);
//						System.out.printf("%s, ", cell.toString());
					}
//					System.out.printf("%n");
				}

				// 시트 확대 비율을 90%로 설정
				sheet.setZoom(90);

				// Auto-size all columns
				for (int k = 0; k < sheet.getRow(0).getLastCellNum(); k++) {
					sheet.autoSizeColumn(k);
				}
			}

			try (FileOutputStream outputStream = new FileOutputStream(filePath)) {
				workbook.write(outputStream);
				outputStream.flush(); // 스트림을 완전히 비워서 저장 완료
				ulog.log("Columns adjusted and Workbook(%s) saved", filePath);
			} catch (IOException e) {
				System.out.println("Error writing to file: " + e.toString());
				ulog.err("IOException err(%s)", e.toString());
//				e.printStackTrace();
			}
		} catch (Exception e) { // 다른 예외 처리
			ulog.err("Unexpected Exception err(%s)", e.toString());
			System.err.println("Unexpected Error: " + e.toString());
			e.printStackTrace();
		}

		long elapsedTime = System.currentTimeMillis() - startTime;
		ulog.log("%s elapsed(%s)", ClassDetector.getCurrentMethodName(), TimeUtil.secs2Time(elapsedTime / 1000.0));
	}
}
