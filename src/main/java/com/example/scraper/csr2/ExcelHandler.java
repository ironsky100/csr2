package com.example.scraper.csr2;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Map;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jsoup.select.Elements;

public class ExcelHandler {
	public static Workbook createWorkbook() {
		return new XSSFWorkbook();
	}

	public static Sheet createSheet(Workbook workbook, String sheetName) {
		return workbook.createSheet(sheetName);
	}

	public static void addDataToSheet(Sheet sheet, Elements data, Map<String, String> sheetMapping) {
		// 헤더 추가
		Row header = sheet.createRow(0);
		header.createCell(0).setCellValue("Header1");
		header.createCell(1).setCellValue("Header2");

		// 데이터 추가
		int rowIndex = 1; // 데이터가 들어갈 첫 번째 행

		for (org.jsoup.nodes.Element element : data) {
			Row row = sheet.createRow(rowIndex++); // 행 추가
			row.createCell(0).setCellValue(element.text()); // 첫 번째 열에 text 값 추가

			// sheetMapping을 활용하여 두 번째 셀에 추가할 값 찾기
			String mappedValue = sheetMapping.getOrDefault(element.tagName(), "Default Value");
			row.createCell(1).setCellValue(mappedValue); // 두 번째 열에 sheetMapping에서 찾아서 값 추가
		}
	}

	public static void saveWorkbook(Workbook workbook, String filePath) {
		try (FileOutputStream out = new FileOutputStream(filePath)) {
			workbook.write(out);
		} catch (IOException e) {
			e.printStackTrace();
		}
	}

	public static void adjustColumns(Sheet sheet) {
		// 열 크기 조정 로직
	}
}
