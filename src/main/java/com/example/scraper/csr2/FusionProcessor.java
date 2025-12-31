package com.example.scraper.csr2;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.Map;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import tradeupbit.utils.log.ClassDetector;
import tradeupbit.utils.log.ULog;
import tradeupbit.utils.time.TimeUtil;

public class FusionProcessor {
	public static ULog ulog;
	public static final String SHEET_OLD = "사용하지 않은 퓨전 부품";
	public static final String SHEET_NEW = "사용하지 않은 퓨전 부품_2";

	// 메인 처리 로직
	public static void processFusionData(ULog log, File excelFile) throws IOException {
		ulog = log;
		long startTime = System.currentTimeMillis();

		FileInputStream fis = new FileInputStream(excelFile);
		Workbook workbook = new XSSFWorkbook(fis);
		Sheet sheet = workbook.getSheet(SHEET_OLD);
		Sheet newSheet = workbook.createSheet(SHEET_NEW);
		workbook.setSheetOrder(SHEET_NEW, 0);

		// 퓨전 데이터 초기화
		Map<String, Map<String, Integer>> fusions = new HashMap<>();

		// 열 위치 파싱
		parseFusionColumns(sheet, fusions);

		// 퓨전 데이터 엑셀 시트에 작성
		writeFusionDataToSheet(newSheet, fusions);

		// 시트 포맷 적용
		formatSheet(newSheet);

		// 파일 저장
		FileOutputStream fos = new FileOutputStream(excelFile);
		workbook.write(fos);
		fos.close();
		workbook.close();

		long elapsedTime = System.currentTimeMillis() - startTime;
		ulog.log("%s elapsed(%s)", ClassDetector.getCurrentMethodName(), TimeUtil.secs2Time(elapsedTime / 1000.0));
	}

	// 엑셀 시트에서 열 위치 추출
	private static void parseFusionColumns(Sheet sheet, Map<String, Map<String, Integer>> fusions) {
		int cntPos = -1, carPos = -1, catPos = -1;
		for (Row row : sheet) {
			if (row.getRowNum() == 0) { // 첫 번째 행
				for (int col = 0; col < 3; col++) {
					String cellValue = row.getCell(col).getStringCellValue();
					if (cellValue.equals("소유한 부품 수"))
						cntPos = col;
					else if (cellValue.equals("제조사"))
						carPos = col;
					else if (cellValue.equals("퓨전 부품 유형과 희귀도"))
						catPos = col;
					else {
						ulog.err("fusions 컬럼(%s) 오류", cellValue);
					}
				}
			} else {
				int cnt = (int) row.getCell(cntPos).getNumericCellValue();
				String car = row.getCell(carPos).getStringCellValue();
				String cat = row.getCell(catPos).getStringCellValue();
				updateFusionData(fusions, car, cat, cnt);
			}
		}
	}

	// 퓨전 부품 데이터를 업데이트
	// @formatter:off
	private static void updateFusionData(Map<String, Map<String, Integer>> fusions, 
			String car, String category, int count) {
	// @formatter:on
		if (!fusions.containsKey(car)) {
			fusions.put(car, initializeFusionData()); // 수정: initializeFusionData가 Map<String, Integer> 반환
		}

		Map<String, Integer> carData = fusions.get(car);
		if (carData.containsKey(category)) {
			carData.put(category, count);
		} else {
			if (category.equals("NOTURBO01")) {
				ulog.trc("이상한 데이터 car(%s) category(%s) count(%d)", car, category, count);
				carData.put("TURBO01", count);
			} else {
				ulog.err("이상한 데이터 car(%s) category(%s) count(%d)", car, category, count);
			}
		}
	}

	private static Map<String, Integer> initializeFusionData() {
		Map<String, Integer> fusionData = new LinkedHashMap<>();
		// @formatter:off
		String[] categories = { "ENGINE01", "ENGINE02", "ENGINE03", 
				"TURBO01", "TURBO02", "TURBO03", 
				"INTAKE01", "INTAKE02", "INTAKE03", 
				"NITROUS01", "NITROUS02", "NITROUS03", 
				"BODY01", "BODY02", "BODY03", 
				"TYRES01", "TYRES02", "TYRES03",
				"TRANS01", "TRANS02", "TRANS03" };
		// @formatter:on
		for (String category : categories) {
			fusionData.put(category, 0);
		}
		return fusionData;
	}

	// 퓨전 데이터를 엑셀 시트에 작성
	private static void writeFusionDataToSheet(Sheet sheet, Map<String, Map<String, Integer>> fusions) {
		int rowIndex = 0;

		// 첫 번째 행: 헤더
		Row row = sheet.createRow(rowIndex++);
		// @formatter:off
		String[] headers = { "제조사", 
				"ENGINE", "", "", 
				"TURBO", "", "", 
				"INTAKE", "", "", 
				"NITROUS", "", "", 
				"BODY", "", "", 
				"TYRES", "", "", 
				"TRANSMISSION", "", "" };
		// @formatter:on
		for (int i = 0; i < headers.length; i++) {
			row.createCell(i).setCellValue(headers[i]);
		}

		// 두 번째 행: 부품 유형
		row = sheet.createRow(rowIndex++);
		// @formatter:off
		String[] categories = { "FUSIONS", 
				"01", "02", "03", 
				"01", "02", "03", 
				"01", "02", "03", 
				"01", "02", "03", 
				"01", "02", "03", 
				"01", "02", "03", 
				"01", "02", "03" };
		// @formatter:on
		for (int i = 0; i < categories.length; i++) {
			row.createCell(i).setCellValue(categories[i]);
		}

		// 퓨전 부품 데이터 작성
		for (Map.Entry<String, Map<String, Integer>> entry : fusions.entrySet()) {
			row = sheet.createRow(rowIndex++);
			Map<String, Integer> fusionData = entry.getValue();
			row.createCell(0).setCellValue(entry.getKey());

			int colIndex = 1;
			for (String category : fusionData.keySet()) {
				row.createCell(colIndex++).setCellValue(fusionData.get(category));
			}
		}
	}

	// 시트 포맷 조정
	private static void formatSheet(Sheet sheet) {
		// 시트 확대 비율을 90%로 설정
		sheet.setZoom(90);

		for (int i = 0; i < sheet.getRow(0).getPhysicalNumberOfCells(); i++) {
			sheet.autoSizeColumn(i);
		}

		// B부터 H까지 열 너비 설정 (2번째부터 8번째 열까지)
		for (int col = 1; col < 22; col++) { // B:V
			sheet.setColumnWidth(col, 256 * 6); // 너비 6에 해당하는 값 설정 (256은 기본 크기 단위)
		}

		// 병합할 범위를 설정하는 for 루프
		for (int i = 1; i <= 20; i += 3) { // i는 2에서 시작하여 3씩 증가
			// 1번째 행에서 i번째 열부터 i+2번째 열까지 병합
			sheet.addMergedRegion(new CellRangeAddress(0, 0, i, i + 2));
		}

//		sheet.addMergedRegion(new CellRangeAddress(0, 0, 1, 3)); // B1:D1 병합

		// 첫 번째 행과 첫 번째 열을 고정
		sheet.createFreezePane(1, 2);
	}

	public static void main(String[] args) {
		ulog = ULog.getInstance(true, true);
		try {
			File excelFile = new File("path_to_your_excel_file.xlsx");
			processFusionData(ulog, excelFile);
		} catch (IOException e) {
			e.printStackTrace();
		}
	}
}
