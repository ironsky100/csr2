package com.example.scraper.csr2;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.HashMap;
import java.util.Map;

import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import tradeupbit.utils.log.ClassDetector;
import tradeupbit.utils.log.ULog;
import tradeupbit.utils.time.TimeUtil;

public class CarUpgradeProcessor {
	public static ULog ulog;
	public static final String SHEET_OLD = "사용하지 않은 에비 업그레이드";
	public static final String SHEET_NEW = "사용하지 않은 에비 업그레이드_2";

	public static void processCarUpgrades(ULog log, String filePath) throws IOException {
		ulog = log;
		long startTime = System.currentTimeMillis();
		// 엑셀 파일 로드
		FileInputStream fileInputStream = new FileInputStream(new File(filePath));
		Workbook workbook = new XSSFWorkbook(fileInputStream);
		Sheet sheet = workbook.getSheet(SHEET_OLD);

		int carPos = -1, catPos = -1, cntPos = -1;

		Map<String, Map<String, Integer>> upgrades = new HashMap<>();

		// 첫 번째 행을 확인하여 열 위치 파악
		for (Row row : sheet) {
			if (row.getRowNum() == 0) { // 첫 번째 행
				for (int col = 0; col < 3; col++) {
					if (row.getCell(col).getStringCellValue().equals("차량 업그레이드")) {
						carPos = col;
					} else if (row.getCell(col).getStringCellValue().equals("업그레이드 카테고리")) {
						catPos = col;
					} else if (row.getCell(col).getStringCellValue().equals("인벤토리 갯수")) {
						cntPos = col;
					}
				}
				System.out.println("carPos: " + carPos + ", catPos: " + catPos + ", cntPos: " + cntPos);
			} else {
				String car = row.getCell(carPos).getStringCellValue();
				String cat = row.getCell(catPos).getStringCellValue();
				int cnt = (int) row.getCell(cntPos).getNumericCellValue();

				// 업그레이드 데이터 초기화
				upgrades.putIfAbsent(car, new HashMap<>());
				Map<String, Integer> carUpgrades = upgrades.get(car);

				// 업그레이드 카테고리 설정
				carUpgrades.putIfAbsent("ENGINE", 0);
				carUpgrades.putIfAbsent("TURBO", 0);
				carUpgrades.putIfAbsent("INTAKE", 0);
				carUpgrades.putIfAbsent("NITROUS", 0);
				carUpgrades.putIfAbsent("BODY", 0);
				carUpgrades.putIfAbsent("TYRES", 0);
				carUpgrades.putIfAbsent("TRANSMISSION", 0);

				// 해당 카테고리의 인벤토리 갯수 업데이트
				carUpgrades.put(cat, cnt);
			}
		}

		// 새 시트 생성
		Sheet newSheet = workbook.createSheet(SHEET_NEW);
		// 예를 들어, "Sheet2"를 맨 앞에 배치하려면:
		workbook.setSheetOrder(SHEET_NEW, 0);

		// 첫 번째 행 추가
		Row headerRow = newSheet.createRow(0);
		headerRow.createCell(0).setCellValue("차량 업그레이드");
		headerRow.createCell(1).setCellValue("ENGINE");
		headerRow.createCell(2).setCellValue("TURBO");
		headerRow.createCell(3).setCellValue("INTAKE");
		headerRow.createCell(4).setCellValue("NITROUS");
		headerRow.createCell(5).setCellValue("BODY");
		headerRow.createCell(6).setCellValue("TYRES");
		headerRow.createCell(7).setCellValue("TRANSMISSION");

		// 차량 업그레이드 정보 추가
		int rowIndex = 1;
		for (Map.Entry<String, Map<String, Integer>> entry : upgrades.entrySet()) {
			Row row = newSheet.createRow(rowIndex++);
			row.createCell(0).setCellValue(entry.getKey());
			Map<String, Integer> carUpgrades = entry.getValue();
			row.createCell(1).setCellValue(carUpgrades.get("ENGINE"));
			row.createCell(2).setCellValue(carUpgrades.get("TURBO"));
			row.createCell(3).setCellValue(carUpgrades.get("INTAKE"));
			row.createCell(4).setCellValue(carUpgrades.get("NITROUS"));
			row.createCell(5).setCellValue(carUpgrades.get("BODY"));
			row.createCell(6).setCellValue(carUpgrades.get("TYRES"));
			row.createCell(7).setCellValue(carUpgrades.get("TRANSMISSION"));
		}

		// 시트 확대 비율을 90%로 설정
		newSheet.setZoom(90);

		// 자동 열 크기 조정
		for (int i = 0; i < 1; i++) {
			newSheet.autoSizeColumn(i);
		}

		// B부터 H까지 열 너비 설정 (2번째부터 8번째 열까지)
		for (int col = 1; col < 8; col++) { // B:H (col=1부터 col=7까지)
			newSheet.setColumnWidth(col, 256 * 7); // 너비 7에 해당하는 값 설정 (256은 기본 크기 단위)
		}

		// 첫 번째 행과 첫 번째 열을 고정
		newSheet.createFreezePane(1, 1);

		XSSFCellStyle style = (XSSFCellStyle) workbook.createCellStyle();
//		XSSFColor color_title2 = new XSSFColor(new Color(191, 191, 191)); // 빨간색
		XSSFColor color_title1 = new XSSFColor(new byte[] { (byte) 191, (byte) 191, (byte) 191 }); // RGB 색상 배열로 전달
		style.setFillForegroundColor(color_title1);
		style.setFillPattern(FillPatternType.SOLID_FOREGROUND); // 단색으로 채우기

		// 엑셀 파일 저장
		FileOutputStream fileOut = new FileOutputStream(new File(filePath));
		workbook.write(fileOut);
		fileOut.close();
		workbook.close();

		long elapsedTime = System.currentTimeMillis() - startTime;
		ulog.log("%s elapsed(%s)", ClassDetector.getCurrentMethodName(), TimeUtil.secs2Time(elapsedTime / 1000.0));
	}

	public static void main(String[] args) throws IOException {
		ulog = ULog.getInstance(true, true);
		String filePath = "path_to_your_excel_file.xlsx"; // 파일 경로를 여기에 입력
		processCarUpgrades(ulog, filePath);
	}
}
