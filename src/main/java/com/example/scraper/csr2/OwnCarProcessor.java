package com.example.scraper.csr2;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import tradeupbit.utils.log.ClassDetector;
import tradeupbit.utils.log.ULog;
import tradeupbit.utils.time.TimeUtil;

public class OwnCarProcessor {
	public static ULog ulog;
	public static final String SHEET_OLD = "소유한 차";
	public static final String SHEET_NEW = "소유한 차_2";

	public static void processOwnCar(ULog log, String fn) throws IOException {
		ulog = log;
		long startTime = System.currentTimeMillis();

		// 파일을 열기
		FileInputStream fis = new FileInputStream(new File(fn));
		XSSFWorkbook wb = new XSSFWorkbook(fis);

		// 원본 시트 가져오기
		Sheet ws = wb.getSheet(SHEET_OLD);

		// 시트 복사
		Sheet newWs = wb.createSheet(SHEET_NEW);
		wb.setSheetOrder(SHEET_NEW, 0);
		copySheet(ws, newWs, wb);

		// 시트 이름 출력
		ulog.log("sheet CNT(%d)", wb.getNumberOfSheets());

		// 두 번째 열에서 2칸 삽입
		newWs.shiftColumns(1, getMaxColumn(newWs) - 1, 2); // 열 개수를 getMaxColumn으로 정확히 계산

		// 최대 행과 열 값 구하기
		int rowMax = newWs.getPhysicalNumberOfRows();
		int colMax = getMaxColumn(newWs); // 열 개수를 정확히 계산
		ulog.log("MAX-ROW(%d) MAX-COL(%d)", rowMax, colMax);

		// 첫 번째 행을 Bold로 설정
		Row headerRow = newWs.getRow(0);
		Cell cell;
		for (int col = 0; col < colMax; col++) {
			cell = headerRow.getCell(col);
			if (cell == null) {
				cell = headerRow.createCell(col); // 셀이 없으면 새로 생성
			}
			cell.setCellStyle(getBoldStyle(wb));
		}

		// 2열과 3열에 값 설정
		headerRow.getCell(1).setCellValue("회사");
		headerRow.getCell(2).setCellValue("연식");

		// 값 업데이트
		for (int row = 1; row < rowMax; row++) {
			Row currentRow = newWs.getRow(row);
			String cellValue = currentRow.getCell(0).getStringCellValue();

			// 두 번째 열의 셀 값 설정
			Cell secondCell = currentRow.getCell(1);
			if (secondCell == null)
				secondCell = currentRow.createCell(1);
			secondCell.setCellValue(cellValue.substring(0, cellValue.indexOf('_')));

			// 세 번째 열의 셀 값 설정
			Cell thirdCell = currentRow.getCell(2);
			if (thirdCell == null)
				thirdCell = currentRow.createCell(2); // 셀이 없다면 새로 생성
			thirdCell.setCellValue(cellValue.substring(cellValue.lastIndexOf('_') + 1));

			// 세 번째 열 셀의 스타일 설정
			thirdCell.setCellStyle(getCenterAlignStyle(wb));
		}

		// 열 너비 설정
		newWs.setColumnWidth(0, 48 * 256);
		newWs.setColumnWidth(1, 14 * 256);
		newWs.setColumnWidth(2, 6 * 256);
		for (int col = 3; col < colMax; col++) {
			newWs.setColumnWidth(col, 12 * 256);
		}

		// 시트 확대 비율을 90%로 설정
		newWs.setZoom(90);

		// 첫 번째 행과 첫 번째 열을 고정
		newWs.createFreezePane(1, 1);

		// 파일 저장
		FileOutputStream fos = new FileOutputStream(new File(fn));
		wb.write(fos);

		// 리소스 정리
		fos.close();
		wb.close();
		fis.close();

		long elapsedTime = System.currentTimeMillis() - startTime;
		ulog.log("%s elapsed(%s)", ClassDetector.getCurrentMethodName(), TimeUtil.secs2Time(elapsedTime / 1000.0));
	}

	// 시트 복사 메서드
	private static void copySheet(Sheet sourceSheet, Sheet destinationSheet, XSSFWorkbook wb) {
		// 각 행을 복사
		for (int i = 0; i < sourceSheet.getPhysicalNumberOfRows(); i++) {
			Row sourceRow = sourceSheet.getRow(i);
			Row destinationRow = destinationSheet.createRow(i);

			if (sourceRow != null) {
				// 각 셀을 복사
				for (int j = 0; j < sourceRow.getPhysicalNumberOfCells(); j++) {
					Cell sourceCell = sourceRow.getCell(j);
					Cell destinationCell = destinationRow.createCell(j);
					copyCell(sourceCell, destinationCell, wb);
				}
			}
		}
	}

	// 셀 복사 메서드
	private static void copyCell(Cell sourceCell, Cell destinationCell, XSSFWorkbook wb) {
		if (sourceCell != null) {
			// 값 복사
			destinationCell.setCellValue(sourceCell.toString());

			// 스타일 복사
			destinationCell.setCellStyle(sourceCell.getCellStyle());
		}
	}

	// 열 개수 계산 메서드
	private static int getMaxColumn(Sheet sheet) {
		int maxColumns = 0;
		for (Row row : sheet) {
			int lastCellNum = row.getLastCellNum(); // 각 행의 마지막 셀 번호를 사용
			if (lastCellNum > maxColumns) {
				maxColumns = lastCellNum;
			}
		}
		return maxColumns;
	}

	private static CellStyle getBoldStyle(XSSFWorkbook wb) {
		CellStyle style = wb.createCellStyle();
		Font font = wb.createFont();
		font.setBold(true);
		style.setFont(font);
		return style;
	}

	private static CellStyle getCenterAlignStyle(XSSFWorkbook wb) {
		CellStyle style = wb.createCellStyle();
		style.setAlignment(HorizontalAlignment.CENTER);
		return style;
	}

	public static void main(String[] args) throws IOException {
		ulog = ULog.getInstance(true, true);
		String filename = "path/to/your/excel/file.xlsx";
		processOwnCar(ulog, filename);
	}
}
