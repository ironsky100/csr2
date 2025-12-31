package com.example.scraper.csr2;

import java.util.HashMap;
import java.util.Map;

public class SheetMapping {
	public static Map<String, String> getMapping() {
		Map<String, String> sheetMapping = new HashMap<>();
		sheetMapping.put("주행거리", "소유한 차");
		sheetMapping.put("업그레이드 카테고리", "사용하지 않은 에비 업그레이드");
		// 추가 항목
		return sheetMapping;
	}
}
