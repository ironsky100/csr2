package com.example.scraper.csr2;

import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.select.Elements;

public class HtmlParser {
	public static Document parseHtml(String html) {
		return Jsoup.parse(html);
	}

	public static Elements extractGameStats(Document doc) {
		return doc.select("dl#gameStats > dd > ul > li > dl");
	}

	public static String extractDate(Document doc) {
		return doc.select("div.details > div.date").text();
	}
}
