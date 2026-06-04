package org.example;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.nodes.Element;
import org.jsoup.select.Elements;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

public class Main {
    public static void main(String[] args) {

        if (args.length < 1) {
            System.out.println("Eroare! Introduceți numele fisierului ca argument al metodei!");
            return;
        }

        String outputPath = args[0];
        System.out.println("Path-ul fișierului: " + outputPath);

        List<String> menuItems = fetchMenuItems();
        saveToExcel(menuItems, outputPath);
    }

    private static List<String> fetchMenuItems() {
        List<String> items = new ArrayList<>();

        try {
            Document doc = Jsoup.connect("https://ulbsibiu.ro/")
                    .userAgent("Chrome/5.0")
                    .timeout(10000)
                    .get();

            Elements menuLinks = doc.select("#primary-menu > li > a");

            for (Element link : menuLinks) {
                String text = link.text().trim();
                if (!text.isEmpty()) {
                    items.add(text);
                }
            }

        } catch (IOException e) {
            System.out.println("Eroare: " + e.getMessage());
        }

        return items;
    }

    private static void saveToExcel(List<String> items, String filePath) {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Meniu_ULBS");

        for (int i = 0; i < items.size(); i++) {
            Row row = sheet.createRow(i);
            row.createCell(0).setCellValue(items.get(i));
        }

        try (FileOutputStream file = new FileOutputStream(filePath)) {
            workbook.write(file);
            workbook.close();
            System.out.println("Fisierul este salvat în: " + filePath);
        } catch (IOException e) {
            System.out.println("Eroare la salvare: " + e.getMessage());
        }
    }
}