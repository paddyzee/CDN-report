package com;

import com.microsoft.playwright.*;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.awt.Desktop;
import java.io.FileOutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;

public class cdn {

    public static void main(String[] args) {

        String website = "https://zicaindia.com";
        String cdnDomain = "cdn.zeelearn.com";

        List<String[]> rows = new ArrayList<>();

        int cdn = 0, noncdn = 0, working = 0, broken = 0;

        try (Playwright playwright = Playwright.create()) {

            Browser browser = playwright.chromium().launch(
                    new BrowserType.LaunchOptions().setHeadless(true)
            );

            Page page = browser.newPage();

            page.navigate(website);
            page.waitForLoadState();

            // Screenshot
            page.screenshot(new Page.ScreenshotOptions()
                    .setPath(Paths.get("homepage.png"))
                    .setFullPage(true));

            // Get images
            @SuppressWarnings("unchecked")
            List<String> images = (List<String>) page.evaluate(
                    "() => Array.from(document.images).map(img => img.src)"
            );

            for (String url : images) {

                String cdnStatus = "NON-CDN";
                String status = "BROKEN";
                int code = 0;

                try {
                    URL obj = new URL(url);
                    String domain = obj.getHost();

                    if (domain.equals(cdnDomain)) {
                        cdn++;
                        cdnStatus = "CDN";
                    } else {
                        noncdn++;
                    }

                    HttpURLConnection conn = (HttpURLConnection) obj.openConnection();
                    conn.setRequestMethod("HEAD");
                    conn.setConnectTimeout(5000);
                    conn.setReadTimeout(5000);

                    code = conn.getResponseCode();

                    if (code >= 200 && code < 400) {
                        status = "WORKING";
                        working++;
                    } else {
                        broken++;
                    }

                } catch (Exception e) {
                    broken++;
                }

                rows.add(new String[]{url, String.valueOf(code), cdnStatus, status});
            }

            browser.close();
        }

        // ================= EXCEL =================
        try (Workbook wb = new XSSFWorkbook()) {

            Sheet sheet = wb.createSheet("Report");

            int r = 0;

            Row h = sheet.createRow(r++);
            h.createCell(0).setCellValue("URL");
            h.createCell(1).setCellValue("Status Code");
            h.createCell(2).setCellValue("CDN");
            h.createCell(3).setCellValue("Status");

            for (String[] row : rows) {
                Row rr = sheet.createRow(r++);
                rr.createCell(0).setCellValue(row[0]);
                rr.createCell(1).setCellValue(row[1]);
                rr.createCell(2).setCellValue(row[2]);
                rr.createCell(3).setCellValue(row[3]);
            }

            FileOutputStream out = new FileOutputStream("report.xlsx");
            wb.write(out);
            out.close();

        } catch (Exception e) {
            e.printStackTrace();
        }

        // ================= HTML DASHBOARD =================

        StringBuilder tableRows = new StringBuilder();

        for (String[] row : rows) {

            tableRows.append("<tr>")
                    .append("<td><img src='").append(row[0])
                    .append("' width='60' height='40' style='object-fit:cover;border:1px solid #ccc'/></td>")

                    .append("<td><a href='").append(row[0])
                    .append("' target='_blank'>Open</a></td>")

                    .append("<td>").append(row[1]).append("</td>")
                    .append("<td>").append(row[2]).append("</td>")
                    .append("<td>").append(row[3]).append("</td>")
                    .append("</tr>");
        }

        String html =
                "<html><head><title>CDN Test  Report - zicaindia.com</title>" +
                        "<style>" +
                        "body{font-family:Arial;background:#f4f6f9;margin:20px}" +
                        ".card{display:inline-block;background:#fff;padding:15px;margin:10px;border-radius:8px;box-shadow:0 2px 6px rgba(0,0,0,0.1)}" +
                        "button{margin:5px;padding:8px 12px;cursor:pointer}" +
                        "table{border-collapse:collapse;width:100%;background:#fff}" +
                        "th,td{border:1px solid #ddd;padding:8px;font-size:13px;text-align:center}" +
                        "th{background:#333;color:#fff}" +
                        "</style>" +

                        "<script>" +
                        "function filterRows(type){" +
                        "let rows=document.querySelectorAll('tbody tr');" +
                        "rows.forEach(r=>{" +
                        "let t=r.innerText.toLowerCase();" +
                        "if(type==='all') r.style.display='';" +
                        "else if(type==='cdn') r.style.display=t.includes('cdn')?'':'none';" +
                        "else if(type==='noncdn') r.style.display=t.includes('non-cdn')?'':'none';" +
                        "else if(type==='working') r.style.display=t.includes('working')?'':'none';" +
                        "else if(type==='broken') r.style.display=t.includes('broken')?'':'none';" +
                        "});}" +
                        "</script></head><body>" +

                        "<h1>📊 CDN Test  Report - zicaindia.com </h1>" +

                        "<div class='card'>Total<br><b>" + rows.size() + "</b></div>" +
                        "<div class='card'>CDN<br><b>" + cdn + "</b></div>" +
                        "<div class='card'>NON-CDN<br><b>" + noncdn + "</b></div>" +
                        "<div class='card'>Working<br><b>" + working + "</b></div>" +
                        "<div class='card'>Broken<br><b>" + broken + "</b></div>" +

                        "<br><br>" +

                        "<button onclick=\"filterRows('all')\">All</button>" +
                        "<button onclick=\"filterRows('cdn')\">CDN</button>" +
                        "<button onclick=\"filterRows('noncdn')\">NON-CDN</button>" +
                        "<button onclick=\"filterRows('working')\">Working</button>" +
                        "<button onclick=\"filterRows('broken')\">Broken</button>" +

                        "<br><br>" +

                        "<table>" +
                        "<thead><tr>" +
                        "<th>Preview</th>" +
                        "<th>URL</th>" +
                        "<th>Status Code</th>" +
                        "<th>CDN</th>" +
                        "<th>Status</th>" +
                        "</tr></thead><tbody>" +

                        tableRows +

                        "</tbody></table>" +
                        "</body></html>";

        try {
            java.nio.file.Files.writeString(Paths.get("report.html"), html);

            // auto open browser
            if (Desktop.isDesktopSupported()) {
                Desktop.getDesktop().browse(new java.io.File("report.html").toURI());
            }

        } catch (Exception e) {
            e.printStackTrace();
        }

        System.out.println("\nDONE: Report generated (HTML + Excel + Screenshot)\n");
    }
}