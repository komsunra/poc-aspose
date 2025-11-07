import com.aspose.words.*;
import com.aspose.words.shaping.harfbuzz.HarfBuzzTextShaperFactory;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.net.URL;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;

import static java.util.Objects.isNull;

public class PocAsposeWord {
    public static void main(String[] args) {
        PocAsposeWord.loadLicense(); // โหลด license ถ้ามี

        try {
            System.out.println("เริ่มทดสอบการแปลง Word → PDF ...");

            // โหลดไฟล์ Word
            FileInputStream input = new FileInputStream("src/main/resources/report/templates/report-template01.docx");
            Document doc = new Document(input);

            //แก้ปัญหาเรื่องแปลง docx to pdf แล้วสระและวรรณยุคทแสดงผลทับกัน เช่นคำว่า ที่ นี้ นั้น ฯ
            doc.getLayoutOptions().setTextShaperFactory(
                    HarfBuzzTextShaperFactory.getInstance()
            );

            // ---------- 🎯 ตั้งค่าฟอนต์ภาษาไทย ----------
            FontSettings fontSettings = loadFontSetting();
            doc.setFontSettings(fontSettings);

            // ✅ แสดงรายชื่อฟอนต์ทั้งหมดที่โหลดได้จริง
            FontInfoCollection allFonts = doc.getFontInfos();
            System.out.println("Fonts detected in document:");
            for (int i = 0; i < allFonts.getCount(); i++) {
                System.out.println(" - " + allFonts.get(i).getName());
            }


            // ---------- 📝 แทนค่าข้อมูลในเอกสาร ----------
            doc.getRange().replace("[INSURE_FULL_NAME]", "นายสมชาย ใจดี");
            doc.getRange().replace("[POLICY_NUMBER]", "W7HT35 001");
            doc.getRange().replace("[VEHICLE_BRAND]", "HONDA");
            doc.getRange().replace("[VEHICLE_MODEL]", "CIVIC eHEV RS");
            doc.getRange().replace("[VEHICLE_COLOR]", "ดำ (BLACK)");

            // ---------- ✍️ แทรกลายเซ็น ----------
            DocumentBuilder builder = new DocumentBuilder(doc);
            if (doc.getRange().getBookmarks().get("Signature") != null) {
                builder.moveToBookmark("Signature");
                builder.insertImage("src/main/resources/report/signatures/approver01.png", 120, 60);
            } else {
                System.out.println("⚠️ ไม่พบบุ๊กมาร์ค Signature");
            }

            // ---------- 💧 ลบ placeholder ถ้ามี ----------
            doc.getRange().replace("<<Signature Here>>", "", new FindReplaceOptions());

            // ---------- 💦 ใส่ลายน้ำ ----------
            addImageWatermark(doc, "src/main/resources/report/watermark/watermark-copy.jpg");

            // ---------- 📄 บันทึกเป็น PDF ----------
            PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

            pdfSaveOptions.setPrettyFormat(true);
            pdfSaveOptions.setPreserveFormFields(true);
            pdfSaveOptions.setEmbedFullFonts(true);


            String outputPath = "target/output-aspose.pdf";
            try (FileOutputStream out = new FileOutputStream(outputPath)) {

                doc.save(out, pdfSaveOptions);
                // doc.save(out, pdfSaveOptions);
            }

        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    public static void convertToPdf(String inputPath, String outputDir) throws Exception {
        File inputFile = new File(inputPath);
        if (!inputFile.exists()) {
            throw new IllegalArgumentException("❌ ไม่พบไฟล์: " + inputPath);
        }

        // 🔹 เรียก LibreOffice แบบ headless
        ProcessBuilder pb = new ProcessBuilder(
                "soffice",
                "--headless",
                "--convert-to", "pdf",
                "--outdir", outputDir,
                inputPath
        );

        pb.redirectErrorStream(true);
        Process process = pb.start();
        process.waitFor();

        System.out.println("✅ แปลงสำเร็จ: " + outputDir + inputFile.getName().replace(".docx", ".pdf"));
    }



    public static void loadLicense() {
        try {
            // โหลด license จาก resources
            //Todo: แก้ไข path เก็บไฟล์ license หากไม่มี license จะมีลายน้ำ aspose แสดง
            InputStream licStream = PocAsposeWord.class.getResourceAsStream("/Aspose.Words.Java.lic");

            if (licStream == null) {
                throw new RuntimeException("ไม่พบไฟล์ license ใน resources");
            }

            License license = new License();
            license.setLicense(licStream);

            System.out.println("✅ โหลด license สำเร็จ (Aspose.Words)");
        } catch (Exception e) {
            System.err.println("⚠️ ไม่สามารถโหลด license: " + e.getMessage());
        }
    }


    private static FontSettings loadFontSetting(){
        FontSettings fontSettings = null;
        Path fontPath =  Paths.get("src/main/resources/report/templates/fonts");
        fontSettings = FontSettings.getDefaultInstance();
        fontSettings.setFontsSources(
                new FontSourceBase[]{
                        new FolderFontSource(fontPath.toString(), true, 1),
                        new SystemFontSource(0)
                }
        );

        return  fontSettings;
    }

    private static void addImageWatermark(Document doc, String imagePath) throws Exception {
        Shape watermark = new Shape(doc, ShapeType.IMAGE);
        watermark.getImageData().setImage(new FileInputStream(imagePath));
        watermark.setWidth(400);
        watermark.setHeight(300);
        watermark.setRotation(-20);
        watermark.setWrapType(WrapType.NONE);
        watermark.setRelativeHorizontalPosition(RelativeHorizontalPosition.PAGE);
        watermark.setRelativeVerticalPosition(RelativeVerticalPosition.PAGE);
        watermark.setHorizontalAlignment(HorizontalAlignment.CENTER);
        watermark.setVerticalAlignment(VerticalAlignment.CENTER);

        Paragraph watermarkPara = new Paragraph(doc);
        watermarkPara.appendChild(watermark);

        for (Section sect : doc.getSections()) {
            insertWatermarkIntoHeader(watermarkPara, sect, HeaderFooterType.HEADER_PRIMARY);
            insertWatermarkIntoHeader(watermarkPara, sect, HeaderFooterType.HEADER_FIRST);
            insertWatermarkIntoHeader(watermarkPara, sect, HeaderFooterType.HEADER_EVEN);
        }
    }

    private static void insertWatermarkIntoHeader(Paragraph watermarkPara, Section sect, int headerType) throws Exception {
        HeaderFooter header = sect.getHeadersFooters().getByHeaderFooterType(headerType);
        if (header == null) {
            header = new HeaderFooter(sect.getDocument(), headerType);
            sect.getHeadersFooters().add(header);
        }
        header.appendChild(watermarkPara.deepClone(true));
    }


}
