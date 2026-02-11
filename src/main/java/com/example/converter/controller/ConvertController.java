package com.example.converter.controller;

import java.io.ByteArrayOutputStream;
import java.io.IOException;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.CrossOrigin;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

import com.itextpdf.kernel.pdf.PdfDocument;
import com.itextpdf.kernel.pdf.PdfWriter;
import com.itextpdf.layout.Document;
import com.itextpdf.layout.element.Paragraph;

@RestController
@CrossOrigin(origins = "http://localhost:5173")
@RequestMapping("/api")
public class ConvertController {
	@PostMapping("/word-to-pdf")
    public ResponseEntity<byte[]> convertWordToPdf(
            @RequestParam("file") MultipartFile file) throws Exception {

        XWPFDocument doc = new XWPFDocument(file.getInputStream());
        ByteArrayOutputStream out = new ByteArrayOutputStream();

        PdfWriter writer = new PdfWriter(out);
        PdfDocument pdf = new PdfDocument(writer);
        Document pdfDoc = new Document(pdf);

        for (XWPFParagraph paragraph : doc.getParagraphs()) {
            pdfDoc.add(new Paragraph(paragraph.getText()));
        }

        pdfDoc.close();
        doc.close();

        return ResponseEntity.ok()
                .header("Content-Disposition", "attachment; filename=converted.pdf")
                .contentType(MediaType.APPLICATION_PDF)
                .body(out.toByteArray());
    }

    @PostMapping("/pdf-to-doc")
    public ResponseEntity<byte[]> convertPdfToWord(
            @RequestParam("file") MultipartFile pdfFile) throws IOException {

        PDDocument document = PDDocument.load(pdfFile.getInputStream());
        PDFTextStripper stripper = new PDFTextStripper();
        String text = stripper.getText(document);

        XWPFDocument wordDocument = new XWPFDocument();
        XWPFParagraph paragraph = wordDocument.createParagraph();
        XWPFRun run = paragraph.createRun();
        run.setText(text);

        ByteArrayOutputStream out = new ByteArrayOutputStream();
        wordDocument.write(out);

        document.close();
        wordDocument.close();

        return ResponseEntity.ok()
                .header("Content-Disposition", "attachment; filename=converted.docx")
                .contentType(MediaType.APPLICATION_OCTET_STREAM)
                .body(out.toByteArray());
    }

	}
