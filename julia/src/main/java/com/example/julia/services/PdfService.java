package com.example.julia.services;
import org.springframework.stereotype.Service;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;

@Service
public class PdfService  {
    

    public byte[] convertPdfToWord(InputStream pdfInputStream) throws IOException {

        //Load PDF file
        try (PDDocument document = Loader.loadPDF(pdfInputStream.readAllBytes())) {
            
            //Extract PDF text
            PDFTextStripper stripper = new PDFTextStripper();
            String text = stripper.getText(document);

            try (XWPFDocument wordDocument = new XWPFDocument()) {
                XWPFParagraph paragraph = wordDocument.createParagraph();
                XWPFRun run = paragraph.createRun();

                // Insert extracted text
                run.setText(text);

                //Convert word doc to bytes array to download
                ByteArrayOutputStream out = new ByteArrayOutputStream();
                wordDocument.write(out);
                return out.toByteArray();
            }
        }

    }


}
