package com.example.julia.services;

import java.awt.image.BufferedImage;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.List;

import javax.imageio.ImageIO;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDResources;
import org.apache.pdfbox.pdmodel.graphics.PDXObject;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.pdfbox.text.TextPosition;
import org.apache.poi.util.Units;
import org.apache.poi.xwpf.usermodel.ParagraphAlignment;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.springframework.stereotype.Service;

@Service
public class PdfService {

    /**
     * Convierte un InputStream de PDF a un arreglo de bytes de un documento Word (.docx)
     * intentando preservar el formato, las fuentes y las imágenes originales.
     */
    public byte[] convertPdfToWord(InputStream pdfInputStream) throws IOException {
        // Leemos todos los bytes para evitar problemas de stream cerrado durante el proceso
        byte[] pdfBytes = pdfInputStream.readAllBytes();
        
        try (PDDocument document = Loader.loadPDF(pdfBytes)) {
            XWPFDocument wordDocument = new XWPFDocument();

            // Configuramos el stripper para procesar página por página
            HighFidelityStripper stripper = new HighFidelityStripper(wordDocument);

            for (int i = 0; i < document.getNumberOfPages(); i++) {
                stripper.setStartPage(i + 1);
                stripper.setEndPage(i + 1);
                
                // Procesar el texto de la página (esto escribe directamente en wordDocument)
                stripper.getText(document);

                // Procesar las imágenes de la página actual
                PDPage page = document.getPage(i);
                extractImagesToWord(page, wordDocument);

                // Añadir salto de página si no es la última
                if (i < document.getNumberOfPages() - 1) {
                    XWPFParagraph breakPara = wordDocument.createParagraph();
                    breakPara.setPageBreak(true);
                }
            }

            ByteArrayOutputStream out = new ByteArrayOutputStream();
            wordDocument.write(out);
            byte[] docxBytes = out.toByteArray();
            wordDocument.close();
            return docxBytes;
        }
    }

    private void extractImagesToWord(PDPage page, XWPFDocument doc) throws IOException {
        PDResources resources = page.getResources();
        if (resources == null) return;

        for (COSName name : resources.getXObjectNames()) {
            try {
                PDXObject xobject = resources.getXObject(name);
                if (xobject instanceof PDImageXObject) {
                    PDImageXObject pdImage = (PDImageXObject) xobject;
                    BufferedImage bim = pdImage.getImage();
                    
                    ByteArrayOutputStream os = new ByteArrayOutputStream();
                    ImageIO.write(bim, "png", os);
                    byte[] imgBytes = os.toByteArray();

                    XWPFParagraph p = doc.createParagraph();
                    p.setAlignment(ParagraphAlignment.CENTER);
                    XWPFRun r = p.createRun();
                    
                    try (ByteArrayInputStream is = new ByteArrayInputStream(imgBytes)) {
                        // Cálculo de dimensiones proporcionales (Max ancho 450 EMU)
                        int maxWidth = 450;
                        int width = Math.min(bim.getWidth(), maxWidth);
                        int height = (int) (width * ((double) bim.getHeight() / bim.getWidth()));
                        
                        r.addPicture(is, XWPFDocument.PICTURE_TYPE_PNG, "extracted_image.png", 
                                     Units.toEMU(width), Units.toEMU(height));
                    }
                }
            } catch (Exception e) {
                // Registro silencioso de errores de objetos individuales para no interrumpir el flujo
                System.err.println("Aviso: No se pudo procesar una imagen del PDF.");
            }
        }
    }

    /**
     * Clase interna especializada en extraer texto manteniendo metadatos de formato.
     */
    private static class HighFidelityStripper extends PDFTextStripper {
        private final XWPFDocument doc;

        public HighFidelityStripper(XWPFDocument doc) throws IOException {
            this.doc = doc;
            setSortByPosition(true); // Crucial para respetar el layout original
        }

        @Override
        protected void writeString(String string, List<TextPosition> textPositions) throws IOException {
            if (string.trim().isEmpty()) return;

            XWPFParagraph paragraph = doc.createParagraph();
            
            // Simular sangría basada en la posición horizontal
            float xPos = textPositions.get(0).getXDirAdj();
            if (xPos > 50) {
                paragraph.setIndentationLeft((int)(xPos * 15)); // Factor de escala para Word
            }

            XWPFRun run = null;
            String activeFont = "";
            float activeSize = 0;

            for (TextPosition pos : textPositions) {
                String fontName = pos.getFont().getName();
                float fontSize = pos.getFontSizeInPt();
                
                // Lógica de detección de estilos por nombre de fuente (Common PDF practice)
                boolean bold = fontName.toLowerCase().contains("bold") || fontName.toLowerCase().contains("black");
                boolean italic = fontName.toLowerCase().contains("italic") || fontName.toLowerCase().contains("oblique");

                // Si detectamos un cambio de formato, creamos un nuevo 'Run' en el párrafo
                if (run == null || !fontName.equals(activeFont) || fontSize != activeSize) {
                    run = paragraph.createRun();
                    run.setFontSize(Math.round(fontSize));
                    run.setBold(bold);
                    run.setItalic(italic);
                    
                    // Limpieza de fuentes embebidas (ej. 'ABCDEF+TimesNewRoman' -> 'TimesNewRoman')
                    String family = fontName.contains("+") ? fontName.split("\\+")[1] : fontName;
                    family = family.split("-")[0]; // Eliminar variantes como '-Bold' del nombre de la familia
                    run.setFontFamily(family);

                    activeFont = fontName;
                    activeSize = fontSize;
                }
                run.setText(pos.getUnicode());
            }
        }
    }
}
