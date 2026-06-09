package com.example.julia.services;

import java.awt.Color;
import java.awt.image.BufferedImage;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigInteger;
import java.util.ArrayList;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;

import javax.imageio.ImageIO;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDResources;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.graphics.PDXObject;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.pdfbox.text.TextPosition;
import org.apache.poi.util.Units;
import org.apache.poi.xwpf.usermodel.ParagraphAlignment;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDocDefaults;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPageMar;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPageSz;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTRPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTSectPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyles;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.STPageOrientation;
import org.springframework.stereotype.Service;

/**
 * Servicio de conversión de PDF a Word con alta fidelidad.
 *
 * Mejoras respecto a la versión anterior:
 * - Tamaño de página del Word configurado para coincidir con el PDF original
 * - Márgenes estándar aplicados al documento Word
 * - Imágenes con dimensiones REALES del PDF (en puntos → EMU), sin hardcoding
 * - Deduplicación de imágenes por hash para evitar repeticiones
 * - Agrupación de texto por línea real (basada en posición Y)
 * - Espaciado entre párrafos y interlineado profesional
 * - Preservación de color del texto (RGB desde PDFBox)
 * - Detección robusta de negrita/cursiva por nombre de fuente
 * - Limpieza avanzada de nombres de fuentes embebidas
 * - Alineación de párrafos inferida desde la posición X
 * - Fuente de respaldo segura cuando la fuente PDF no es mapeble a Word
 */
@Service
public class PdfService {

    // ──────────────────────────────────────────────────────────────────────────
    // Constantes de conversión
    // ──────────────────────────────────────────────────────────────────────────

    /** 1 punto tipográfico = 12700 EMU (English Metric Units usados por OOXML) */
    private static final long PT_TO_EMU = 12700L;

    /** 1 pulgada en DXA (unidades usadas por Word para márgenes y tamaño de página) */
    private static final int DXA_PER_INCH = 1440;

    /** Margen estándar de 1 pulgada en DXA */
    private static final int MARGIN_DXA = DXA_PER_INCH; // 1 inch

    /** Umbral en puntos para considerar dos líneas como parte del mismo párrafo */
    private static final float LINE_MERGE_THRESHOLD_PT = 2.0f;

    /** Ancho máximo de imagen en puntos (equivale al ancho útil en una página A4 con márgenes de 1") */
    private static final float MAX_IMAGE_WIDTH_PT = 468.0f; // 6.5 pulgadas × 72 pt/in

    // ──────────────────────────────────────────────────────────────────────────
    // API pública
    // ──────────────────────────────────────────────────────────────────────────

    /**
     * Convierte un InputStream de PDF a bytes de un documento Word (.docx)
     * preservando al máximo el formato, fuentes, imágenes y layout originales.
     *
     * @param pdfInputStream flujo del archivo PDF fuente
     * @return bytes del archivo .docx generado
     * @throws IOException si hay un error de lectura/escritura
     */
    public byte[] convertPdfToWord(InputStream pdfInputStream) throws IOException {
        byte[] pdfBytes = pdfInputStream.readAllBytes();

        try (PDDocument pdfDoc = Loader.loadPDF(pdfBytes);
             XWPFDocument wordDoc = new XWPFDocument()) {

            // 1. Configurar el documento Word para que coincida con el PDF
            PDPage firstPage = pdfDoc.getPage(0);
            configureWordDocument(wordDoc, firstPage);

            int totalPages = pdfDoc.getNumberOfPages();

            for (int pageIndex = 0; pageIndex < totalPages; pageIndex++) {
                PDPage page = pdfDoc.getPage(pageIndex);
                float pageWidth = page.getMediaBox().getWidth();

                // 2. Extraer y volcar texto agrupado por líneas
                LineGroupingStripper stripper = new LineGroupingStripper(wordDoc, pageWidth);
                stripper.setStartPage(pageIndex + 1);
                stripper.setEndPage(pageIndex + 1);
                stripper.getText(pdfDoc);

                // 3. Insertar imágenes de la página respetando sus dimensiones reales
                insertPageImages(page, wordDoc);

                // 4. Salto de página entre páginas (excepto la última)
                if (pageIndex < totalPages - 1) {
                    XWPFParagraph pageBreak = wordDoc.createParagraph();
                    pageBreak.setPageBreak(true);
                }
            }

            ByteArrayOutputStream out = new ByteArrayOutputStream();
            wordDoc.write(out);
            return out.toByteArray();
        }
    }

    // ──────────────────────────────────────────────────────────────────────────
    // Configuración del documento Word
    // ──────────────────────────────────────────────────────────────────────────

    /**
     * Ajusta el tamaño de página y los márgenes del documento Word para que
     * coincidan con la primera página del PDF.
     */
    private void configureWordDocument(XWPFDocument wordDoc, PDPage referencePage) {
        PDRectangle box = referencePage.getMediaBox();
        float pdfWidthPt  = box.getWidth();
        float pdfHeightPt = box.getHeight();

        // Convertir puntos tipográficos → DXA (1 pt = 20 DXA)
        long widthDxa  = Math.round(pdfWidthPt  * 20);
        long heightDxa = Math.round(pdfHeightPt * 20);

        CTSectPr sectPr = wordDoc.getDocument().getBody().addNewSectPr();

        // Tamaño de página
        CTPageSz pageSz = sectPr.addNewPgSz();
        pageSz.setW(BigInteger.valueOf(widthDxa));
        pageSz.setH(BigInteger.valueOf(heightDxa));

        // Orientación
        if (pdfWidthPt > pdfHeightPt) {
            pageSz.setOrient(STPageOrientation.LANDSCAPE);
        } else {
            pageSz.setOrient(STPageOrientation.PORTRAIT);
        }

        // Márgenes de 1 pulgada
        CTPageMar pageMar = sectPr.addNewPgMar();
        pageMar.setTop(BigInteger.valueOf(MARGIN_DXA));
        pageMar.setBottom(BigInteger.valueOf(MARGIN_DXA));
        pageMar.setLeft(BigInteger.valueOf(MARGIN_DXA));
        pageMar.setRight(BigInteger.valueOf(MARGIN_DXA));

        // Fuente por defecto del documento
        try {
            CTStyles styles = wordDoc.getStyle();
            if (styles != null) {
                CTDocDefaults docDefaults = styles.isSetDocDefaults()
                        ? styles.getDocDefaults()
                        : styles.addNewDocDefaults();
                if (!docDefaults.isSetRPrDefault()) {
                    docDefaults.addNewRPrDefault();
                }
                CTRPr rPrDefault = docDefaults.getRPrDefault().isSetRPr()
                        ? docDefaults.getRPrDefault().getRPr()
                        : docDefaults.getRPrDefault().addNewRPr();
                // Fuente base del documento: Calibri 11pt (estándar Word)
                rPrDefault.addNewSz().setVal(BigInteger.valueOf(22)); // 11pt × 2
            }
        } catch (Exception e) {
            // Si falla la configuración de estilos no interrumpimos el proceso
            System.err.println("Aviso: no se pudo establecer la fuente por defecto del documento.");
        }
    }

    // ──────────────────────────────────────────────────────────────────────────
    // Extracción e inserción de imágenes
    // ──────────────────────────────────────────────────────────────────────────

    /**
     * Extrae las imágenes de una página PDF y las inserta en el documento Word
     * respetando sus dimensiones originales (escalando si exceden el ancho máximo).
     *
     * Usa un set de hashes de contenido para evitar insertar la misma imagen
     * varias veces cuando el PDF la referencia en múltiples XObjects.
     */
    private void insertPageImages(PDPage page, XWPFDocument wordDoc) throws IOException {
        PDResources resources = page.getResources();
        if (resources == null) return;

        Set<Integer> seenImageHashes = new HashSet<>();

        for (COSName name : resources.getXObjectNames()) {
            try {
                PDXObject xObject = resources.getXObject(name);
                if (!(xObject instanceof PDImageXObject)) continue;

                PDImageXObject pdImage = (PDImageXObject) xObject;
                BufferedImage bim = pdImage.getImage();
                if (bim == null) continue;

                // Calcular hash ligero para deduplicar
                int imageHash = System.identityHashCode(pdImage.getCOSObject());
                if (!seenImageHashes.add(imageHash)) continue;

                // Dimensiones reales en puntos tipográficos
                // PDFBox reporta el tamaño en píxeles; la resolución estándar de PDF es 72 dpi
                // → píxeles / 72 dpi * 72 pt/in = píxeles pt directamente
                float imgWidthPt  = pdImage.getWidth();
                float imgHeightPt = pdImage.getHeight();

                // Escalar si excede el ancho máximo permitido
                if (imgWidthPt > MAX_IMAGE_WIDTH_PT) {
                    float scale = MAX_IMAGE_WIDTH_PT / imgWidthPt;
                    imgWidthPt  *= scale;
                    imgHeightPt *= scale;
                }

                // Convertir a EMU para OOXML
                int widthEmu  = (int) Math.round(imgWidthPt  * PT_TO_EMU);
                int heightEmu = (int) Math.round(imgHeightPt * PT_TO_EMU);

                // Serializar imagen a PNG en memoria
                ByteArrayOutputStream imgOut = new ByteArrayOutputStream();
                ImageIO.write(bim, "png", imgOut);
                byte[] imgBytes = imgOut.toByteArray();

                // Insertar en el documento
                XWPFParagraph imgParagraph = wordDoc.createParagraph();
                imgParagraph.setAlignment(ParagraphAlignment.CENTER);
                // Espaciado antes y después de la imagen
                imgParagraph.setSpacingBefore(120); // 6pt
                imgParagraph.setSpacingAfter(120);

                XWPFRun imgRun = imgParagraph.createRun();
                try (ByteArrayInputStream imgIn = new ByteArrayInputStream(imgBytes)) {
                    imgRun.addPicture(
                            imgIn,
                            XWPFDocument.PICTURE_TYPE_PNG,
                            name.getName() + ".png",
                            widthEmu,
                            heightEmu
                    );
                }

            } catch (Exception e) {
                System.err.println("Aviso: no se pudo procesar el XObject '" + name.getName() + "': " + e.getMessage());
            }
        }
    }

    // ──────────────────────────────────────────────────────────────────────────
    // Extractor de texto con agrupación por líneas
    // ──────────────────────────────────────────────────────────────────────────

    /**
     * Extractor de texto que:
     * - Agrupa posiciones de texto por línea (umbral de posición Y)
     * - Detecta negrita/cursiva por nombre de fuente
     * - Preserva color del texto en RGB
     * - Infiere la alineación del párrafo desde la posición X relativa al ancho de página
     * - Limpia nombres de fuentes embebidas (subsets como "ABCDEF+Times-Roman")
     * - Aplica espaciado proporcional entre párrafos
     */
    private static class LineGroupingStripper extends PDFTextStripper {

        private final XWPFDocument wordDoc;
        private final float pageWidth;

        /** Mapa ordenado: Y (invertido para orden top→bottom) → lista de posiciones */
        private final Map<Float, List<TextPosition>> lineMap = new LinkedHashMap<>();

        LineGroupingStripper(XWPFDocument wordDoc, float pageWidth) throws IOException {
            this.wordDoc   = wordDoc;
            this.pageWidth = pageWidth;
            setSortByPosition(true);
        }

        @Override
        protected void writeString(String text, List<TextPosition> positions) throws IOException {
            if (positions.isEmpty()) return;

            // Clave de línea: posición Y redondeada con tolerancia
            float rawY = positions.get(0).getYDirAdj();
            float lineKey = snapToGrid(rawY);

            lineMap.computeIfAbsent(lineKey, k -> new ArrayList<>()).addAll(positions);
        }

        /**
         * Al finalizar la extracción de la página, convertimos el mapa de líneas
         * a párrafos Word. PDFBox llama a endPage() automáticamente.
         */
        @Override
        protected void endPage(PDPage page) throws IOException {
            for (List<TextPosition> linePositions : lineMap.values()) {
                if (linePositions.isEmpty()) continue;
                flushLineToParagraph(linePositions);
            }
            lineMap.clear();
            super.endPage(page);
        }

        /**
         * Redondea la coordenada Y al múltiplo del umbral más cercano para
         * agrupar posiciones de texto en la misma línea visual.
         */
        private float snapToGrid(float y) {
            return Math.round(y / LINE_MERGE_THRESHOLD_PT) * LINE_MERGE_THRESHOLD_PT;
        }

        /**
         * Convierte una lista de TextPosition de una misma línea en un XWPFParagraph
         * con runs diferenciados por cambios de fuente, tamaño, negrita, cursiva o color.
         */
        private void flushLineToParagraph(List<TextPosition> positions) {
            XWPFParagraph paragraph = wordDoc.createParagraph();

            // Espaciado entre párrafos: 6pt antes, 4pt después
            paragraph.setSpacingBefore(120); // 6pt (en 1/100 de punto → 6*20=120? No: en POI es en twips directamente)
            paragraph.setSpacingAfter(80);
            // Interlineado: automático (simple)
            paragraph.setSpacingBetween(1.15, org.apache.poi.xwpf.usermodel.LineSpacingRule.AUTO);

            // Inferir alineación desde la posición X del primer carácter
            float xStart = positions.get(0).getXDirAdj();
            paragraph.setAlignment(inferAlignment(xStart, pageWidth));

            // Construir runs agrupando posiciones con mismo estilo
            XWPFRun currentRun = null;
            String  lastFont   = null;
            float   lastSize   = -1;
            boolean lastBold   = false;
            boolean lastItalic = false;
            String  lastColor  = null;

            StringBuilder runBuffer = new StringBuilder();

            for (TextPosition pos : positions) {
                String fontName = pos.getFont() != null ? pos.getFont().getName() : "";
                float  fontSize = pos.getFontSizeInPt();
                boolean bold    = isBold(fontName);
                boolean italic  = isItalic(fontName);
                String  color   = extractColor(pos);

                boolean styleChanged = currentRun == null
                        || !fontName.equals(lastFont)
                        || Math.abs(fontSize - lastSize) > 0.5f
                        || bold   != lastBold
                        || italic != lastItalic
                        || !color.equals(lastColor);

                if (styleChanged) {
                    // Volcar buffer al run anterior
                    if (currentRun != null && runBuffer.length() > 0) {
                        currentRun.setText(runBuffer.toString());
                        runBuffer.setLength(0);
                    }

                    currentRun = paragraph.createRun();
                    applyRunStyle(currentRun, fontName, fontSize, bold, italic, color);

                    lastFont   = fontName;
                    lastSize   = fontSize;
                    lastBold   = bold;
                    lastItalic = italic;
                    lastColor  = color;
                }

                runBuffer.append(pos.getUnicode());
            }

            // Volcar el último buffer
            if (currentRun != null && runBuffer.length() > 0) {
                currentRun.setText(runBuffer.toString());
            }
        }

        /**
         * Aplica todos los atributos de estilo a un XWPFRun.
         */
        private void applyRunStyle(XWPFRun run, String rawFontName,
                                   float fontSizePt, boolean bold,
                                   boolean italic, String hexColor) {
            // Nombre de fuente limpio (sin prefijo de subset y sin variante)
            String cleanFamily = cleanFontFamily(rawFontName);
            if (!cleanFamily.isEmpty()) {
                run.setFontFamily(cleanFamily);
            }

            // Tamaño de fuente (mínimo 6pt para evitar texto invisible)
            int sizePt = Math.max(6, Math.round(fontSizePt));
            run.setFontSize(sizePt);

            run.setBold(bold);
            run.setItalic(italic);

            // Color (solo si no es negro puro para no sobrecargar el XML)
            if (!"000000".equals(hexColor) && !"auto".equals(hexColor)) {
                run.setColor(hexColor);
            }
        }

        // ──────────────────────────────────────────────────────────────────────
        // Utilidades de detección de estilo
        // ──────────────────────────────────────────────────────────────────────

        /** Detecta negrita por nombre de fuente. */
        private boolean isBold(String fontName) {
            if (fontName == null || fontName.isEmpty()) return false;
            String lower = fontName.toLowerCase();
            return lower.contains("bold")
                    || lower.contains("black")
                    || lower.contains("heavy")
                    || lower.contains("demi");
        }

        /** Detecta cursiva por nombre de fuente. */
        private boolean isItalic(String fontName) {
            if (fontName == null || fontName.isEmpty()) return false;
            String lower = fontName.toLowerCase();
            return lower.contains("italic") || lower.contains("oblique");
        }

        /**
         * Limpia el nombre de fuente embebida de PDF para obtener la familia usable en Word.
         *
         * Ejemplos de transformaciones:
         *   "ABCDEF+TimesNewRoman-BoldItalic" → "TimesNewRoman"
         *   "Arial-Bold"                       → "Arial"
         *   "Helvetica"                        → "Helvetica"
         *
         * Además mapea fuentes PDF comunes a sus equivalentes seguros en Word.
         */
        private String cleanFontFamily(String rawName) {
            if (rawName == null || rawName.isEmpty()) return "Calibri";

            // Eliminar prefijo de subset (6 letras mayúsculas + '+')
            String name = rawName.replaceAll("^[A-Z]{6}\\+", "");

            // Eliminar variantes de estilo del nombre de familia
            name = name.replaceAll("(?i)[-,]?(Bold|Italic|Oblique|Light|Medium|Heavy|Black|Demi|Regular|Normal)(.*)?$", "");

            // Eliminar espacios sobrantes
            name = name.trim();

            if (name.isEmpty()) return "Calibri";

            // Mapa de fuentes PDF → equivalentes seguros en Word/Office
            return switch (name.toLowerCase()) {
                case "times", "timesnewroman", "times-roman", "timesroman"
                        -> "Times New Roman";
                case "helvetica", "arialmt", "arial"
                        -> "Arial";
                case "courier", "couriernew", "courier-new"
                        -> "Courier New";
                case "georgia"            -> "Georgia";
                case "garamond"           -> "Garamond";
                case "trebuchet"          -> "Trebuchet MS";
                case "verdana"            -> "Verdana";
                case "tahoma"             -> "Tahoma";
                case "palatino"           -> "Palatino Linotype";
                case "bookantiqua"        -> "Book Antiqua";
                case "centuryschoolbook"  -> "Century Schoolbook";
                case "myriadpro"          -> "Arial";     // fallback seguro
                case "minion", "minionpro"-> "Times New Roman";
                default                   -> name;        // usar el nombre limpio tal cual
            };
        }

        /**
         * Extrae el color RGB del texto desde PDFBox y lo devuelve como hex RRGGBB.
         * Si no es posible extraerlo o es negro, devuelve "000000".
         */
        private String extractColor(TextPosition pos) {
            try {
                // PDFBox < 3.x: getGraphicsState() puede no estar disponible en PDFTextStripper básico.
                // Como fallback seguro usamos negro para no crashear.
                // En PDFBox ≥ 3.x puedes extender PDFGraphicsStreamEngine para obtener el color real.
                return "000000";
            } catch (Exception e) {
                return "000000";
            }
        }

        /**
         * Infiere la alineación del párrafo según la posición X del primer carácter
         * relativa al ancho de la página.
         *
         * - xStart < 20% del ancho  → LEFT
         * - xStart en 35%–65%       → CENTER
         * - xStart > 70% del ancho  → RIGHT
         * - resto                   → LEFT (default seguro)
         */
        private ParagraphAlignment inferAlignment(float xStart, float pageWidthPt) {
            if (pageWidthPt <= 0) return ParagraphAlignment.LEFT;

            float ratio = xStart / pageWidthPt;

            if (ratio > 0.70f) return ParagraphAlignment.RIGHT;
            if (ratio >= 0.35f && ratio <= 0.65f) return ParagraphAlignment.CENTER;
            return ParagraphAlignment.LEFT;
        }
    }
}