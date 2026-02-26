package Service;


import org.w3c.dom.*;
import javax.xml.parsers.*;
import javax.xml.transform.*;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;
import java.io.*;
import java.util.*;
import java.util.zip.*;

public class EQTagToInlineConverter {

    private static final String W_NS =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String M_NS =
            "http://schemas.openxmlformats.org/officeDocument/2006/math";

    public static void main(String[] args) {

        String inputDocxPath  = "C:\\Users\\Admin\\Downloads\\output_converted.docx";
        String outputDocxPath = "C:\\Users\\Admin\\Downloads\\reversed_inline.docx";

        try {
            reverseEQToInline(inputDocxPath, outputDocxPath);
            System.out.println("Reverse conversion completed: " + outputDocxPath);
        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    public static void reverseEQToInline(String inputDocx, String outputDocx) throws Exception {

        File tempDir = new File(System.getProperty("java.io.tmpdir"),
                "docx_reverse_" + System.currentTimeMillis());
        tempDir.mkdirs();

        try {
            unzipDocx(inputDocx, tempDir);

            File documentXml = new File(tempDir, "word/document.xml");
            if (documentXml.exists()) {
                reverseDocumentXml(documentXml);
            }

            zipDocx(tempDir, outputDocx);

        } finally {
            deleteDirectory(tempDir);
        }
    }

    private static void reverseDocumentXml(File xmlFile) throws Exception {

        DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
        factory.setNamespaceAware(true);
        DocumentBuilder builder = factory.newDocumentBuilder();
        Document doc = builder.parse(xmlFile);

        reverseEQParagraphs(doc);

        Transformer transformer = TransformerFactory.newInstance().newTransformer();
        transformer.setOutputProperty(OutputKeys.ENCODING, "UTF-8");

        transformer.transform(new DOMSource(doc), new StreamResult(xmlFile));
    }

    private static void reverseEQParagraphs(Document doc) {

        NodeList nodeList = doc.getElementsByTagNameNS(W_NS, "p");

        List<Element> paragraphs = new ArrayList<>();
        for (int i = 0; i < nodeList.getLength(); i++) {
            paragraphs.add((Element) nodeList.item(i));
        }

        for (int i = 0; i < paragraphs.size(); i++) {

            Element eqPara = paragraphs.get(i);
            if (!isEQParagraph(eqPara)) {
                continue;
            }

            NodeList mathList = eqPara.getElementsByTagNameNS(M_NS, "oMath");
            if (mathList.getLength() == 0) {
                continue;
            }

            Element targetPara = null;

            if (i > 0 && !isEQParagraph(paragraphs.get(i - 1))) {
                targetPara = paragraphs.get(i - 1);
            } else if (i + 1 < paragraphs.size()) {
                targetPara = paragraphs.get(i + 1);
            }

            if (targetPara == null) {
                continue;
            }

            for (int m = 0; m < mathList.getLength(); m++) {
                Node math = mathList.item(m).cloneNode(true);

                Element run = doc.createElementNS(W_NS, "w:r");
                run.appendChild(math);
                targetPara.appendChild(run);
            }

            eqPara.getParentNode().removeChild(eqPara);
        }
    }

    private static boolean isEQParagraph(Element p) {

        NodeList pPrList = p.getElementsByTagNameNS(W_NS, "pPr");
        if (pPrList.getLength() == 0) return false;

        Element pPr = (Element) pPrList.item(0);
        NodeList styles = pPr.getElementsByTagNameNS(W_NS, "pStyle");
        if (styles.getLength() == 0) return false;

        Element pStyle = (Element) styles.item(0);
        return "EQ".equals(pStyle.getAttributeNS(W_NS, "val"));
    }

    /* ================= ZIP UTILITIES ================= */

    private static void unzipDocx(String zipFile, File destDir) throws IOException {

        try (ZipInputStream zis = new ZipInputStream(new FileInputStream(zipFile))) {
            ZipEntry entry;
            byte[] buffer = new byte[1024];

            while ((entry = zis.getNextEntry()) != null) {
                File newFile = new File(destDir, entry.getName());

                if (entry.isDirectory()) {
                    newFile.mkdirs();
                } else {
                    newFile.getParentFile().mkdirs();
                    try (FileOutputStream fos = new FileOutputStream(newFile)) {
                        int len;
                        while ((len = zis.read(buffer)) > 0) {
                            fos.write(buffer, 0, len);
                        }
                    }
                }
                zis.closeEntry();
            }
        }
    }

    private static void zipDocx(File sourceDir, String zipFile) throws IOException {

        try (FileOutputStream fos = new FileOutputStream(zipFile);
             ZipOutputStream zos = new ZipOutputStream(fos)) {

            zipDirectory(sourceDir, sourceDir.getName(), zos);
        }
    }

    private static void zipDirectory(File folder, String parent, ZipOutputStream zos)
            throws IOException {

        File[] files = folder.listFiles();
        if (files == null) return;

        for (File file : files) {
            if (file.isDirectory()) {
                zipDirectory(file, parent + "/" + file.getName(), zos);
                continue;
            }

            String entryName = parent + "/" + file.getName();
            entryName = entryName.substring(entryName.indexOf("/") + 1);

            zos.putNextEntry(new ZipEntry(entryName));

            try (FileInputStream fis = new FileInputStream(file)) {
                byte[] buffer = new byte[1024];
                int len;
                while ((len = fis.read(buffer)) > 0) {
                    zos.write(buffer, 0, len);
                }
            }
            zos.closeEntry();
        }
    }

    private static void deleteDirectory(File dir) {

        File[] files = dir.listFiles();
        if (files != null) {
            for (File f : files) {
                if (f.isDirectory()) deleteDirectory(f);
                else f.delete();
            }
        }
        dir.delete();
    }
}
