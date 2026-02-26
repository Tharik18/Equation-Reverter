package Service;import org.w3c.dom.*;
import javax.xml.parsers.*;
import javax.xml.transform.*;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;
import java.io.*;
import java.util.*;
import java.util.zip.*;

public class InlineToEQTagConverter {
    
    public static void main(String[] args) {
        // Set your input and output file paths here
        String inputDocxPath = "C:\\Users\\Admin\\Downloads\\EPM1395590_CLN.docx";
        String outputDocxPath = "C:\\Users\\Admin\\Downloads\\output_converted.docx";
        
        try {
            applyStyleToMath(inputDocxPath, outputDocxPath);
            System.out.println("Successfully processed: " + outputDocxPath);
        } catch (Exception e) {
            System.err.println("Error processing file: " + e.getMessage());
            e.printStackTrace();
        }
    }
    
    public static void applyStyleToMath(String inputDocx, String outputDocx) throws Exception {
        // Create temp directory for extraction
        File tempDir = new File(System.getProperty("java.io.tmpdir"), "docx_temp_" + System.currentTimeMillis());
        tempDir.mkdirs();
        
        try {
            // Extract DOCX
            unzipDocx(inputDocx, tempDir);
            
            // Process document.xml
            File documentXml = new File(tempDir, "word/document.xml");
            if (documentXml.exists()) {
                processDocumentXml(documentXml);
            }
            
            // Rezip to output
            zipDocx(tempDir, outputDocx);
            
        } finally {
            // Cleanup temp directory
            deleteDirectory(tempDir);
        }
    }
    
    private static void processDocumentXml(File xmlFile) throws Exception {
        DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
        factory.setNamespaceAware(true);
        DocumentBuilder builder = factory.newDocumentBuilder();
        Document doc = builder.parse(xmlFile);
        
        // Find all w:p (paragraph) elements
        NodeList paragraphs = doc.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "p");
        
        List<Element> paragraphsToProcess = new ArrayList<>();
        for (int i = 0; i < paragraphs.getLength(); i++) {
            paragraphsToProcess.add((Element) paragraphs.item(i));
        }
        
        for (Element paragraph : paragraphsToProcess) {
            // Check if paragraph contains m:oMath elements
            NodeList mathElements = paragraph.getElementsByTagNameNS("http://schemas.openxmlformats.org/officeDocument/2006/math", "oMath");
            
            if (mathElements.getLength() > 0) {
                // Split paragraph and apply style to math elements only
                splitParagraphForMath(paragraph, doc);
            }
        }
        
        // Save modified XML
        TransformerFactory transformerFactory = TransformerFactory.newInstance();
        Transformer transformer = transformerFactory.newTransformer();
        transformer.setOutputProperty(OutputKeys.INDENT, "yes");
        transformer.setOutputProperty(OutputKeys.ENCODING, "UTF-8");
        
        DOMSource source = new DOMSource(doc);
        StreamResult result = new StreamResult(xmlFile);
        transformer.transform(source, result);
    }
    
    private static void splitParagraphForMath(Element paragraph, Document doc) {
        Node parent = paragraph.getParentNode();
        List<Node> children = new ArrayList<>();
        
        // Collect all child nodes
        NodeList childNodes = paragraph.getChildNodes();
        for (int i = 0; i < childNodes.getLength(); i++) {
            children.add(childNodes.item(i));
        }
        
        // Get original paragraph properties (if any) to preserve for non-math content
        Element originalPPr = null;
        for (Node child : children) {
            if (child.getNodeType() == Node.ELEMENT_NODE) {
                Element elem = (Element) child;
                if ("pPr".equals(elem.getLocalName())) {
                    originalPPr = (Element) elem.cloneNode(true);
                    break;
                }
            }
        }
        
        List<List<Node>> segments = new ArrayList<>();
        List<Node> currentSegment = new ArrayList<>();
        boolean currentSegmentHasMath = false;
        
        // Group children into segments (text, math, text, math, etc.)
        for (Node child : children) {
            if (child.getNodeType() == Node.ELEMENT_NODE && "pPr".equals(child.getLocalName())) {
                continue; // Skip pPr, we'll add it back later
            }
            
            boolean isMath = isMathElement(child);
            
            if (isMath && !currentSegment.isEmpty() && !currentSegmentHasMath) {
                // Start new segment for math
                segments.add(currentSegment);
                currentSegment = new ArrayList<>();
                currentSegmentHasMath = true;
            } else if (!isMath && !currentSegment.isEmpty() && currentSegmentHasMath) {
                // Start new segment for non-math
                segments.add(currentSegment);
                currentSegment = new ArrayList<>();
                currentSegmentHasMath = false;
            } else if (currentSegment.isEmpty()) {
                currentSegmentHasMath = isMath;
            }
            
            currentSegment.add(child);
        }
        
        if (!currentSegment.isEmpty()) {
            segments.add(currentSegment);
        }
        
        // Create new paragraphs for each segment
        for (int i = 0; i < segments.size(); i++) {
            List<Node> segment = segments.get(i);
            boolean hasMath = isMathElement(segment.get(0));
            
            Element newParagraph = doc.createElementNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w:p");
            
            // Add paragraph properties
            if (hasMath) {
                // Create pPr with TEXTIND style for math
                Element pPr = doc.createElementNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w:pPr");
                Element pStyle = doc.createElementNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w:pStyle");
                pStyle.setAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w:val", "EQ");
                pPr.appendChild(pStyle);
                newParagraph.appendChild(pPr);
            } else if (originalPPr != null) {
                // Use original paragraph properties for non-math content
                newParagraph.appendChild(originalPPr.cloneNode(true));
            }
            
            // Add content
            for (Node node : segment) {
                newParagraph.appendChild(node.cloneNode(true));
            }
            
            // Insert new paragraph
            parent.insertBefore(newParagraph, paragraph);
        }
        
        // Remove original paragraph
        parent.removeChild(paragraph);
    }
    
    private static boolean isMathElement(Node node) {
        if (node.getNodeType() != Node.ELEMENT_NODE) {
            return false;
        }
        
        Element elem = (Element) node;
        
        // Check if it's m:oMath or m:oMathPara
        if ("oMath".equals(elem.getLocalName()) || "oMathPara".equals(elem.getLocalName())) {
            return true;
        }
        
        // Check if it contains m:oMath
        NodeList mathNodes = elem.getElementsByTagNameNS("http://schemas.openxmlformats.org/officeDocument/2006/math", "oMath");
        return mathNodes.getLength() > 0;
    }
    
    private static void unzipDocx(String zipFile, File destDir) throws IOException {
        byte[] buffer = new byte[1024];
        try (ZipInputStream zis = new ZipInputStream(new FileInputStream(zipFile))) {
            ZipEntry entry;
            while ((entry = zis.getNextEntry()) != null) {
                File newFile = new File(destDir, entry.getName());
                if (entry.isDirectory()) {
                    newFile.mkdirs();
                } else {
                    new File(newFile.getParent()).mkdirs();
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
    
    private static void zipDirectory(File folder, String parentFolder, ZipOutputStream zos) throws IOException {
        for (File file : folder.listFiles()) {
            if (file.isDirectory()) {
                zipDirectory(file, parentFolder + "/" + file.getName(), zos);
                continue;
            }
            
            String zipEntryName = parentFolder + "/" + file.getName();
            // Remove the temp directory prefix
            zipEntryName = zipEntryName.substring(zipEntryName.indexOf("/") + 1);
            
            try (FileInputStream fis = new FileInputStream(file)) {
                ZipEntry zipEntry = new ZipEntry(zipEntryName);
                zos.putNextEntry(zipEntry);
                
                byte[] buffer = new byte[1024];
                int len;
                while ((len = fis.read(buffer)) > 0) {
                    zos.write(buffer, 0, len);
                }
                zos.closeEntry();
            }
        }
    }
    
    private static void deleteDirectory(File directory) {
        File[] files = directory.listFiles();
        if (files != null) {
            for (File file : files) {
                if (file.isDirectory()) {
                    deleteDirectory(file);
                } else {
                    file.delete();
                }
            }
        }
        directory.delete();
    }
}