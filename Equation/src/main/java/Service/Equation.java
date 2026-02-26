package Service;import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.openxmlformats.schemas.officeDocument.x2006.math.*;
import org.openxmlformats.schemas.officeDocument.x2006.math.CTR;
import org.apache.xmlbeans.XmlCursor;
import java.io.*;
import java.util.*;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.openxmlformats.schemas.officeDocument.x2006.math.*;
import java.io.*;
import java.util.*;

public class Equation {
    
    public static void main(String[] args) {
        String inputPath = "C:\\Users\\Admin\\Downloads\\PSPB1381184_CLN.docx";
        String outputPath = "C:\\Users\\Admin\\Downloads\\New Microsoft Word Document.docx";
        
        try {
            applyEQStyleToEquations(inputPath, outputPath);
            System.out.println("Conversion completed successfully!");
        } catch (Exception e) {
            e.printStackTrace();
        }
    }
    
    public static void applyEQStyleToEquations(String inputPath, String outputPath) throws IOException {
        FileInputStream fis = new FileInputStream(new File(inputPath));
        XWPFDocument document = new XWPFDocument(fis);
        
        int styledCount = 0;
        
        // Process each paragraph
        for (XWPFParagraph paragraph : document.getParagraphs()) {
            CTP ctp = paragraph.getCTP();
            
            // Check if paragraph has inline equations
            if (hasInlineEquations(ctp)) {
                // Apply "EQ" style to this paragraph
                CTPPr pPr = ctp.isSetPPr() ? ctp.getPPr() : ctp.addNewPPr();
                CTString pStyle = pPr.isSetPStyle() ? pPr.getPStyle() : pPr.addNewPStyle();
                pStyle.setVal("EQ");
                
                // Optional: Add paragraph run properties for font settings
                CTParaRPr paraRPr = pPr.isSetRPr() ? pPr.getRPr() : pPr.addNewRPr();
                CTFonts fonts = paraRPr.isSetIns() ? paraRPr.addNewRFonts() : paraRPr.addNewRFonts();
                fonts.setEastAsiaTheme(STTheme.MINOR_EAST_ASIA);
                
                styledCount++;
            }
        }
        
        System.out.println("Applied EQ style to " + styledCount + " paragraph(s) with inline equations");
        
        // Save the modified document
        FileOutputStream fos = new FileOutputStream(new File(outputPath));
        document.write(fos);
        fos.close();
        fis.close();
        document.close();
    }
    
    /**
     * Checks if a paragraph contains inline equations (oMath elements)
     */
    private static boolean hasInlineEquations(CTP paragraph) {
        // Check for direct oMath elements
        if (paragraph.sizeOfOMathArray() > 0) {
            return true;
        }
        
        // Check in runs for oMath
        for (org.openxmlformats.schemas.wordprocessingml.x2006.main.CTR run : paragraph.getRList()) {
            org.w3c.dom.Node node = run.getDomNode();
            org.w3c.dom.NodeList children = node.getChildNodes();
            
            for (int i = 0; i < children.getLength(); i++) {
                org.w3c.dom.Node child = children.item(i);
                if (child.getLocalName() != null && child.getLocalName().equals("oMath")) {
                    return true;
                }
            }
        }
        
        return false;
    }
}