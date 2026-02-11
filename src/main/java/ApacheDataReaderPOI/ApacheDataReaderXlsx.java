package ApacheDataReaderPOI;
import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

//Read the data from excel sheet using apache POI. Print Multiple Set Of Data 
public class ApacheDataReaderXlsx {

	public static void main(String[] args) throws Exception {
		// TODO Auto-generated method stub
        File src = new File("C:\\BootcampSeleniumTesting2026\\ApacheDataReader\\ApacheDataReader\\Book 2.xlsx");
        FileInputStream fis = new FileInputStream(src);
        XSSFWorkbook wb = new XSSFWorkbook(fis);
        for(int i =0; i<5; i++) {
        	XSSFSheet sheet1 = wb.getSheetAt(0);  // if multiple sheet then we use
        	//wb.getSheetAt(i)
            
            String data0 = sheet1.getRow(i).getCell(0).getStringCellValue();
            System.out.println("data from Excel is ..." + data0);
            
            String data1 = sheet1.getRow(i).getCell(1).getStringCellValue();
            System.out.println("data from excel is " + data1 );
        }
        
        wb.close();
	}

}
