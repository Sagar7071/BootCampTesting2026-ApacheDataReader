package ApacheDataReaderPOI;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ApacheDataReaderPOI {

	public static void main(String[] args) throws Exception {
		// TODO Auto-generated method stub
         File src = new File("C:\\BootcampSeleniumTesting2026\\ApacheDataReader\\ApacheDataReader\\Book 2.xlsx");
         FileInputStream fis = new FileInputStream(src);
         XSSFWorkbook wb = new XSSFWorkbook(fis);
         XSSFSheet sheet1 = wb.getSheetAt(0);
         
         String data0 = sheet1.getRow(0).getCell(0).getStringCellValue();
         System.out.println("data from Excel is ..." + data0);
         
         String data1 = sheet1.getRow(0).getCell(1).getStringCellValue();
         System.out.println("data from excel is " + data1 );
         wb.close();
         
         
	}

}
