package Sample;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
public class Test {

	public static void main(String[] args) throws IOException{
		 File fc = new File("F:\\Tasks\\ExcelCheck\\target\\Book1.xlsx");
		 FileOutputStream f = new FileOutputStream(fc);
		 XSSFWorkbook xs = new XSSFWorkbook();
		 XSSFSheet sheet = xs.createSheet("Book1");
		 XSSFRow row = sheet.createRow(0);
		 XSSFCell cell = row.createCell(0);
		 cell.setCellValue("Naveen");
		 //xs.write(f);
		 
		 List<String> lc = new ArrayList<String>();
		 lc.add("Suresh");
		 lc.add("siva");
		 lc.add("chakki");
		 lc.add("Geeth");
		 lc.add("John");
		 lc.add("karthi");
		 for(int i = 0;i<lc.size();i++) {
			 XSSFRow row1 = sheet.createRow(i+1);
			 XSSFCell cell1 = row1.createCell(i+1);
			 cell1.setCellValue(lc.get(i));
			 
		 }
		 xs.write(f);
		 xs.close();
		 
		 
		 FileInputStream fi = new FileInputStream("F:\\Tasks\\ExcelCheck\\target\\Book1.xlsx");
		 XSSFWorkbook s = new XSSFWorkbook(fi);
		 XSSFSheet sheet1 = s.getSheet("Book1");
		 for(int i =0; i<lc.size();i++) {
			 XSSFRow row2 = sheet1.getRow(i+1);
			// if(row2 != null) {

			        XSSFCell cell2 = row2.getCell(i+1);

			      //  if(cell2 != null) {
			           String data= cell2.getStringCellValue();
			           System.out.println(data);
			          
			        }
		 s.close();
		 fi.close();
		 }
		 
		 

		

	}
