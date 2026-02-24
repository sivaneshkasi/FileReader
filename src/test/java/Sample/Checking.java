package Sample;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;



public class Checking {

	public static void main(String[] args) throws IOException {
		File f = new File("F:\\Tasks\\ExcelCheck\\target\\Checking.xlsx");
		FileOutputStream fo = new FileOutputStream(f);
		XSSFWorkbook book = new XSSFWorkbook("Checking");
		  XSSFSheet sheet = book.createSheet();
		  XSSFRow row = sheet.createRow(0);
		  XSSFCell cell = row.createCell(0);
		   cell.setCellValue("Deepi");
		  book.write(fo);
		  book.close();
		  
		  List<String> lc = new ArrayList();
		  lc.add("suresh");
		  lc.add("Suresh");
			 lc.add("siva");
			 lc.add("chakki");
			 lc.add("Geeth");
			 lc.add("John");
			 lc.add("karthi");
			 
			 for(int i = 0; i<lc.size();i++) {
				 	XSSFRow row1 = sheet.createRow(i+1);
				 	XSSFCell cell1 = row1.createCell(i+1);
				 	cell1.setCellValue(i);
			 }
		  book.write(fo);
		  book.close();
		 
		  FileInputStream fi = new FileInputStream("F:\\Tasks\\ExcelCheck\\target\\Checking.xlsx");
		XSSFWorkbook book1 = new XSSFWorkbook(fi);
		XSSFSheet sheet1 = book1.getSheet("Checking");
		for(int i =0;i<lc.size();i++) {
			XSSFRow row2 = sheet1.getRow(i+1);
			XSSFCell cell2 =row2.getCell(i+1);
			String ss = cell2.getStringCellValue();
			System.out.println(ss);
		}
		
		
		
	}
}