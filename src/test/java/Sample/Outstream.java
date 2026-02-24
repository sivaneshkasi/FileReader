package Sample;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

import org.apache.poi.hssf.usermodel.HSSFCell;
import org.apache.poi.hssf.usermodel.HSSFRow;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.sl.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Outstream {

	public static void main(String[] args) throws IOException {
		File f = new File("F:\\Tasks\\ExcelCheck\\target\\T3.xlsx");
		FileOutputStream fo = new FileOutputStream(f);
		XSSFWorkbook book = new XSSFWorkbook();
		XSSFSheet sheet = book.createSheet("T3");
		XSSFRow row = sheet.createRow(0);
		XSSFCell cell = row.createCell(0);
		cell.setCellValue("Deepika");
		System.out.println("Data written");
		//book.write(fo);
		fo.close();
		
		List<String> lc = new ArrayList<String>();
		 lc.add("Suresh");
		 lc.add("siva");
		 lc.add("chakki");
		 lc.add("Geeth");
		 lc.add("John");
		 lc.add("karthi");
		 for(int i = 0;i<lc.size();i++) {
			 XSSFRow row1 = sheet.createRow(i+1);
			 XSSFCell cell1 = row.createCell(i+1);
			 System.out.println(lc.get(i));
		 }
		
		book.write(fo);
		book.close();
		
		FileInputStream fi = new FileInputStream(f);
		XSSFWorkbook book1 = new XSSFWorkbook();
		XSSFSheet sheet1 = book1.getSheet("T3");
		for(int i = 0; i<lc.size();i++) {
			XSSFRow row2 = sheet.getRow(i+1);
			XSSFCell cell2 = row2.getCell(i+1);
			String data = cell2.getStringCellValue( );
			System.out.println(data);
		}
		book1.close();
		fi.close();

}
}
