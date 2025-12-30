import java.io.FileInputStream;
import java.io.IOException;
import java.util.Iterator;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class practice {

	public static void main(String[] args) throws IOException {
		
		FileInputStream fis = new FileInputStream("C://Users//Samskruthi//OneDrive//Documents//DemoData.xlsx");
		
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		
		int count = wb.getNumberOfSheets();
		
		for(int i=0; i<count; i++) {
		
			if(wb.getSheetName(i).equalsIgnoreCase("testdata")) {
				
				XSSFSheet sheet = wb.getSheetAt(i);
				
				Iterator<Row> rows = sheet.iterator();
				Row firstRow = rows.next();
				
				
				Iterator<Cell> cells = firstRow.cellIterator();
				
				int k=0;
				int column=0;
				
				while(cells.hasNext()) {
					
					Cell value = cells.next();				
					if(value.getStringCellValue().equalsIgnoreCase("TestCases")) {
						
						column=k;
						
					}
					
					k++;
				}
				
				System.out.println(column);
				
				while(rows.hasNext()) {
					
				Row r = rows.next();
				
				if(r.getCell(column).getStringCellValue().equalsIgnoreCase("purchase")) {
					
					Iterator<Cell> cv = r.cellIterator();
					
					while(cv.hasNext()) {
						
						System.out.println(cv.next().getStringCellValue());
						
					}
				}
				
				
				
				}
			}
			
			
		}

	}

}
