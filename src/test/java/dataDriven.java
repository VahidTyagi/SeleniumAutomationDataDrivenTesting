
import java.io.FileInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Iterator;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class dataDriven {

    public static void main(String[] args) throws IOException {
    	
    	ArrayList<String> arr = new ArrayList<String>();

        FileInputStream fis = new FileInputStream(
                "C://Users//vahid.tyagi-ns//Desktop//My_Personal_Learinng//DummyData.xlsx");

        XSSFWorkbook workbook = new XSSFWorkbook(fis);

        int sheets = workbook.getNumberOfSheets();

        for (int i = 0; i < sheets; i++) {

            if (workbook.getSheetName(i).equalsIgnoreCase("testdata")) {

                XSSFSheet sheet = workbook.getSheetAt(i);

                Iterator<Row> rows = sheet.iterator();

                Row firstrow = rows.next();
                Iterator<Cell> ce = firstrow.cellIterator();

                int k = 0, column = -1;

                while (ce.hasNext()) {
                    Cell value = ce.next();
                    if (value.toString().trim().equalsIgnoreCase("TestCases")) {
                        column = k;
                    }
                    k++;
                }

                System.out.println("Column index: " + column);

                if (column == -1) {
                    System.out.println("ERROR: TestCases column NOT FOUND!");
                    return;
                }

                while (rows.hasNext()) {

                    Row r = rows.next();

                    Cell c = r.getCell(column);
                    if (c == null) continue;

                    String cellValue = c.toString().trim();

                    if (cellValue.equalsIgnoreCase("Purchase")) {

                        Iterator<Cell> cv = r.cellIterator();
                        while (cv.hasNext()) {
                            arr.add(cv.next().getStringCellValue());
                            
                        }
                    }
                }
            }
        }

       // workbook.close();
    }
}
















/*


import java.io.FileInputStream;
import java.io.IOException;
import java.util.Iterator;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;



public class dataDriven {

	public static void main(String[] args) throws IOException {

		//fileinputStream argument 
		FileInputStream fis = new FileInputStream("C://Users//vahid.tyagi-ns//Desktop//My_Personal_Learinng//DummyData.xlsx");		
		XSSFWorkbook workbook = new XSSFWorkbook(fis);
		
		int sheets = workbook.getNumberOfSheets();
		
		for(int i=0;i<sheets;i++) {
			if(workbook.getSheetName(i).equalsIgnoreCase("testdata")) {
				
			XSSFSheet sheet = workbook.getSheetAt(i);
			
			Iterator<Row> rows = sheet.iterator(); // sheet is collection of rows
			Row firstrow = rows.next();
			Iterator<Cell> ce = firstrow.cellIterator(); // row is collection of cell
			
			int k=0;
			int column=0;
			//ce.next();
			while(ce.hasNext())
			{
				Cell value= ce.next();
				if(value.getStringCellValue().equalsIgnoreCase("TestCases")) {
					//desired column
					column=k;
					
				}
				
				k++;
			}
			System.out.println(column);
			
			
			
			
			}
			
		}
		
		
		

	}

}

*/