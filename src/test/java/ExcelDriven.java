import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelDriven {

    public static XSSFWorkbook wb;
    public static XSSFSheet sheet;
    public static XSSFRow row;
    public static XSSFCell cell;
    public static FileInputStream fis;

    public static void main(String[] args) throws IOException {

        String value = getCelldata(2, 2);
        System.out.println("Old value: " + value);

        String value1 = getCelldata(1, 2);
        System.out.println("Another value: " + value1);

        String newValue = setCelldata("automation", 2, 2);
        System.out.println("New value written: " + newValue);
    }

    public static String getCelldata(int rownum, int col) throws IOException {

        fis = new FileInputStream("D:\\data.xlsx");
        wb = new XSSFWorkbook(fis);
        sheet = wb.getSheet("script");

        row = sheet.getRow(rownum);
        cell = row.getCell(col);

        return cell.getStringCellValue();
    }

    public static String setCelldata(String text, int rownum, int col) throws IOException {

        fis = new FileInputStream("D:\\data.xlsx");
        wb = new XSSFWorkbook(fis);
        sheet = wb.getSheet("script");

        row = sheet.getRow(rownum);
        cell = row.getCell(col);

        cell.setCellValue(text);

        FileOutputStream fos = new FileOutputStream("D:\\data.xlsx");
        wb.write(fos);
        fos.close();
        wb.close();

        return text;
    }
}
