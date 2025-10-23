package GrafanaSingleCase;

import java.io.FileInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Iterator;
import java.util.List;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.testng.annotations.DataProvider;

public class Excel {

	@DataProvider(name = "DropdownData")
	public Object[][] getData() throws IOException {
	    String filePath = "./data/Input.xlsx";
	    FileInputStream fileInputStream = new FileInputStream(filePath);
	    XSSFWorkbook workbook = new XSSFWorkbook(fileInputStream);
	    XSSFSheet sheet = workbook.getSheetAt(0);

	    List<Object[]> data = new ArrayList<>();
	    Iterator<Row> rows = sheet.iterator();
	    if (rows.hasNext()) rows.next(); // Skip header row

	    while (rows.hasNext()) {
	        Row row = rows.next();
	        String[] rowData = new String[10]; // Adjusted for 10 columns

	        for (int i = 0; i < rowData.length; i++) {
	            Cell cell = row.getCell(i);
	            rowData[i] = (cell != null) ? cell.toString() : "";
	        }
	        data.add(rowData);
	    }

	    workbook.close();
	    return data.toArray(new Object[0][0]);
	}
	
}