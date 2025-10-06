import java.io.FileInputStream;
import java.io.IOException;
import java.util.Iterator;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class DataDriving {

	public static void main(String[] args) throws IOException {
		// TODO Auto-generated method stub
		FileInputStream file=new FileInputStream("C://Users//susha//OneDrive//Desktop//Selenium//Datadriven.xlsx");
		XSSFWorkbook workbook=new XSSFWorkbook(file);
	   int totalsheet= workbook.getNumberOfSheets();
	   for(int i=0;i<totalsheet;i++)
	   {
		   if(workbook.getSheetName(i).equalsIgnoreCase("Test data"))
		   {
			   XSSFSheet sheet=workbook.getSheetAt(i); // this sheet has acess to all the rows
			   //Identify Testcase column by scanning the Entire first row
			   Iterator<Row>rows=sheet.iterator();  //sheet is collection of rows
			   Row firstrow= rows.next();
			   Iterator<Cell>ce=firstrow.cellIterator(); //row is collection of cells
			   int j=0;
			   int column = 0;
			   while(ce.hasNext())
			   {
				   Cell value=ce.next();
				   if(value.getStringCellValue().equalsIgnoreCase("Testcase"))
				   {
					   //desired column
					   column=j;
				   }
				   
				   j++;
			   }
			   System.out.println(column);
			   //once column is identified then scan entire column to identify the required cell e.g... Registration
			   while(rows.hasNext())
			   {
				   
				   Row r=rows.next();
				   if(r.getCell(column).getStringCellValue().equalsIgnoreCase("Registration"))
				   {
					   // after grabbing Registration row pull all the data from that row and feed into the test
					   Iterator<Cell>cv=r.cellIterator();
					   while(cv.hasNext())
					   {
						   System.out.println(cv.next().getStringCellValue());
					   }
				   }
				   
			   }
			   
			   
			   
		
		   }
		   
	   }
	   
	   

	}

}
