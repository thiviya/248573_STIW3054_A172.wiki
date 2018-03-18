package com.mycompany.rtpassigsnment1;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.util.Iterator;
import java.util.List;
import java.io.FileOutputStream;
import java.io.IOException;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;



import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFTable;

//C:\\Users\\thiviya\\Downloads\\A162-STIX3912-Practicum-StudentSupervisorList-24Mei2017.docx
//Iterator<IBodyElement> bodyElementIterator = xdoc.getBodyElementsIterator();
//List<XWPFTable> tableList =  element.getBody().getTables();
	     //for (XWPFTable table: tableList){

public class wordtoexcel {
    private static final String FILE_NAME = "C:\\Users\\thiviya\\Desktop\\test.xlsx";
    public static void main(String[] args) {
        XSSFWorkbook workbook = new XSSFWorkbook();
        XSSFSheet sheet = workbook.createSheet("Data");
        
		try {
			FileInputStream fis = new FileInputStream("C:\\\\Users\\\\thiviya\\\\Downloads\\\\A162-STIX3912-Practicum-StudentSupervisorList-24Mei2017.docx");
			XWPFDocument xdoc = new XWPFDocument(OPCPackage.open(fis));
			Iterator <IBodyElement>bodyElementIterator = xdoc.getBodyElementsIterator();
			while (bodyElementIterator.hasNext()) {
				IBodyElement element = bodyElementIterator.next();

				if ("TABLE".equalsIgnoreCase(element.getElementType().name())) {
					List <XWPFTable>tableList = element.getBody().getTables();
					for (XWPFTable table : tableList) {
                                            
						System.out.println("Total Number of Rows of Table:" + table.getNumberOfRows());
                                                int rowNum = 0;
						for (int i = 0; i < table.getRows().size(); i++) {
                                                    Object[][] datatype = new Object[table.getRows().size()][table.getRow(i).getTableCells().size()];
                                                    
                                                    if (table.getRows().size()> table.getNumberOfRows()){
                                                                }
                                                    Row row = sheet.createRow(rowNum++);
                                                    int colNum = 0;
                                                            
							for (int j = 0; j < table.getRow(i).getTableCells().size(); j++) {
                                                            
                                                                    Cell cell = row.createCell(colNum++);
                                                                    
                                                            datatype[i][j]= table.getRow(i).getCell(j).getText();
                                                            if (datatype[i][j].equals("")){
                                                                int a=i-1;
                                                                cell.setCellValue((String)datatype[a][j]);
                                                            }

                                                                
                                                            else{
                                                                        cell.setCellValue((String) datatype[i][j]);
                                                            }
                                                                        try {
                                                                            FileOutputStream outputStream = new FileOutputStream(FILE_NAME);
                                                                            workbook.write(outputStream);
                                                                        } catch (FileNotFoundException e) {
                                                                            e.printStackTrace();
                                                                        } catch (IOException e) {
                                                                            e.printStackTrace();
                                                                        }
                                                                   
                                                                }
                                                            }      
							}
						}
                                                System.out.println("Done");
                                        }
				}catch (Exception ex) {
			ex.printStackTrace();
			}
                } 
}
