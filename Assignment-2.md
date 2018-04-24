```package com.mycompany.rtpassigsnment1;```

```import java.io.BufferedReader;```
```import java.io.FileInputStream;```
```import java.io.FileNotFoundException;```
```import java.util.Iterator;```
```import java.util.List;```
```import java.io.FileOutputStream;```
```import java.io.FileReader;```
```import java.io.IOException;```

```import org.apache.poi.ss.usermodel.Cell;```
```import org.apache.poi.ss.usermodel.Row;```
```import org.apache.poi.openxml4j.opc.OPCPackage;```
```import org.apache.poi.xssf.usermodel.XSSFSheet;```
```import org.apache.poi.xssf.usermodel.XSSFWorkbook;```
```import org.apache.poi.xwpf.usermodel.IBodyElement;```
```import org.apache.poi.xwpf.usermodel.XWPFDocument;```
```import org.apache.poi.xwpf.usermodel.XWPFTable;```

```//C:\\Users\\thiviya\\Downloads\\A162-STIX3912-Practicum-StudentSupervisorList-24Mei2017.docx```
```//Iterator<IBodyElement> bodyElementIterator = xdoc.getBodyElementsIterator();```
```//List<XWPFTable> tableList =  element.getBody().getTables();```
```//for (XWPFTable table: tableList){```
```public class wordtoexcel {```

    ```private static final String FILE_NAME = "C:\\Users\\thiviya\\Desktop\\test.xlsx";```

    ```public static void main(String[] args) throws FileNotFoundException, IOException {```
        ```XSSFWorkbook workbook = new XSSFWorkbook();```
        ```XSSFSheet sheet = workbook.createSheet("Data");```
        ```int tolRow = 0;```

        ```try {```
            ```FileInputStream fis = new FileInputStream("C:\\\\Users\\\\thiviya\\\\Downloads\\\\A162-STIX3912-Practicum-StudentSupervisorList-24Mei2017.docx");```
            ```XWPFDocument xdoc = new XWPFDocument(OPCPackage.open(fis));```
            ```Iterator<IBodyElement> bodyElementIterator = xdoc.getBodyElementsIterator();```
            ```while (bodyElementIterator.hasNext()) {```
                ```IBodyElement element = bodyElementIterator.next();```

                ```if ("TABLE".equalsIgnoreCase(element.getElementType().name())) {```
                    ```List<XWPFTable> tableList = element.getBody().getTables();```
                    ```for (XWPFTable table : tableList) {```

                        ```crunchifyLog("\n========== Result ==========");```
                        ```System.out.println("* Total Number of Rows of Table:" + table.getNumberOfRows());```
                        ```tolRow = table.getNumberOfRows();```
                        ```int rowNum = 0;```
                        ```for (int i = 0; i < table.getRows().size(); i++) {```
                            ```Object[][] datatype = new Object[table.getRows().size()][table.getRow(i).getTableCells().size()];```

                            ```if (table.getRows().size() > table.getNumberOfRows()) {```
                            ```}```
                            ```Row row = sheet.createRow(rowNum++);```
                            ```int colNum = 0;```

                            ```for (int j = 0; j < table.getRow(i).getTableCells().size(); j++) {```

                                ```Cell cell = row.createCell(colNum++);```

                                ```datatype[i][j] = table.getRow(i).getCell(j).getText();```
                                ```if (datatype[i][j].equals("")) {```
                                    ```int a = i - 1;```
                                    ```cell.setCellValue((String) datatype[a][j]);```
                                ```} else {```
                                    ```cell.setCellValue((String) datatype[i][j]);```
                                ```}```
                                ```try {```
                                    ```FileOutputStream outputStream = new FileOutputStream(FILE_NAME);```
                                    ```workbook.write(outputStream);```
                                ```} catch (FileNotFoundException e) {```
                                    ```e.printStackTrace();```
                                ```} catch (IOException e) {```
                                    ```e.printStackTrace();```
                                ```}```
                            ```}```
                        ```}```
                    ```}```
                ```}```
            ```}```
        ```} catch (Exception ex) {```
        ```}```
        ```String crunchifyFile = "C:\\Users\\thiviya\\Desktop\\test.xlsx";```

        ```int crunchifyTotalWords = 0;```
        ```int crunchifyTotalLines = 0;```
        ```int crunchifyTotalCharacters = 0;```

        ```String crunchifyLine;```

        ```// Read file contents```
        ```// The try-with-resources statement is a try statement that declares one or more resources. A resource is an```
        ```// object that must be closed after the program is finished with it. The try-with-resources statement ensures```
        ```// that each resource is closed at the end of the statement.```
        ```try (BufferedReader crunchifyBuffer = new BufferedReader(new FileReader(crunchifyFile))) {```

            ```// read each line one by one```
            ```while ((crunchifyLine = crunchifyBuffer.readLine()) != null) {```
                ```crunchifyTotalLines++;```

                ```// ignore multiple white spaces```
                ```String[] myWords = crunchifyLine.replaceAll("\\s+", " ").split(" ");```

                ```for (String s : myWords) {```
                    ```crunchifyTotalCharacters += s.length();```
                ```}```

                ```crunchifyTotalWords += myWords.length;```

            ```}```
        ```} catch (IOException e) {```
            ```e.printStackTrace();```
        ```}```

        ```crunchifyLog("* Total Characters: " + crunchifyTotalCharacters);```
        ```crunchifyLog("* Total Words: " + crunchifyTotalWords);```
        ```crunchifyLog("* Toal Lines: " + crunchifyTotalLines);```

        ```int total = 0;```
        ```int min = 0;```
        ```int max = 0;```
        ```double average = 0;```
        ```int array[] = new int[]{tolRow, crunchifyTotalCharacters, crunchifyTotalWords, crunchifyTotalLines};```

        ```max = array[0];```
        ```for (int i = 1; i < array.length; i++) {```
            ```if (array[i] > max) {```
                ```max = array[i];```
            ```}```
        ```}```

        ```min = array[0];```
        ```for (int i = 1; i < array.length; i++) {```
            ```if (array[i] < min) {```
                ```min = array[i];```
            ```}```
        ```}```

        ```total = tolRow + crunchifyTotalCharacters + crunchifyTotalWords + crunchifyTotalLines;```

        ```average = total / 4;```

        ```System.out.println("Total: " + total);```
        ```System.out.println("Min: " + min);```
        ```System.out.println("Max: " + max);```
        ```System.out.println("Average: " + average);```
    ```}```

    ```private static void crunchifyLog(String string) {```
        ```System.out.println(string);```

    ```}```

```}```
