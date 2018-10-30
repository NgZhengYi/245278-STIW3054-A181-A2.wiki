### Read Excel
Maven: [Apache POI](https://mvnrepository.com/artifact/org.apache.poi/poi)  
By using Iterator to traverse through all row in Excel File
```java
Iterator<Row> rowIterator = xssfSheet.iterator();
while (rowIterator.hasNext()) {
            Row row = rowIterator.next();
}
```
Since the Excel File contains Paragraph Text and Table   
This project will be using static method by identify specific row index to read
```java
if(row.getRowNum() < 4 ) {
  // Do something 
} else if (row.getRowNum() > 154) {
  // Do something
} else {
  // Do something
}
```
When there are numeric on the column, it will be define as double   
DataFormatter will helps it to format based on your variable type
```java
DataFormatter dataFormatter = new DataFormatter();
number = dataFormatter.formatCellValue(row.getCell(0));
``` 
***

### Write Pdf
Maven: [iText](https://mvnrepository.com/artifact/com.itextpdf/itextpdf)  
Define PDF document with A4 size page and document title   
Default path will be saved in project file
```java
Document documentPDF = new Document(PageSize.A4);
PdfWriter.getInstance(documentPDF, new FileOutputStream("Chess.pdf"));
```
Setting Font for styling document   
There are several ways to style your document
```java
Font font = FontFactory.getFont(FontFactory.TIMES, 12, Font.BOLD, BaseColor.BLUE);
```
There are few methods to set Table Width and Column size   
There are absolute method and dynamic method  
In this project, we define 6 column with different percent of size and setting table width to be 100%
```java
PdfPTable pdfPTable = new PdfPTable(new float[] {10, 45, 10, 10, 5, 20});
pdfPTable.setWidthPercentage(100); // Default use 80%
pdfPTable.getDefaultCell().setUseAscender(true);
```
Printing paragraph of Text  
```java
// Print row by row
Paragraph paragraph;
for (String text : textArrayList) {
     paragraph = new Paragraph(new Phrase(text, font));
     paragraph.add(text + "\n");
     paragraph.setAlignment(Element.ALIGN_CENTER);
     document.add(paragraph);
}
```
```java
// Store in Paragraph and print at the end
Paragraph paragraph = new Paragraph();
     for (String text : textArrayList) {
     paragraph.add(text + "\n");            
}
     document.add(paragraph);
```
Printing Table using Iterator to traverse through arrayList   
Note: The table.addCell amount must equals with the table you defined in creating table column
```java
Iterator<Chess> chessIterator = chessArrayList.iterator();
        while (chessIterator.hasNext()) {
            Chess chess = chessIterator.next();
            
            pdfPTable.addCell(chess.getNo());
            pdfPTable.addCell(chess.getName());
            pdfPTable.addCell(chess.getFidelID());
            pdfPTable.addCell(chess.getFED());
            pdfPTable.addCell(chess.getRtg());
            pdfPTable.addCell(chess.getClub());
        }
```
