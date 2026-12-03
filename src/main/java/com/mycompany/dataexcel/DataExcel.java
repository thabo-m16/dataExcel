/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 */

package com.mycompany.dataexcel;
import java.io.FileOutputStream;
import java.io.IOException;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import java.io.OutputStream;
public class DataExcel {
//POI-HSSF and POI-XSSF/SXSSF - Java API To Access Microsoft Excel Format Files
    
    public static void main(String[] args) throws IOException {
        Workbook book = new  XSSFWorkbook();
        Sheet sheet = book.createSheet("Employees");
        
        // Create a row and put some cells in it. Rows are 0 based.
        Row row = sheet.createRow(0);
        Cell cell = row.createCell(0);
        
        cell.setCellValue("Thabo");
        row.createCell(1).setCellValue("Mfundo");
        row.createCell(2).setCellValue("Tshepo");
        row.createCell(3).setCellValue("Miya");
        row.createCell(4).setCellValue("Sphiwe");
        
        // Write the output to a file
        try(OutputStream file = new FileOutputStream("Employees.xls")){
            book.write(file);
        }
        
        book.close();
    }
}
