import java.awt.Color;
import java.io.BufferedReader;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.FileReader;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.List;
import java.util.Properties;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.stream.Stream;

import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;



public class StatementParser {
	public static void main(String[] args) {
		try {
			Properties prop=new Properties();
			prop.load(new FileInputStream("application.properties"));
			String filepath=System.getProperty("user.dir")+"\\"+prop.getProperty("statementFile");
			BufferedReader br=new BufferedReader(new FileReader(filepath));
			String line;
			List<Ledger> allLedger=new ArrayList<Ledger>();
			boolean stope=true;
			line=br.readLine();
			while(stope) {
				if(line==null) {
					break;
				}
//				System.out.println(line);
				if(line.length()>9) {
					String dateval=line.substring(0,8);
					if(isDateStringValid(dateval,DateTimeFormatter.ofPattern("dd-MM-yy"))) {
//						System.out.println(line);
						Ledger curr=new Ledger();
						curr.date=line.substring(0, 8);
						curr.name=line.substring(9,24).trim();
						String withd=line.substring(36,49);
						String dep=line.substring(50,65);
						String bal=line.substring(66,80).trim();
						curr.balance=bal;
						if(withd.trim().length()==0 && dep.trim().length()!=0) {
							curr.transactionType=TransactionType.DEPOSIT;
							curr.amount=dep.trim();
							
						}
						else if(dep.trim().length()==0 && withd.trim().length()!=0) {
							curr.transactionType=TransactionType.WITHDRAWL;
							curr.amount=withd.trim();
						}	
						else {
							line=br.readLine();
							continue;
						}
						line=br.readLine();
						int cnt=1;
						while(line!=null && cnt<3 && !line.contains("------------")) {
							if(line.trim().length()>11) {
								dateval=line.substring(0,8);
								if(!isDateStringValid(dateval,DateTimeFormatter.ofPattern("dd-MM-yy"))) {
									curr.name+=" "+line.substring(9,Math.min(line.length(), 57)).trim();
								}
								else {
									break;
								}
							}
							line=br.readLine();
							cnt++;
						}
						allLedger.add(curr);
						
						if(line==null) {
							stope=false;
						}
					}
					else {
						line=br.readLine();
					}
					
				}
				else {
					line=br.readLine();
				}
			}
			
			
			allLedger.stream().filter(x->{
				return x.transactionType==TransactionType.DEPOSIT;
			}).forEach(System.out::println);
			
			
			System.out.println();System.out.println();System.out.println();System.out.println();System.out.println();
			allLedger.stream().filter(x->{
				return x.transactionType==TransactionType.WITHDRAWL;
			}).forEach(System.out::println);
			
			
			
			try (XSSFWorkbook wb=new XSSFWorkbook()){
				CellStyle headingstyle = wb.createCellStyle();
				headingstyle.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
				headingstyle.setFillPattern(FillPatternType.SOLID_FOREGROUND); 
				Font headingFont=wb.createFont();
				headingFont.setBold(true);
				headingFont.setColor(IndexedColors.WHITE.getIndex());
				headingstyle.setFont(headingFont);
				Sheet depositSheet=wb.createSheet("Deposits");
				Row headings=depositSheet.createRow(0);
				createHeadings(headings,headingstyle,true);
				insertData(allLedger.stream().filter(x->x.transactionType==TransactionType.DEPOSIT), depositSheet);
				depositSheet.autoSizeColumn(0);
				depositSheet.autoSizeColumn(1);
				depositSheet.autoSizeColumn(2);
				depositSheet.autoSizeColumn(3);
				
				Sheet withdrawl=wb.createSheet("Withdrawl");
				headings=withdrawl.createRow(0);
				createHeadings(headings,headingstyle,false);
				insertData(allLedger.stream().filter(x->x.transactionType==TransactionType.WITHDRAWL), withdrawl);
				withdrawl.autoSizeColumn(0);
				withdrawl.autoSizeColumn(1);
				withdrawl.autoSizeColumn(2);
				withdrawl.autoSizeColumn(3);
				
				
				try (FileOutputStream fos=new FileOutputStream("processedStatements.xlsx")){
					wb.write(fos);
				}
			}
		}
		catch (Exception e) {
			e.printStackTrace();
		}
	}
	
	public static void createHeadings(Row headings,CellStyle style,boolean deposit) {
		headings.createCell(0).setCellValue("Date");
		headings.getCell(0).setCellStyle(style);
		headings.createCell(1).setCellValue("Name");
		headings.getCell(1).setCellStyle(style);
		if(deposit) {
			headings.createCell(2).setCellValue("Deposit Amount");
		}
		else {
			headings.createCell(2).setCellValue("Withdrawl Amount");
		}
		headings.getCell(2).setCellStyle(style);
		headings.createCell(3).setCellValue("Balance Amount");
		headings.getCell(3).setCellStyle(style);
	}
	
	public static void insertData(Stream<Ledger> accounts,Sheet worksheet) {
		AtomicInteger c=new AtomicInteger(1);
		accounts.forEach(l->{
				Row r=worksheet.createRow(c.get());
				r.createCell(0).setCellValue(l.date);
				r.createCell(1).setCellValue(l.name);
				r.createCell(2).setCellValue(l.amount);
				r.createCell(3).setCellValue(l.balance);
				c.incrementAndGet();
			}
		);
	}
	public static boolean isDateStringValid(String dateStr, DateTimeFormatter pattern) {
        try {
        	LocalDate date = LocalDate.parse(dateStr, pattern);
            return true;
        } catch (Exception e) {
            return false;
        }
    }
}


class Ledger{
	String date;
	String name;
	TransactionType transactionType;
	String amount;
	String balance;
	@Override
	public String toString() {
		return "Ledger [date=" + date + ", name=" + name + ", transactionType=" + transactionType + ", amount=" + amount
				+ "]";
	}
	
	
}

enum TransactionType{
	DEPOSIT,WITHDRAWL
}
