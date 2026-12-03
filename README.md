# dataExcel
POI-HSSF and POI-XSSF/SXSSF - Java API To Access Microsoft Excel Format Files
1. If you are reading spreadsheet data, then use the eventmodel api in either the org.apache.poi.hssf.eventusermodel package, or the org.apache.poi.xssf.eventusermodel package, depending on your file format.
2. If you're modifying spreadsheet data then use the usermodel api. You can also generate spreadsheets this way.
3. Note that the usermodel system has a higher memory footprint than the low level eventusermodel, but has the major advantage of being much simpler to work with. Also please be aware that as the new XSSF supported Excel 2007 OOXML (.xlsx) files are XML based, the memory footprint for processing them is higher than for the older HSSF supported (.xls) binary files.

HSSF and XSSF provides ways to read spreadsheets create, modify, read and write XLS spreadsheets. They provide:
- low level structures for those with special needs
- an eventmodel api for efficient read-only access
- a full usermodel api for creating, reading and modifying XLS files

*Note that excel sheet names may not exceed 31 characters and must consists of alphabets only.
You can use org.apache.poi.ss.util.WorkbookUtil#createSafeSheetName(String nameProposal)} for a safe way to create valid names, this utility replaces invalid characters with a space (' '): 
String safeName = WorkbookUtil.createSafeSheetName("[O'Brien's sales*?]"); // returns " O'Brien's sales   "
Sheet sheet3 = wb.createSheet(safeName);

In Java's Apache POI library, CreationHelper (org.apache.poi.ss.usermodel.CreationHelper) creates workbook-specific helper objects without tying your code to a specific Excel format (HSSF for .xls, XSSF for .xlsx, or SXSSF for streaming .xlsx).
You get an instance from a Workbook using workbook.getCreationHelper().

Common Uses:
• Data formatting (createDataFormat()): Creates a DataFormat instance to apply custom number or date formats to cells.
• Rich text (createRichTextString(String)): Builds RichTextString objects for formatted text inside cells.
• Hyperlinks (createHyperlink(HyperlinkType)): Creates web, email, file, or document links.
• Formula evaluation (createFormulaEvaluator()): Instantiates a FormulaEvaluator to calculate formula cell values.
• Drawing placement (createClientAnchor()): Creates a ClientAnchor to position images or shapes on a sheet.
• Cell ranges (createAreaReference(...)): Builds AreaReference objects representing cell ranges.

Files vs InputStreams
When opening a workbook, either a .xls HSSFWorkbook, or a .xlsx XSSFWorkbook, the Workbook can be loaded from either a File or an InputStream. Using a File object allows for lower memory consumption, while an InputStream requires more memory as it has to buffer the whole file.
If using WorkbookFactory, it's very easy to use one or the other:
// Use a file
Workbook wb = WorkbookFactory.create(new File("MyExcel.xls"));
// Use an InputStream, needs more memory
Workbook wb = WorkbookFactory.create(new FileInputStream("MyExcel.xlsx"));

If using HSSFWorkbook or XSSFWorkbook directly, you should generally go through POIFSFileSystem or OPCPackage, to have full control of the lifecycle (including closing the file when done):
// HSSFWorkbook, File
POIFSFileSystem fs = new POIFSFileSystem(new File("file.xls"));
HSSFWorkbook wb = new HSSFWorkbook(fs.getRoot(), true);
....
fs.close();
// HSSFWorkbook, InputStream, needs more memory
POIFSFileSystem fs = new POIFSFileSystem(myInputStream);
HSSFWorkbook wb = new HSSFWorkbook(fs.getRoot(), true);
// XSSFWorkbook, File
OPCPackage pkg = OPCPackage.open(new File("file.xlsx"));
XSSFWorkbook wb = new XSSFWorkbook(pkg);
....
pkg.close();
// XSSFWorkbook, InputStream, needs more memory
OPCPackage pkg = OPCPackage.open(myInputStream);
XSSFWorkbook wb = new XSSFWorkbook(pkg);
....
pkg.close();

