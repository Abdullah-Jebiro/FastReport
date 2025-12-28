// تحميل التقرير (فاضي أو فيه Matrix)
using FastReport;
using FastReport.Export.PdfSimple;
using FastReport.Matrix;
using FastReport.Table;
using FastReport.Utils;
using System.Data;
using System.Reflection;


Report report = new Report();
report.Load("C:\\Projects\\dotnet\\FastReport\\FastReport\\Untitled.frx");

// إنشاء DataTable وقت التشغيل
DataTable dt = new DataTable("DynamicTable");
dt.Columns.Add("Category", typeof(string));
dt.Columns.Add("Product", typeof(string));
dt.Columns.Add("Sales", typeof(decimal));

dt.Rows.Add("Electronics", "Phone", 500);
dt.Rows.Add("Electronics", "Phone", 500);
dt.Rows.Add("Electronics", "Phone", 500);
dt.Rows.Add("Electronics", "Laptop",  1200);
dt.Rows.Add("Electronics", "Laptop",  1200);
dt.Rows.Add("Electronics", "Laptop",  1200);
dt.Rows.Add("Clothes", "Shirt",  35);
dt.Rows.Add("Clothes", "Jeans",  80);
dt.Rows.Add("Clothes", "Jeans",  50);
dt.Rows.Add("Clothes", "Jeans",  50);
dt.Rows.Add("Clothes", "Jeans",  50);

// تمرير البيانات للتقرير
report.RegisterData(dt, "DynamicTable");
report.GetDataSource("DynamicTable").Enabled = true;


MatrixObject? matrix = report.FindObject("Matrix1") as MatrixObject;
if (matrix == null)
    throw new Exception("لم يتم العثور على المصفوفة داخل التقرير");

// create two column descriptors
MatrixHeaderDescriptor column = new MatrixHeaderDescriptor("[DynamicTable.Category]");
matrix.Data.Columns.Add(column);
//column = new MatrixHeaderDescriptor("[DynamicTable.Product2]");
//matrix.Data.Columns.Add(column);

// create one row descriptor
MatrixHeaderDescriptor row = new MatrixHeaderDescriptor("[DynamicTable.Product]");
matrix.Data.Rows.Add(row);

// create one data cell
MatrixCellDescriptor cell = new MatrixCellDescriptor("[DynamicTable.Sales]", MatrixAggregateFunction.Sum);
matrix.Data.Cells.Add(cell);

// connect matrix to a datasource
matrix.DataSource = report.GetDataSource("DynamicTable");

// create the matrix template
matrix.BuildTemplate();

// change the style
matrix.Style = "Green";

// change the column and row total's text to "Grand Total"
matrix.Data.Columns[0].TemplateTotalCell.Text = "Total";
matrix.Data.Rows[0].TemplateTotalCell.Text = "Total";



// عرض التقرير
report.Prepare();
using PDFSimpleExport pdf = new PDFSimpleExport();
string outputPath = "Report.pdf";
report.Export(pdf, outputPath);