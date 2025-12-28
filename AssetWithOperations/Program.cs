// تحميل التقرير
using FastReport;
using FastReport.Export.PdfSimple;
using FastReport.Table;
using FastReport.Utils;

using Report report = new Report();
report.Load("C:\\Programming\\Hussein Projects\\FastReport\\FastReport\\تقرير مذكرة.frx");

//report.SetParameterValue("test1", "حسين");

// الحصول على الـ TableObject حسب الاسم
TableObject? table = report.FindObject("Table1") as TableObject;
if (table == null)
    throw new Exception("لم يتم العثور على الجدول داخل التقرير");
// نريد أعمدة فاصلة لعمل فراغ خارجي صغير (تقريباً 1px) بين الخلايا: [Gap][C1][Gap][C2][Gap][C3][Gap]
// عدد الأعمدة المنطقية (بدون فواصل). حدّث إلى عدد رؤوس الأعمدة المستخدمة أدناه.
int logicalCols = 9;
// إجمالي الأعمدة مع الفواصل = logicalCols * 2 + 1
int totalCols = logicalCols * 2 + 1;
if (table.ColumnCount < totalCols)
    table.ColumnCount = totalCols;

// إعادة تهيئة الصفوف مع الإبقاء على صف الرأس فقط
//table.RowCount = 1; // صف الرأس فقط

int MapCol(int logicalCol) => logicalCol * 2 + 1; // 0->1, 1->3, 2->5

// تعيين رؤوس الأعمدة على الأعمدة المنطقية فقط
var headCountCol = MapCol(0);
var headExtraCol = MapCol(1);
var headCreatedNumberCol = MapCol(2);
var headModelCol = MapCol(3);
var headCountryCol = MapCol(4);
var headCompanyCol = MapCol(5);
var headAssetCol = MapCol(6);
var headCategoryCol = MapCol(7);
var headAssetCodeCol = MapCol(8);

//table[headIdCol, 0].Text = "ID";
//table[headNameCol, 0].Text = "الاسم";
//table[headValCol, 0].Text = "القيمة";

// عرض الفواصل (تقريب 1px). مقياس التقارير يعتمد على الإخراج، لذلك 1f غالباً يكافئ 1px تقريباً.
float gap = 1f;

// بيانات ديناميكية من الكود
var data = new[]
{
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
    new { AssetCode = "SS1330001", Category = "أراضي", Asset = "معدة للبناء", Company = "-", Country = "-", Model = "-", CreatedNumber = "BFoHFrg", Exstra = "-", Count = "-", },
};

// تعبئة الجدول مع إضافة صف فاصل نحيف قبل كل صف بيانات لعمل مسافة عمودية صغيرة (≈1px)
int rowIndex = 0;
foreach (var item in data)
{
    // صف فاصل (بدون حدود) بارتفاع صغير جداً
    table.RowCount++;
    int sepRowIndex = rowIndex;
    for (int col = 0; col < totalCols; col++)
    {
        var sepCell = table[col, sepRowIndex];
        sepCell.Text = string.Empty;
        sepCell.Border.Lines = BorderLines.None;
    }
    if (sepRowIndex != 0)
    {
        try { table.Rows[sepRowIndex].Height = gap; } catch { }
    }
    else
    {
        try { table.Rows[sepRowIndex].Height = 0f; } catch { }
    }



    rowIndex++;

    // صف البيانات
    table.RowCount++;

    int dataRowIndex = rowIndex;
    try { table.Rows[dataRowIndex].Height = 24f; } catch { }

    table[headCountCol, dataRowIndex].Text = item.Count.ToString();
    table[headExtraCol, dataRowIndex].Text = item.Exstra;
    table[headCreatedNumberCol, dataRowIndex].Text = item.CreatedNumber;
    table[headModelCol, dataRowIndex].Text = item.Model;
    table[headCountryCol, dataRowIndex].Text = item.Country;
    table[headCompanyCol, dataRowIndex].Text = item.Company;
    table[headAssetCol, dataRowIndex].Text = item.Asset;
    //table[headCategoryCol, dataRowIndex].Text = item.Category;
    //table[headAssetCodeCol, dataRowIndex].Text = item.AssetCode;

    // تنسيق الخلايا: حدود كاملة للأعمدة المنطقية فقط، والفواصل بدون حدود
    for (int col = 0; col < totalCols; col++)
    {
        bool isGap = col % 2 == 0;
        var cell = table[col, dataRowIndex];
        if (isGap)
        {
            cell.Border.Lines = BorderLines.None;
            cell.Text = string.Empty;
            if (col != 0)
            {
                //try { table.Columns[col].Width = gap; } catch { }
            }
            else
            {
                //try { table.Columns[col].Width = (float)0.5; } catch { }
            }
        }
        else
        {
            cell.Border.Lines = BorderLines.All;
            cell.HorzAlign = HorzAlign.Center;
            cell.VertAlign = VertAlign.Center;
            var p = cell.Padding;
            p.Left = 6; p.Top = 4; p.Right = 6; p.Bottom = 4;
            cell.Padding = p;
        }
    }

    rowIndex++;
}

// تجهيز التقرير
report.Prepare();

// تصدير إلى PDF
using PDFSimpleExport pdf = new PDFSimpleExport();
string outputPath = "CustomerReport2.pdf";
report.Export(pdf, outputPath);

//// فتح الملف مباشرة بعد التوليد (على ويندوز مثلاً)
//System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
//{
//    FileName = outputPath,
//    UseShellExecute = true
//});

Console.WriteLine("✅ تم توليد التقرير وفتحه بنجاح!");