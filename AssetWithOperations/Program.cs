// تحميل التقرير
using FastReport;
using FastReport.Export.PdfSimple;
using FastReport.Table;
using FastReport.Utils;
using System;
using System.Linq;

using Report report = new Report();
report.Load("C:\\Programming\\Hussein Projects\\FastReport\\FastReport\\تقرير مذكرة.frx");

// تعيين قيم المتغيرات المضافة في ملف التقرير
string reportNumber = "MN-2025-001";
string reportTitle = "مذكرة أصول";
string approverName = "مدير الشؤون المالية";

report.SetParameterValue("ReportNumber", reportNumber);
report.SetParameterValue("ReportTitle", reportTitle);
report.SetParameterValue("ApproverName", approverName);

// الحصول على الـ TableObject حسب الاسم
TableObject? table = report.FindObject("Table1") as TableObject;
if (table == null)
    throw new Exception("لم يتم العثور على الجدول داخل التقرير");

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

// ضبط عناوين الأعمدة (الصف 0)
try
{
    table[headCountCol, 0].Text = "العدد";
    table[headExtraCol, 0].Text = "ملاحظات";
    table[headCreatedNumberCol, 0].Text = "رقم المذكرة";
    table[headModelCol, 0].Text = "الموديل";
    table[headCountryCol, 0].Text = "الدولة";
    table[headCompanyCol, 0].Text = "الشركة";
    table[headAssetCol, 0].Text = "الأصل";
    table[headCategoryCol, 0].Text = "الفئة";
    table[headAssetCodeCol, 0].Text = "كود الأصل";

    for (int c = 0; c < totalCols; c++)
    {
        if (c % 2 == 1)
        {
            var hc = table[c, 0];
            hc.HorzAlign = HorzAlign.Center;
            hc.VertAlign = VertAlign.Center;
            var hp = hc.Padding;
            hp.Left = 8; hp.Top = 6; hp.Right = 8; hp.Bottom = 6;
            hc.Padding = hp;
        }
    }
}
catch { }

// عرض الفواصل (تقريب 1px). مقياس التقارير يعتمد على الإخراج، لذلك 1f غالباً يكافئ 1px تقريباً.
float gap = 1f;

// بيانات ديناميكية من الكود (عينة مكوّنة برمجياً)
var data = Enumerable.Range(1, 30)
    .Select(i => new
    {
        AssetCode = $"SS133{i:D4}",
        Category = "أراضي",
        Asset = "معدة للبناء",
        Company = "-",
        Country = "-",
        Model = "-",
        CreatedNumber = "BFoHFrg",
        Exstra = "-",
        Count = 1,
        Value = 1500m
    })
    .ToArray();

// حساب المجاميع المطلوبة وتمريرها كمعاملات للتقرير
int sumQuantity = data.Sum(d => d.Count);
decimal totalAssetValue = data.Sum(d => d.Value);
string subsidiary = "الجهة الفرعية - فرع النموذج";
string entity = "الجهة الرئيسية";
DateTime reportDate = DateTime.Now;
string warehouseBranch = "مستودع المدينة";

report.SetParameterValue("SumQuantity", sumQuantity);
report.SetParameterValue("TotalAssetValue", totalAssetValue);
report.SetParameterValue("Subsidiary", subsidiary);
report.SetParameterValue("Entity", entity);
report.SetParameterValue("ReportDate", reportDate);
report.SetParameterValue("WarehouseBranch", warehouseBranch);
string reportTime = DateTime.Now.ToString("HH:mm:ss");
report.SetParameterValue("ReportTime", reportTime);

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
    try { table.Rows[dataRowIndex].Height = 28f; } catch { }

    table[headCountCol, dataRowIndex].Text = item.Count.ToString();
    table[headExtraCol, dataRowIndex].Text = item.Exstra;
    table[headCreatedNumberCol, dataRowIndex].Text = item.CreatedNumber;
    table[headModelCol, dataRowIndex].Text = item.Model;
    table[headCountryCol, dataRowIndex].Text = item.Country;
    table[headCompanyCol, dataRowIndex].Text = item.Company;
    table[headAssetCol, dataRowIndex].Text = item.Asset;
    table[headCategoryCol, dataRowIndex].Text = item.Category;
    table[headAssetCodeCol, dataRowIndex].Text = item.AssetCode;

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
                try { table.Columns[col].Width = gap; } catch { }
            }
            else
            {
                try { table.Columns[col].Width = (float)0.5; } catch { }
            }
        }
        else
        {
            cell.Border.Lines = BorderLines.All;
            cell.HorzAlign = HorzAlign.Center;
            cell.VertAlign = VertAlign.Center;
            var p = cell.Padding;
            p.Left = 8; p.Top = 6; p.Right = 8; p.Bottom = 6;
            cell.Padding = p;
        }
    }

    rowIndex++;
}

// تجهيز التقرير
report.Prepare();

// تصدير إلى PDF
using PDFSimpleExport pdf = new PDFSimpleExport();
string outputPath = "Report.pdf";
report.Export(pdf, outputPath);

//// فتح الملف مباشرة بعد التوليد (على ويندوز مثلاً)
//System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
//{
//    FileName = outputPath,
//    UseShellExecute = true
//});

Console.WriteLine("✅ تم توليد التقرير وفتحه بنجاح!");