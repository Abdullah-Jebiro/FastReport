//// تحميل التقرير
//using FastReport;
//using FastReport.Export.PdfSimple;
//using FastReport.Table;
//using FastReport.Utils;

//using Report report = new Report();
//report.Load("C:\\Programming\\Hussein Projects\\FastReport\\Report Files\\تقرير أصل.frx");

////report.SetParameterValue("Name", "حسين");



//// تجهيز التقرير
//report.Prepare();

//// تصدير إلى PDF
//using PDFSimpleExport pdf = new PDFSimpleExport();
//string outputPath = "CustomerReport2.pdf";
//report.Export(pdf, outputPath);


//Console.WriteLine("✅ تم توليد التقرير وفتحه بنجاح!");