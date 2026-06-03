using Microsoft.Office.Interop.Word;

namespace DocToPdfCLI;

internal class Program
{
	private static void Main(string[] args)
	{
		if (args.Length == 0 || !File.Exists(args[0]))
		{
			return;
		}

		string sourcePath = Path.GetFullPath(args[0]);
		string targetPath = Path.ChangeExtension(sourcePath, ".pdf");
		string fileName = Path.GetFileName(sourcePath);

		// 默认模式为 mid (标准质量)
		string inputMode = args.Length > 1 ? args[1].ToLower() : "mid";

		// ==========================================
		// 解析模式逻辑 (分离 "质量" 和 "批注" 状态)
		// ==========================================
		bool hasMarkup = inputMode.EndsWith("_markup");
		string qualityMode = inputMode.Replace("_markup", "");

		// ==========================================
		// 1. 打印初始化信息
		// ==========================================
		Console.ForegroundColor = ConsoleColor.Cyan;
		Console.WriteLine("=========================================");
		Console.WriteLine($"[Stage 1/3] Task Initialization");
		Console.WriteLine($"Source File     : {fileName}");
		Console.WriteLine($"Quality Tier    : {qualityMode.ToUpper()}");
		Console.WriteLine($"Include Markup  : {(hasMarkup ? "YES" : "NO")}");
		Console.WriteLine("=========================================\n");
		Console.ResetColor();

		// 基础参数变量
		WdExportOptimizeFor optimizeFor = WdExportOptimizeFor.wdExportOptimizeForPrint;
		WdExportCreateBookmarks bookmarks = WdExportCreateBookmarks.wdExportCreateHeadingBookmarks;
		WdExportItem item = hasMarkup ? WdExportItem.wdExportDocumentWithMarkup : WdExportItem.wdExportDocumentContent;
		bool useISO19005_1 = false;

		// 根据质量等级配置核心参数
		switch (qualityMode)
		{
			case "high":
				optimizeFor = WdExportOptimizeFor.wdExportOptimizeForPrint;
				bookmarks = WdExportCreateBookmarks.wdExportCreateHeadingBookmarks;
				useISO19005_1 = true; // 开启 PDF/A 标准，强制嵌入所有字体
				break;
			case "mid":
				optimizeFor = WdExportOptimizeFor.wdExportOptimizeForPrint;
				bookmarks = WdExportCreateBookmarks.wdExportCreateHeadingBookmarks;
				useISO19005_1 = false; // 标准高质量，文件体积适中
				break;
			case "low":
				optimizeFor = WdExportOptimizeFor.wdExportOptimizeForOnScreen;
				bookmarks = WdExportCreateBookmarks.wdExportCreateNoBookmarks; // 低质量不生成书签
				useISO19005_1 = false;
				break;
			default:
				Console.WriteLine("Warning: Unknown mode, defaulting to MID quality.");
				break;
		}

		Application? wordApp = null;
		Document? doc = null;

		try
		{
			// ==========================================
			// 2. 调用 Word COM 组件进行转换
			// ==========================================
			Console.WriteLine("[Stage 2/3] Starting background Word engine...");
			wordApp = new Application { Visible = false };

			Console.WriteLine("            Loading document...");
			doc = wordApp.Documents.Open(FileName: sourcePath, ReadOnly: true);

			Console.WriteLine("            Rendering PDF and exporting format (please wait)...");
			doc.ExportAsFixedFormat(
				OutputFileName: targetPath,
				ExportFormat: WdExportFormat.wdExportFormatPDF,
				OpenAfterExport: false,
				OptimizeFor: optimizeFor,
				Range: WdExportRange.wdExportAllDocument,
				From: 1,
				To: 1,
				Item: item,
				IncludeDocProps: true,
				KeepIRM: true,
				CreateBookmarks: bookmarks,
				DocStructureTags: true,
				BitmapMissingFonts: true,
				UseISO19005_1: useISO19005_1
			);

			// ==========================================
			// 3. 成功结果
			// ==========================================
			Console.ForegroundColor = ConsoleColor.Green;
			Console.WriteLine("\n[Stage 3/3] ✅ Conversion successful!");
			Console.ResetColor();
		}
		catch (Exception ex)
		{
			// ==========================================
			// 3. 失败结果（拦截并暂停）
			// ==========================================
			Console.ForegroundColor = ConsoleColor.Red;
			Console.WriteLine($"\n❌ Critical error occurred during conversion:");
			Console.WriteLine($"Error Details: {ex.Message}");
			Console.ResetColor();

			Console.WriteLine("\nPlease investigate the error above (e.g., is a PDF with the same name currently open or locked?).");
			Console.WriteLine("Press any key to exit this window...");
			Console.ReadKey();
		}
		finally
		{
			doc?.Close(SaveChanges: WdSaveOptions.wdDoNotSaveChanges);
			wordApp?.Quit();
		}
	}
}