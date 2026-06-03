using Microsoft.Office.Interop.Word;
using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;

namespace DocToPdfCLI;

internal class Program
{
	private static void Main(string[] args)
	{
		// ==================== 系统诊断信息 ====================
		Console.ForegroundColor = ConsoleColor.DarkCyan;
		Console.WriteLine($"╔════════════════════════════════════════════╗");
		Console.WriteLine($"║           DocToPdfCLI - System Info        ║");
		Console.WriteLine($"╠════════════════════════════════════════════╣");
		Console.WriteLine($"║ Process Bit        : {(Environment.Is64BitProcess ? "64-bit" : "32-bit"),-20} ║");
		Console.WriteLine($"║ OS Bit             : {(Environment.Is64BitOperatingSystem ? "64-bit" : "32-bit"),-20} ║");
		Console.WriteLine($"║ OS Version         : {Environment.OSVersion.VersionString,-20} ║");
		Console.WriteLine($"║ .NET Runtime       : {Environment.Version,-20} ║");
		Console.WriteLine($"║ CLR Version        : {RuntimeEnvironment.GetSystemVersion(),-20} ║");
		Console.WriteLine($"╚════════════════════════════════════════════╝");
		Console.ResetColor();
		Console.WriteLine();

		if (args.Length == 0)
		{
			return;
		}

		string inputPath = Path.GetFullPath(args[0]);
		string inputMode = args.Length > 1 ? args[1].ToLower() : "mid";

		// 如果既不是文件也不是文件夹，直接退出
		bool isFile = File.Exists(inputPath);
		bool isDirectory = Directory.Exists(inputPath);
		if (!isFile && !isDirectory)
		{
			return;
		}

		bool hasMarkup = inputMode.EndsWith("_markup");
		string qualityMode = inputMode.Replace("_markup", "");

		Console.ForegroundColor = ConsoleColor.Cyan;
		Console.WriteLine("=========================================");
		Console.WriteLine($"[Stage 1/3] Task Initialization");
		Console.WriteLine($"Target Name     : {Path.GetFileName(inputPath)} {(isDirectory ? "(Folder)" : "(File)")}");
		Console.WriteLine($"Target Path     : {inputPath}");
		Console.WriteLine($"Quality Tier    : {qualityMode.ToUpper()}");
		Console.WriteLine($"Include Markup  : {(hasMarkup ? "YES" : "NO")}");
		Console.WriteLine("=========================================\n");
		Console.ResetColor();

		// 基础参数变量
		WdExportOptimizeFor optimizeFor = WdExportOptimizeFor.wdExportOptimizeForPrint;
		WdExportCreateBookmarks bookmarks = WdExportCreateBookmarks.wdExportCreateHeadingBookmarks;
		WdExportItem item = hasMarkup ? WdExportItem.wdExportDocumentWithMarkup : WdExportItem.wdExportDocumentContent;
		bool useISO19005_1 = false;

		switch (qualityMode)
		{
			case "high":
				optimizeFor = WdExportOptimizeFor.wdExportOptimizeForPrint;
				bookmarks = WdExportCreateBookmarks.wdExportCreateHeadingBookmarks;
				useISO19005_1 = true;
				break;
			case "mid":
				optimizeFor = WdExportOptimizeFor.wdExportOptimizeForPrint;
				bookmarks = WdExportCreateBookmarks.wdExportCreateHeadingBookmarks;
				useISO19005_1 = false;
				break;
			case "low":
				optimizeFor = WdExportOptimizeFor.wdExportOptimizeForOnScreen;
				bookmarks = WdExportCreateBookmarks.wdExportCreateNoBookmarks;
				useISO19005_1 = false;
				break;
			default:
				Console.WriteLine("Warning: Unknown mode, defaulting to MID quality.");
				break;
		}

		Application? wordApp = null;
		int successCount = 0;
		int errorCount = 0;

		try
		{
			Console.WriteLine("[Stage 2/3] Starting background Word engine...");
			// 只启动一次 Word 引擎，极大提升文件夹批量处理效率
			wordApp = new Application { Visible = false };
			Console.WriteLine("            Engine ready.\n");

			if (isFile)
			{
				bool success = ProcessSingleDocument(wordApp, inputPath, optimizeFor, bookmarks, item, useISO19005_1);
				if (success)
				{
					successCount++;
				}
				else
				{
					errorCount++;
				}
			}
			else if (isDirectory)
			{
				// 获取该文件夹下所有的 .doc 和 .docx 文件 (仅限顶层目录，防止误转整个硬盘)
				string[] files = Directory.GetFiles(inputPath, "*.*", SearchOption.TopDirectoryOnly)
					.Where(f => f.EndsWith(".doc", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
					.ToArray();

				Console.WriteLine($"[INFO] Found {files.Length} Word document(s) in folder.");

				foreach (string file in files)
				{
					bool success = ProcessSingleDocument(wordApp, file, optimizeFor, bookmarks, item, useISO19005_1);
					if (success)
					{
						successCount++;
					}
					else
					{
						errorCount++;
					}
				}
			}

			// ==========================================
			// 3. 最终结果汇总
			// ==========================================
			Console.WriteLine("\n=========================================");
			if (errorCount == 0 && successCount > 0)
			{
				Console.ForegroundColor = ConsoleColor.Green;
				Console.WriteLine($"[Stage 3/3] ✅ All {successCount} task(s) completed successfully!");
				Console.ResetColor();
				// 成功则延迟2秒自动关闭，让人能看一眼结果
				Thread.Sleep(2000);
			}
			else
			{
				Console.ForegroundColor = ConsoleColor.Red;
				Console.WriteLine($"[Stage 3/3] ⚠️ Finished with errors. Success: {successCount}, Failed: {errorCount}");
				Console.ResetColor();
				Console.WriteLine("\nPlease review the logs above.");
				Console.WriteLine("Press any key to exit...");
				Console.ReadKey();
			}
		}
		catch (Exception ex)
		{
			Console.ForegroundColor = ConsoleColor.Red;
			Console.WriteLine($"\n❌ Critical Engine Error: {ex.Message}");
			Console.ResetColor();
			Console.WriteLine("Press any key to exit...");
			Console.ReadKey();
		}
		finally
		{
			wordApp?.Quit();
		}
	}

	/// <summary>
	/// 处理单个文档的转换逻辑
	/// </summary>
	private static bool ProcessSingleDocument(
		Application wordApp,
		string sourcePath,
		WdExportOptimizeFor optimizeFor,
		WdExportCreateBookmarks bookmarks,
		WdExportItem item,
		bool useISO19005_1)
	{
		string fileName = Path.GetFileName(sourcePath);
		string targetPath = Path.ChangeExtension(sourcePath, ".pdf");

		// 核心需求：判断是新建还是覆盖
		bool isReplace = File.Exists(targetPath);
		string statusTag = isReplace ? "[REPLACE]" : "[NEW]    ";

		Console.WriteLine($" -> Processing: {fileName}");

		Document? doc = null;
		try
		{
			doc = wordApp.Documents.Open(FileName: sourcePath, ReadOnly: true);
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

			Console.ForegroundColor = isReplace ? ConsoleColor.Yellow : ConsoleColor.Green;
			Console.WriteLine($"    {statusTag} Saved as PDF.");
			Console.ResetColor();
			return true;
		}
		catch (Exception ex)
		{
			Console.ForegroundColor = ConsoleColor.Red;
			Console.WriteLine($"    [ERROR]   Failed: {ex.Message}");
			Console.ResetColor();
			return false;
		}
		finally
		{
			doc?.Close(SaveChanges: WdSaveOptions.wdDoNotSaveChanges);
		}
	}
}