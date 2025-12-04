using System;
using System.Collections.Generic;
using System.Linq; // Quan trọng: Để dùng hàm .Average(), .OrderBy()
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

// AutoCAD References
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;

// Alias quan trọng để tránh lỗi "Excel not found"
using Excel = Microsoft.Office.Interop.Excel;

[assembly: CommandClass(typeof(CadToExcelPlugin.Commands))]

namespace CadToExcelPlugin
{
	public class Commands
	{
		// =============================================================
		// LỆNH 1: TBE - CHUYỂN TABLE SANG EXCEL
		// =============================================================
		[CommandMethod("TBE")]
		public void TableToExcel()
		{
			Document doc = Application.DocumentManager.MdiActiveDocument;
			Editor ed = doc.Editor;
			Database db = doc.Database;

			// 1. Chọn bảng (ACAD_TABLE)
			TypedValue[] filterList = new TypedValue[] {
				new TypedValue((int)DxfCode.Start, "ACAD_TABLE")
			};
			SelectionFilter filter = new SelectionFilter(filterList);
			PromptSelectionResult selRes = ed.GetSelection(filter);

			if (selRes.Status != PromptStatus.OK) return;

			// 2. Tùy chọn xuất (FIXED: Từ khóa tiếng Anh không dấu cách)
			PromptKeywordOptions pko = new PromptKeywordOptions("\nChọn phương thức (NewFile=Tạo mới, CurrentFile=Nối file cũ):");
			pko.Keywords.Add("NewFile");
			pko.Keywords.Add("CurrentFile");
			pko.Keywords.Default = "NewFile";

			PromptResult pr = ed.GetKeywords(pko);
			if (pr.Status != PromptStatus.OK) return;
			bool useActiveExcel = (pr.StringResult == "CurrentFile");

			try
			{
				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					List<string[,]> allTablesData = new List<string[,]>();

					foreach (SelectedObject so in selRes.Value)
					{
						Table tb = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Table;
						if (tb != null)
						{
							string[,] tableData = new string[tb.Rows.Count, tb.Columns.Count];
							for (int r = 0; r < tb.Rows.Count; r++)
							{
								for (int c = 0; c < tb.Columns.Count; c++)
								{
									string cellText = tb.Cells[r, c].TextString;
									cellText = TextUtils.Unformat(cellText);
									tableData[r, c] = TextUtils.ConvertTcvn3ToUnicode(cellText);
								}
							}
							allTablesData.Add(tableData);
						}
					}

					ExcelHelper.ExportToExcel(allTablesData, useActiveExcel);
					tr.Commit();
				}
			}
			catch (System.Exception ex)
			{
				ed.WriteMessage("\nLỗi: " + ex.Message);
			}
		}

		// =============================================================
		// LỆNH 2: TTE - CHUYỂN TEXT SANG EXCEL
		// =============================================================
		[CommandMethod("TTE")]
		public void TextToExcel()
		{
			Document doc = Application.DocumentManager.MdiActiveDocument;
			Editor ed = doc.Editor;
			Database db = doc.Database;

			// 1. Chọn Text
			TypedValue[] filterList = new TypedValue[] {
				new TypedValue((int)DxfCode.Start, "*TEXT")
			};
			SelectionFilter filter = new SelectionFilter(filterList);
			PromptSelectionResult selRes = ed.GetSelection(filter);

			if (selRes.Status != PromptStatus.OK) return;

			// 2. Tính Fuzz (Cần using System.Linq để dùng Average)
			double fuzz = 0.0;
			using (Transaction tr = db.TransactionManager.StartTransaction())
			{
				List<double> heights = new List<double>();
				foreach (SelectedObject so in selRes.Value)
				{
					Entity ent = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Entity;
					if (ent is DBText txt) heights.Add(txt.Height);
					else if (ent is MText mtxt) heights.Add(mtxt.TextHeight);
				}
				if (heights.Count > 0) fuzz = heights.Average() * 0.5;
				tr.Commit();
			}

			// 3. Tùy chọn sắp xếp (FIXED: Từ khóa tiếng Anh không dấu cách)
			PromptKeywordOptions pko = new PromptKeywordOptions("\nSắp xếp (Matrix=Hàng/Cột, Row=1 Hàng, Col=1 Cột):");
			pko.Keywords.Add("Matrix");
			pko.Keywords.Add("Row");
			pko.Keywords.Add("Col");
			pko.Keywords.Default = "Matrix";

			PromptResult pr = ed.GetKeywords(pko);
			if (pr.Status != PromptStatus.OK) return;
			string mode = pr.StringResult;

			try
			{
				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					List<EntityData> entities = new List<EntityData>();

					foreach (SelectedObject so in selRes.Value)
					{
						Entity ent = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Entity;
						Point3d insPt;
						string content = "";

						if (ent is DBText txt)
						{
							insPt = (txt.Justify != AttachmentPoint.BaseLeft) ? txt.AlignmentPoint : txt.Position;
							content = txt.TextString;
						}
						else if (ent is MText mtxt)
						{
							insPt = mtxt.Location;
							content = mtxt.Contents;
						}
						else continue;

						content = TextUtils.Unformat(content);
						content = TextUtils.ConvertTcvn3ToUnicode(content);
						entities.Add(new EntityData { Point = insPt, Text = content });
					}

					string[,] finalData = null;

					if (mode == "Matrix")
						finalData = Sorter.SortIntoMatrix(entities, fuzz * 2.0, fuzz);
					else if (mode == "Row")
					{
						var sorted = entities.OrderBy(e => e.Point.X).ToList();
						finalData = new string[1, sorted.Count];
						for (int i = 0; i < sorted.Count; i++) finalData[0, i] = sorted[i].Text;
					}
					else if (mode == "Col")
					{
						var sorted = entities.OrderByDescending(e => e.Point.Y).ToList();
						finalData = new string[sorted.Count, 1];
						for (int i = 0; i < sorted.Count; i++) finalData[i, 0] = sorted[i].Text;
					}

					List<string[,]> dataList = new List<string[,]> { finalData };

					// FIXED: Từ khóa tùy chọn file
					PromptKeywordOptions pkoFile = new PromptKeywordOptions("\nXuất ra [NewFile/CurrentFile]:");
					pkoFile.Keywords.Add("NewFile");
					pkoFile.Keywords.Add("CurrentFile");
					pkoFile.Keywords.Default = "NewFile";

					PromptResult prFile = ed.GetKeywords(pkoFile);
					bool useActive = (prFile.Status == PromptStatus.OK && prFile.StringResult == "CurrentFile");

					ExcelHelper.ExportToExcel(dataList, useActive);
					tr.Commit();
				}
			}
			catch (System.Exception ex)
			{
				ed.WriteMessage("\nLỗi: " + ex.Message);
			}
		}
	}

	// =============================================================
	// CÁC CLASS HỖ TRỢ (Phải nằm trong namespace nhưng ngoài class Commands)
	// =============================================================

	public class EntityData
	{
		public Point3d Point { get; set; }
		public string Text { get; set; }
	}

	public static class Sorter
	{
		public static string[,] SortIntoMatrix(List<EntityData> entities, double fuzzX, double fuzzY)
		{
			if (entities.Count == 0) return new string[0, 0];

			List<double> distinctX = entities.Select(e => RoundM(e.Point.X, fuzzX)).Distinct().OrderBy(x => x).ToList();
			List<double> distinctY = entities.Select(e => RoundM(e.Point.Y, fuzzY)).Distinct().OrderByDescending(y => y).ToList();

			string[,] matrix = new string[distinctY.Count, distinctX.Count];

			for (int r = 0; r < distinctY.Count; r++)
				for (int c = 0; c < distinctX.Count; c++)
					matrix[r, c] = "";

			foreach (var ent in entities)
			{
				double rX = RoundM(ent.Point.X, fuzzX);
				double rY = RoundM(ent.Point.Y, fuzzY);

				int colIndex = distinctX.IndexOf(rX);
				int rowIndex = distinctY.IndexOf(rY);

				if (rowIndex >= 0 && colIndex >= 0)
				{
					string existing = matrix[rowIndex, colIndex];
					matrix[rowIndex, colIndex] = string.IsNullOrEmpty(existing) ? ent.Text : existing + " " + ent.Text;
				}
			}
			return matrix;
		}

		private static double RoundM(double n, double m)
		{
			if (m == 0) return n;
			return Math.Round(n / m) * m;
		}
	}

	public static class ExcelHelper
	{
		public static void ExportToExcel(List<string[,]> dataSheets, bool useActive)
		{
			Excel.Application xlApp = null;
			try
			{
				if (useActive)
				{
					try { xlApp = (Excel.Application)Marshal.GetActiveObject("Excel.Application"); } catch { xlApp = null; }
				}

				if (xlApp == null)
				{
					xlApp = new Excel.Application { Visible = true };
				}
				else
				{
					xlApp.Visible = true;
				}

				Excel.Workbook wb;
				if (useActive && xlApp.ActiveWorkbook != null)
					wb = (Excel.Workbook)xlApp.ActiveWorkbook;
				else
					wb = (Excel.Workbook)xlApp.Workbooks.Add();

				foreach (var data in dataSheets)
				{
					Excel.Worksheet ws = (Excel.Worksheet)wb.Sheets.Add();

					int rows = data.GetLength(0);
					int cols = data.GetLength(1);

					if (rows > 0 && cols > 0)
					{
						Excel.Range startCell = (Excel.Range)ws.Cells[1, 1];
						Excel.Range endCell = (Excel.Range)ws.Cells[rows, cols];
						Excel.Range writeRange = ws.Range[startCell, endCell];

						writeRange.Value2 = data;
						writeRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
						writeRange.Columns.AutoFit();
					}
				}
			}
			catch (System.Exception ex)
			{
				Application.ShowAlertDialog("Lỗi Excel: " + ex.Message);
			}
		}
	}

	public static class TextUtils
	{
		public static string Unformat(string str)
		{
			if (string.IsNullOrEmpty(str)) return "";
			string pattern = @"\\(\\[ACcFfHLlOopQTW])|\\\\[ACcFfHLlOopQTW][^\\\\;]*;|\\S.*?\;|\\P|\\L|\\O|{|}|\\";
			string clean = Regex.Replace(str, pattern, " ", RegexOptions.IgnoreCase);
			return clean.Trim();
		}

		public static string ConvertTcvn3ToUnicode(string input)
		{
			if (string.IsNullOrEmpty(input)) return input;

			Dictionary<char, char> tcvnMap = new Dictionary<char, char>()
			{
				{'¸', 'a'}, {'µ', 'a'}, {'¶', 'a'}, {'·', 'a'}, {'¹', 'a'},
				{'¨', 'a'}, {'¾', 'a'}, {'»', 'a'}, {'¼', 'a'}, {'½', 'a'}, {'Æ', 'a'},
				{'©', 'a'}, {'Ê', 'a'}, {'Ç', 'a'}, {'È', 'a'}, {'É', 'a'}, {'Ë', 'a'},
				{'®', 'd'},
				{'Ð', 'e'}, {'Ì', 'e'}, {'Î', 'e'}, {'Ï', 'e'}, {'Ñ', 'e'}, {'ª', 'e'}, {'Õ', 'e'},
				{'Ò', 'e'}, {'Ó', 'e'}, {'Ô', 'e'}, {'Ö', 'e'},
				{'Ý', 'i'}, {'×', 'i'}, {'Ø', 'i'}, {'Ü', 'i'}, {'Þ', 'i'},
				{'ã', 'o'}, {'ß', 'o'}, {'á', 'o'}, {'â', 'o'}, {'ä', 'o'}, {'«', 'o'},
				{'è', 'o'}, {'å', 'o'}, {'æ', 'o'}, {'ç', 'o'}, {'é', 'o'}, {'¬', 'o'},
				{'í', 'o'}, {'ê', 'o'}, {'ë', 'o'}, {'ì', 'o'}, {'î', 'o'},
				{'ó', 'u'}, {'ï', 'u'}, {'ñ', 'u'}, {'ò', 'u'}, {'ô', 'u'}, {'­', 'u'},
				{'ø', 'u'}, {'õ', 'u'}, {'ö', 'u'}, {'÷', 'u'}, {'ù', 'u'},
				{'ý', 'y'}, {'ú', 'y'}, {'û', 'y'}, {'ü', 'y'}, {'þ', 'y'},
				{'¡', 'A'}, {'¢', 'A'}, {'£', 'E'}, {'¤', 'O'}, {'¥', 'O'}, {'¦', 'U'}, {'§', 'D'}
			};

			char[] array = input.ToCharArray();
			for (int i = 0; i < array.Length; i++)
			{
				if (tcvnMap.ContainsKey(array[i]))
				{
					array[i] = tcvnMap[array[i]];
				}
			}
			return new string(array);
		}
	}
}