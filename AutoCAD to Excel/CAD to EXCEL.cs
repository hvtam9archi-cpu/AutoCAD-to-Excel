using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

// AutoCAD References
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using Autodesk.AutoCAD.GraphicsInterface;

// Alias cho Excel để tránh xung đột
using Excel = Microsoft.Office.Interop.Excel;

[assembly: CommandClass(typeof(CadToExcelPlugin.Commands))]

namespace CadToExcelPlugin
{
	// =============================================================
	// CÁC CLASS DỮ LIỆU
	// =============================================================

	/// <summary>
	/// Chứa dữ liệu của một bảng (Text và thông tin Merge) để xuất sang Excel
	/// </summary>
	public class TableExportData
	{
		public string[,] Data { get; set; }
		public List<MergeInfo> Merges { get; set; } = new List<MergeInfo>();
	}

	/// <summary>
	/// Lưu trữ thông tin vùng gộp ô (Merge)
	/// </summary>
	public class MergeInfo
	{
		public int RowMin, RowMax, ColMin, ColMax;
	}

	/// <summary>
	/// Lưu trữ thông tin đối tượng Text/MText để sắp xếp
	/// </summary>
	public class EntityData
	{
		public Point3d Point { get; set; }
		public string Text { get; set; }
	}

	// =============================================================
	// CLASS CHÍNH: COMMANDS
	// =============================================================

	public class Commands
	{
		// -------------------------------------------------------------
		// LỆNH 1: TBE - CHUYỂN TABLE SANG EXCEL
		// -------------------------------------------------------------
		[CommandMethod("TBE")]
		public void TableToExcel()
		{
			// Gọi hàm xử lý chung với cờ isTable = true
			ProcessExport(true);
		}

		// -------------------------------------------------------------
		// LỆNH 2: TTE - CHUYỂN TEXT/MTEXT SANG EXCEL
		// -------------------------------------------------------------
		[CommandMethod("TTE")]
		public void TextToExcel()
		{
			// Gọi hàm xử lý chung với cờ isTable = false
			ProcessExport(false);
		}

		/// <summary>
		/// Hàm xử lý chính cho cả 2 lệnh
		/// </summary>
		private void ProcessExport(bool isTable)
		{
			Document doc = Application.DocumentManager.MdiActiveDocument;
			Editor ed = doc.Editor;
			Database db = doc.Database;

			// 1. Chọn đối tượng
			string dxfType = isTable ? "ACAD_TABLE" : "*TEXT";
			var filter = new SelectionFilter(new[] { new TypedValue((int)DxfCode.Start, dxfType) });
			PromptSelectionResult selRes = ed.GetSelection(filter);

			if (selRes.Status != PromptStatus.OK) return;

			// 2. [Chỉ TTE] Tính chiều cao trung bình (Fuzz) để sắp xếp
			double fuzz = 0.0;
			if (!isTable)
			{
				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					var heights = new List<double>();
					foreach (SelectedObject so in selRes.Value)
					{
						Entity ent = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Entity;
						if (ent is DBText txt) heights.Add(txt.Height);
						else if (ent is MText mtxt) heights.Add(mtxt.TextHeight);
					}
					if (heights.Count > 0) fuzz = heights.Average() * 0.5;
					tr.Commit();
				}
			}

			// 3. [Chỉ TTE] Tùy chọn chế độ sắp xếp
			string sortMode = "Matrix";
			if (!isTable)
			{
				var pkoSort = new PromptKeywordOptions("\nSắp xếp (Matrix=Hàng/Cột, Row=1 Hàng, Col=1 Cột):")
				{
					Keywords = { "Matrix", "Row", "Col" }
				};
				pkoSort.Keywords.Default = "Matrix";
				PromptResult prSort = ed.GetKeywords(pkoSort);
				if (prSort.Status != PromptStatus.OK) return;
				sortMode = prSort.StringResult;
			}

			// 4. Tùy chọn xuất file (Tạo mới hay Nối vào file đang mở)
			var pkoFile = new PromptKeywordOptions("\nXuất ra [NewFile=Tạo mới, CurrentFile=Nối file cũ]:")
			{
				Keywords = { "NewFile", "CurrentFile" }
			};
			pkoFile.Keywords.Default = "NewFile";
			PromptResult prFile = ed.GetKeywords(pkoFile);
			if (prFile.Status != PromptStatus.OK) return;
			bool useActiveExcel = (prFile.StringResult == "CurrentFile");

			try
			{
				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					var allTables = new List<TableExportData>();

					if (isTable) // --- XỬ LÝ TABLE ---
					{
						foreach (SelectedObject so in selRes.Value)
						{
							if (!(tr.GetObject(so.ObjectId, OpenMode.ForRead) is Table tb)) continue;

							var exportData = new TableExportData
							{
								Data = new string[tb.Rows.Count, tb.Columns.Count]
							};

							for (int r = 0; r < tb.Rows.Count; r++)
							{
								for (int c = 0; c < tb.Columns.Count; c++)
								{
									Cell cell = tb.Cells[r, c];

									// BƯỚC QUAN TRỌNG: XỬ LÝ TEXT
									string rawText = cell.TextString;
									string cleanText = TextUtils.ProcessTextComplete(rawText);

									// Xử lý Font TCVN3/VNI
									ObjectId styleId = cell.TextStyleId ?? ObjectId.Null;
									string fontName = GetFontNameFromStyle(tr, styleId);
									exportData.Data[r, c] = TextUtils.ConvertToUnicode(cleanText, fontName);

									// Xử lý Merge Cells (Dùng cách mới không bị Obsolete)
									if (cell.IsMerged.GetValueOrDefault())
									{
										CellRange range = cell.GetMergeRange();
										// Chỉ thêm Merge Info khi đang ở ô đầu tiên của vùng merge
										if (r == range.TopRow && c == range.LeftColumn)
										{
											exportData.Merges.Add(new MergeInfo
											{
												RowMin = range.TopRow,
												RowMax = range.BottomRow,
												ColMin = range.LeftColumn,
												ColMax = range.RightColumn
											});
										}
									}
								}
							}
							allTables.Add(exportData);
						}
					}
					else // --- XỬ LÝ TEXT/MTEXT ---
					{
						var entities = new List<EntityData>();
						foreach (SelectedObject so in selRes.Value)
						{
							Entity ent = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Entity;
							Point3d insPt;
							string content = "";
							ObjectId styleId = ObjectId.Null;

							if (ent is DBText txt)
							{
								insPt = (txt.Justify != AttachmentPoint.BaseLeft) ? txt.AlignmentPoint : txt.Position;
								content = txt.TextString;
								styleId = txt.TextStyleId;
							}
							else if (ent is MText mtxt)
							{
								insPt = mtxt.Location;
								content = mtxt.Contents;
								styleId = mtxt.TextStyleId;
							}
							else continue;

							// BƯỚC QUAN TRỌNG: XỬ LÝ TEXT
							string cleanText = TextUtils.ProcessTextComplete(content);

							string fontName = GetFontNameFromStyle(tr, styleId);
							cleanText = TextUtils.ConvertToUnicode(cleanText, fontName);

							entities.Add(new EntityData { Point = insPt, Text = cleanText });
						}

						// Sắp xếp Text thành bảng
						string[,] finalData = null;
						if (sortMode == "Matrix")
							finalData = Sorter.SortIntoMatrix(entities, fuzz * 2.0, fuzz);
						else if (sortMode == "Row")
						{
							var sorted = entities.OrderBy(e => e.Point.X).ToList();
							finalData = new string[1, sorted.Count];
							for (int i = 0; i < sorted.Count; i++) finalData[0, i] = sorted[i].Text;
						}
						else if (sortMode == "Col")
						{
							var sorted = entities.OrderByDescending(e => e.Point.Y).ToList();
							finalData = new string[sorted.Count, 1];
							for (int i = 0; i < sorted.Count; i++) finalData[i, 0] = sorted[i].Text;
						}

						allTables.Add(new TableExportData { Data = finalData });
					}

					// Xuất ra Excel
					ExcelHelper.ExportToExcel(allTables, useActiveExcel);
					tr.Commit();
				}
			}
			catch (System.Exception ex)
			{
				ed.WriteMessage("\nLỗi: " + ex.Message);
			}
		}

		// Helper: Lấy tên Font từ TextStyleId để xác định bảng mã
		private string GetFontNameFromStyle(Transaction tr, ObjectId styleId)
		{
			try
			{
				if (styleId == ObjectId.Null) return "";
				if (!(tr.GetObject(styleId, OpenMode.ForRead) is TextStyleTableRecord style)) return "";

				// Ưu tiên lấy Font TrueType
				if (style.Font != null && !string.IsNullOrEmpty(style.Font.TypeFace))
					return style.Font.TypeFace;

				// Nếu không có, lấy tên file SHX
				return style.FileName;
			}
			catch { return ""; }
		}
	}

	// =============================================================
	// CLASS HỖ TRỢ: SẮP XẾP TEXT (SORTER)
	// =============================================================

	public static class Sorter
	{
		public static string[,] SortIntoMatrix(List<EntityData> entities, double fuzzX, double fuzzY)
		{
			if (entities.Count == 0) return new string[0, 0];

			// Tìm các tọa độ hàng/cột duy nhất (làm tròn theo fuzz)
			var distinctX = entities.Select(e => RoundM(e.Point.X, fuzzX)).Distinct().OrderBy(x => x).ToList();
			var distinctY = entities.Select(e => RoundM(e.Point.Y, fuzzY)).Distinct().OrderByDescending(y => y).ToList();

			string[,] matrix = new string[distinctY.Count, distinctX.Count];

			// Khởi tạo mảng rỗng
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
					// Nếu ô đã có text (trùng vị trí), nối thêm dòng mới
					matrix[rowIndex, colIndex] = string.IsNullOrEmpty(existing) ? ent.Text : existing + "\n" + ent.Text;
				}
			}
			return matrix;
		}

		private static double RoundM(double n, double m) => m == 0 ? n : Math.Round(n / m) * m;
	}

	// =============================================================
	// CLASS HỖ TRỢ: XUẤT EXCEL (EXCEL HELPER)
	// =============================================================

	public static class ExcelHelper
	{
		public static void ExportToExcel(List<TableExportData> tables, bool useActive)
		{
			Excel.Application xlApp = null;
			try
			{
				// Thử lấy Excel đang mở
				if (useActive)
				{
					try { xlApp = (Excel.Application)Marshal.GetActiveObject("Excel.Application"); }
					catch { xlApp = null; }
				}

				// Nếu không được hoặc muốn tạo mới
				if (xlApp == null) xlApp = new Excel.Application { Visible = true };
				else xlApp.Visible = true;

				Excel.Workbook wb = (useActive && xlApp.ActiveWorkbook != null) ? xlApp.ActiveWorkbook : xlApp.Workbooks.Add();

				foreach (var tbl in tables)
				{
					string[,] data = tbl.Data;
					if (data == null) continue;

					Excel.Worksheet ws = (Excel.Worksheet)wb.Sheets.Add();
					int rows = data.GetLength(0);
					int cols = data.GetLength(1);

					if (rows > 0 && cols > 0)
					{
						Excel.Range startCell = (Excel.Range)ws.Cells[1, 1];
						Excel.Range endCell = (Excel.Range)ws.Cells[rows, cols];
						Excel.Range writeRange = ws.Range[startCell, endCell];

						// Ghi dữ liệu
						writeRange.Value2 = data;

						// Kẻ bảng
						writeRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;

						// Cấu hình hiển thị (QUAN TRỌNG ĐỂ HIỆN XUỐNG DÒNG)
						writeRange.WrapText = true;
						writeRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;

						// AutoFit cột
						writeRange.Columns.AutoFit();

						// Thực hiện Merge Cells
						if (tbl.Merges != null && tbl.Merges.Count > 0)
						{
							xlApp.DisplayAlerts = false; // Tắt cảnh báo ghi đè
							foreach (var m in tbl.Merges)
							{
								Excel.Range rStart = (Excel.Range)ws.Cells[m.RowMin + 1, m.ColMin + 1];
								Excel.Range rEnd = (Excel.Range)ws.Cells[m.RowMax + 1, m.ColMax + 1];
								Excel.Range mergeRange = ws.Range[rStart, rEnd];
								mergeRange.Merge();
								mergeRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
								mergeRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
								mergeRange.WrapText = true;
							}
							xlApp.DisplayAlerts = true;
						}
					}
				}
			}
			catch (System.Exception ex)
			{
				Application.ShowAlertDialog("Lỗi Excel: " + ex.Message);
			}
		}
	}

	// =============================================================
	// CLASS HỖ TRỢ: XỬ LÝ TEXT (TEXT UTILS) - TRÁI TIM CỦA TOOL
	// =============================================================

	public static class TextUtils
	{
		/// <summary>
		/// Hàm xử lý toàn diện chuỗi Text từ AutoCAD
		/// </summary>
		public static string ProcessTextComplete(string input)
		{
			if (string.IsNullOrEmpty(input)) return "";

			// 1. Giải mã Unicode CIF (\U+XXXX)
			string str = DecodeCIF(input);

			// 2. Xử lý các mã ký tự đặc biệt CAD (%%c, %%p, %%u...)
			str = ReplaceSpecialCadCodes(str);

			// 3. Làm sạch định dạng MText (bao gồm cả mã lỗi)
			str = UnformatDeepClean(str);

			// 4. Tự động định dạng danh sách (xuống dòng)
			str = AutoFormatList(str);

			return str;
		}

		// --- BƯỚC 1: Giải mã CIF ---
		public static string DecodeCIF(string str)
		{
			if (string.IsNullOrEmpty(str)) return "";
			return Regex.Replace(str, @"\\?U\+([0-9A-Fa-f]{4})", m =>
			{
				try
				{
					int code = int.Parse(m.Groups[1].Value, System.Globalization.NumberStyles.HexNumber);
					return ((char)code).ToString();
				}
				catch { return m.Value; }
			});
		}

		// --- BƯỚC 2: Xử lý mã DText/Special Codes ---
		public static string ReplaceSpecialCadCodes(string str)
		{
			if (string.IsNullOrEmpty(str)) return "";

			// Ký tự đặc biệt (Symbol)
			str = Regex.Replace(str, "%%[pP]", "±");
			str = Regex.Replace(str, "%%[cC]", "Ø");
			str = Regex.Replace(str, "%%[dD]", "°");

			// Mã định dạng DText (Xóa bỏ để không hiện rác)
			// %%u: Gạch chân, %%o: Gạch trên
			str = Regex.Replace(str, "%%[uU]", "");
			str = Regex.Replace(str, "%%[oO]", "");

			// %%% -> %
			str = str.Replace("%%%", "%");

			return str;
		}

		// --- BƯỚC 3: Làm sạch sâu MText ---
		public static string UnformatDeepClean(string str)
		{
			if (string.IsNullOrEmpty(str)) return "";

			// 3.1. Thay thế xuống dòng (\P, \p) bằng \n
			str = str.Replace("\\P", "\n").Replace("\\p", "\n");

			// 3.2. Xóa các mã MText chuẩn (có backslash)
			// \fFont|...; \H...; \C...; \W...; \Q...; \T...; \A...;
			// Pattern: Backslash + Ký tự mã + Nội dung (không chứa ;) + ;
			str = Regex.Replace(str, @"\\[ACFHQTWacfhqtw][^;]*;", "", RegexOptions.IgnoreCase | RegexOptions.Singleline);

			// Xóa mã Align \A0; \A1; \A2;
			str = Regex.Replace(str, @"\\A[0-2];", "", RegexOptions.IgnoreCase);

			// Xóa Stacking \S...;
			str = Regex.Replace(str, @"\\S.*?;", "", RegexOptions.IgnoreCase);

			// Xóa Switch \L, \O, \K
			str = Regex.Replace(str, @"\\[LOKlok]", "");

			// 3.3. [QUAN TRỌNG] Xóa mã rác "mồ côi" (mất dấu \) do lỗi copy/paste hoặc lỗi CAD
			// Loại 1: Font rác (vd: fArial|b1|...;)
			// Logic: Bắt đầu bằng f/F, chứa ký tự | (bắt buộc), kết thúc bằng ;
			str = Regex.Replace(str, @"(?:\\?)[fF][\w\s-]+\|[^;]*;", "", RegexOptions.IgnoreCase);

			// Loại 2: Height rác (vd: H0.66667x;)
			// Logic: Bắt đầu bằng H/h, theo sau là số (có thể có chấm), kết thúc bằng x;
			str = Regex.Replace(str, @"(?:\\?)[Hh][-+]?[\d\.]+x;", "", RegexOptions.IgnoreCase);

			// Loại 3: Color rác (vd: C1; c256;)
			str = Regex.Replace(str, @"(?:\\?)[cC]\d+;", "", RegexOptions.IgnoreCase);

			// Loại 4: Width rác (vd: W0.8;)
			str = Regex.Replace(str, @"(?:\\?)[wW][\d\.]+;", "", RegexOptions.IgnoreCase);

			// 3.4. Xóa ngoặc {} (Group)
			str = str.Replace("{", "").Replace("}", "");

			// 3.5. Xóa Non-breaking space (ASCII 160) nếu có
			str = str.Replace(((char)160).ToString(), " ");

			// 3.6. Xóa các backslash escape còn sót lại (\\ -> \)
			str = str.Replace(@"\\", @"\");

			return str.Trim();
		}

		// --- BƯỚC 4: Tự động Format danh sách ---
		public static string AutoFormatList(string str)
		{
			if (string.IsNullOrEmpty(str)) return "";

			// Xóa khoảng trắng thừa (nhiều space liên tiếp thành 1 space)
			str = Regex.Replace(str, @"\s{2,}", " ");

			// Tự động xuống dòng sau "GHI CHÚ:" hoặc các tiêu đề tương tự kết thúc bằng dấu hai chấm
			// Chỉ áp dụng nếu phía sau không phải là xuống dòng
			str = Regex.Replace(str, @"(GHI CHÚ:)\s*([^\n])", "$1\n$2", RegexOptions.IgnoreCase);

			// Tự động xuống dòng trước gạch đầu dòng " - "
			// Logic: Tìm [Khoảng trắng] + [Gạch ngang] + [Khoảng trắng] -> Thay bằng [\n] + [-] + [Khoảng trắng]
			str = Regex.Replace(str, @"\s+-\s+", "\n- ");

			return str.Trim();
		}

		// --- BƯỚC 5: Chuyển đổi Font Legacy (TCVN3, VNI) ---
		public static string ConvertToUnicode(string input, string fontName)
		{
			if (string.IsNullOrEmpty(input)) return input;
			if (string.IsNullOrEmpty(fontName)) return input;

			if (fontName.StartsWith(".Vn", StringComparison.OrdinalIgnoreCase)) return ConvertTcvn3ToUnicode(input);
			else if (fontName.StartsWith("VNI-", StringComparison.OrdinalIgnoreCase)) return ConvertVniToUnicode(input);

			return input;
		}

		// Bảng mã TCVN3
		private static readonly char[] tcvnChars = new char[] {
			'µ', '¸', '¶', '·', '¹', '¨', '»', '¾', '¼', '½', 'Æ', '©', 'Ç', 'Ê', 'È', 'É', 'Ë', '®', '§',
			'Ð', 'Ì', 'Î', 'Ï', 'Ñ', 'ª', 'Õ', 'Ò', 'Ó', 'Ô', 'Ö', '×', 'Ø', 'Ü', 'Þ', 'ß', 'ã', 'á', 'â', 'ä', '«',
			'å', 'è', 'æ', 'ç', 'é', '¬', 'ê', 'í', 'ë', 'ì', 'î', 'ï', 'ó', 'ñ', 'ò', 'ô', '­', 'õ', 'ø', 'ö', '÷',
			'ù', 'ú', 'ý', 'û', 'ü', 'þ', '¡', '¢', '£', '¤', '¥', '¦'
		};

		private static readonly char[] unicodeTcvn = new char[] {
			'à', 'á', 'ả', 'ã', 'ạ', 'ă', 'ằ', 'ắ', 'ẳ', 'ẵ', 'ặ', 'â', 'ầ', 'ấ', 'ẩ', 'ẫ', 'ậ', 'đ', 'Đ',
			'è', 'é', 'ẻ', 'ẽ', 'ẹ', 'ê', 'ề', 'ế', 'ể', 'ễ', 'ệ', 'ì', 'í', 'ỉ', 'ĩ', 'ị', 'ò', 'ó', 'ỏ', 'õ', 'ọ',
			'ô', 'ồ', 'ố', 'ổ', 'ỗ', 'ộ', 'ơ', 'ờ', 'ớ', 'ở', 'ỡ', 'ợ', 'ù', 'ú', 'ủ', 'ũ', 'ụ', 'ư', 'ừ', 'ứ', 'ử',
			'ữ', 'ự', 'ỳ', 'ý', 'ỷ', 'ỹ', 'ỵ', 'Ă', 'Â', 'Ê', 'Ô', 'Ơ', 'Ư'
		};

		public static string ConvertTcvn3ToUnicode(string value)
		{
			char[] chars = value.ToCharArray();
			for (int i = 0; i < chars.Length; i++)
			{
				int index = Array.IndexOf(tcvnChars, chars[i]);
				if (index != -1) chars[i] = unicodeTcvn[index];
			}
			return new string(chars);
		}

		// Bảng mã VNI
		public static string ConvertVniToUnicode(string value)
		{
			string res = "";
			foreach (char c in value) res += MapVniChar(c);
			return res;
		}

		private static char MapVniChar(char c)
		{
			switch ((int)c)
			{
				case 225: return 'á';
				case 224: return 'à';
				case 227: return 'ả';
				case 226: return 'ã';
				case 229: return 'ạ';
				case 168: return 'ă';
				case 174: return 'ắ';
				case 175: return 'ằ';
				case 182: return 'ẳ';
				case 183: return 'ẵ';
				case 184: return 'ặ';
				case 228: return 'â';
				case 190: return 'ấ';
				case 185: return 'ầ';
				case 202: return 'Ê';
				case 191: return 'ẫ';
				case 192: return 'ậ';
				case 241: return 'đ';
				case 208: return 'Đ';
				case 233: return 'é';
				case 232: return 'è';
				case 235: return 'ẻ';
				case 234: return 'ẽ';
				case 237: return 'í';
				case 236: return 'ê';
				case 209: return 'ế';
				case 201: return 'ề';
				case 211: return 'ể';
				case 210: return 'ễ';
				case 213: return 'ệ';
				case 239: return 'ỉ';
				case 238: return 'ì';
				case 244: return 'ô';
				case 243: return 'ó';
				case 242: return 'ò';
				case 245: return 'õ';
				case 161: return 'ọ';
				case 214: return 'ố';
				case 215: return 'ồ';
				case 221: return 'ổ';
				case 220: return 'ỗ';
				case 222: return 'Ư';
				case 218: return 'ỹ';
				case 223: return 'ớ';
				case 219: return 'ư';
				case 217: return 'ỷ';
				case 216: return 'ỳ';
				case 250: return 'ú';
				case 249: return 'ù';
				case 251: return 'ủ';
				case 252: return 'ũ';
				case 187: return 'ụ';
				case 206: return 'ứ';
				case 203: return 'ừ';
				case 204: return 'ử';
				case 205: return 'ữ';
				case 207: return 'ự';
				case 253: return 'ý';
				case 254: return 'ỵ';
				case 200: return 'Ă';
				case 194: return 'Â';
				case 212: return 'Ô';
				default: return c;
			}
		}
	}
}