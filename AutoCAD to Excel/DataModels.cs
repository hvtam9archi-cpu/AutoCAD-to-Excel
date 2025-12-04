using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.IO;

// AutoCAD References
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;
using Autodesk.AutoCAD.GraphicsInterface;
using Autodesk.AutoCAD.Colors;

// System Drawing
using System.Drawing;
using System.Drawing.Imaging;

// Alias cho Excel
using Excel = Microsoft.Office.Interop.Excel;

[assembly: CommandClass(typeof(CadToExcelPlugin.Commands))]

namespace CadToExcelPlugin
{
	// =============================================================
	// CÁC CLASS DỮ LIỆU
	// =============================================================

	public class TableExportData
	{
		public string[,] Data { get; set; }
		public List<MergeInfo> Merges { get; set; } = new List<MergeInfo>();
		public Dictionary<System.Drawing.Point, string> CellImages { get; set; } = new Dictionary<System.Drawing.Point, string>();
		public double[] RowHeights { get; set; }
		public double[] ColWidths { get; set; }
	}

	public class MergeInfo
	{
		public int RowMin, RowMax, ColMin, ColMax;
	}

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
		// --- CÁC LỆNH XUẤT DỮ LIỆU TABLE/TEXT (TBE, TTE) ---

		[CommandMethod("TBE", CommandFlags.UsePickSet)]
		public void TableToExcel()
		{
			ProcessExport(true);
		}

		[CommandMethod("TTE", CommandFlags.UsePickSet)]
		public void TextToExcel()
		{
			ProcessExport(false);
		}

		// --- LỆNH NHẬP EXCEL VÀO CAD (E2C) ---

		[CommandMethod("E2C")]
		public void ExcelToTable()
		{
			Document doc = Application.DocumentManager.MdiActiveDocument;
			Editor ed = doc.Editor;
			Database db = doc.Database;

			ed.WriteMessage("\n--- E2C: Chuyển bảng Excel sang CAD (Scale x100) ---");
			try
			{
				ed.WriteMessage("\nĐang đọc Excel...");
				TableExportData data = ExcelHelper.ReadActiveSelection();

				if (data == null || data.Data == null)
				{
					ed.WriteMessage("\n[LỖI]: Không tìm thấy Excel hoặc chưa chọn vùng dữ liệu.");
					return;
				}

				int rows = data.Data.GetLength(0);
				int cols = data.Data.GetLength(1);
				ed.WriteMessage($"\nKích thước: {rows} hàng x {cols} cột.");

				PromptPointResult ppr = ed.GetPoint("\nChọn điểm chèn bảng:");
				if (ppr.Status != PromptStatus.OK) return;

				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					BlockTableRecord btr = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite);

					Table tb = new Table();
					tb.SetDatabaseDefaults();
					tb.Position = ppr.Value;
					tb.SetSize(rows, cols);

					// Scale 100 lần (0.3527 * 100)
					double scale = 35.27;

					if (data.RowHeights != null)
					{
						for (int r = 0; r < rows; r++)
						{
							double h = data.RowHeights[r] * scale;
							tb.Rows[r].Height = h > 2 ? h : 2;
						}
					}

					if (data.ColWidths != null)
					{
						for (int c = 0; c < cols; c++)
						{
							double w = data.ColWidths[c] * scale;
							tb.Columns[c].Width = w > 5 ? w : 5;
						}
					}

					for (int r = 0; r < rows; r++)
					{
						for (int c = 0; c < cols; c++)
						{
							string val = data.Data[r, c];
							if (!string.IsNullOrEmpty(val)) tb.Cells[r, c].TextString = val;
							tb.Cells[r, c].TextHeight = 2.5 * 100; // Text cao gấp 100 lần
							tb.Cells[r, c].Alignment = CellAlignment.MiddleCenter;
						}
					}

					foreach (var m in data.Merges)
					{
						if (m.RowMax < rows && m.ColMax < cols)
						{
							CellRange range = CellRange.Create(tb, m.RowMin, m.ColMin, m.RowMax, m.ColMax);
							tb.MergeCells(range);
						}
					}

					tb.GenerateLayout();
					btr.AppendEntity(tb);
					tr.AddNewlyCreatedDBObject(tb, true);
					tr.Commit();
				}
				ed.WriteMessage("\nĐã tạo bảng thành công!");
			}
			catch (System.Exception ex)
			{
				ed.WriteMessage("\n[Lỗi E2C]: " + ex.Message);
			}
		}

		// --- LỆNH G2E (VISUAL EXPORT) - CÓ HOẠT ẢNH ---

		[CommandMethod("G2E", CommandFlags.UsePickSet)]
		public void GeometryToExcelVisual()
		{
			Document doc = Application.DocumentManager.MdiActiveDocument;
			Editor ed = doc.Editor;
			Database db = doc.Database;

			ed.WriteMessage("\n--- G2E: Visual Export to Excel (Animation Mode) ---");
			try
			{
				// Hỗ trợ chọn trước (PickFirst)
				PromptSelectionResult selRes = ed.SelectImplied();
				if (selRes.Status != PromptStatus.OK)
				{
					PromptSelectionOptions pso = new PromptSelectionOptions { MessageForAdding = "\nChọn vùng bản vẽ muốn xuất:" };
					selRes = ed.GetSelection(pso);
				}

				if (selRes.Status != PromptStatus.OK) return;

				Extents3d totalExtents = new Extents3d();
				bool extentsInitialized = false;

				List<ObjectId> ids = selRes.Value.GetObjectIds().ToList();

				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					foreach (ObjectId id in ids)
					{
						if (tr.GetObject(id, OpenMode.ForRead) is Entity ent)
						{
							try
							{
								if (!extentsInitialized) { totalExtents = ent.GeometricExtents; extentsInitialized = true; }
								else totalExtents.AddExtents(ent.GeometricExtents);
							}
							catch { }
						}
					}
					tr.Commit();
				}

				if (!extentsInitialized) { ed.WriteMessage("\nKhông tính toán được phạm vi."); return; }

				Excel.Application xlApp = null;
				try { xlApp = (Excel.Application)Marshal.GetActiveObject("Excel.Application"); } catch { }
				if (xlApp == null) xlApp = new Excel.Application { Visible = true };
				else xlApp.Visible = true;

				Excel.Workbook wb = (xlApp.ActiveWorkbook != null) ? xlApp.ActiveWorkbook : xlApp.Workbooks.Add();
				Excel.Worksheet ws = (Excel.Worksheet)wb.Sheets.Add();
				ws.Name = "CAD_Draw_" + DateTime.Now.ToString("HHmmss");

				try { xlApp.ActiveWindow.DisplayGridlines = false; } catch { }

				double cadMinX = totalExtents.MinPoint.X;
				double cadMaxY = totalExtents.MaxPoint.Y;
				double cadWidth = totalExtents.MaxPoint.X - totalExtents.MinPoint.X;
				double scaleFactor = 1.0;
				if (cadWidth > 0) scaleFactor = 600.0 / cadWidth;

				string tempFolder = Path.Combine(Path.GetTempPath(), "CadToExcel_Visual");
				if (!Directory.Exists(tempFolder)) Directory.CreateDirectory(tempFolder);
				foreach (var f in Directory.GetFiles(tempFolder)) { try { File.Delete(f); } catch { } }

				ed.WriteMessage($"\nĐang vẽ {ids.Count} đối tượng sang Excel...");

				// --- TỐI ƯU HÓA NHƯNG GIỮ HOẠT ẢNH ---
				// 1. Tắt tính toán công thức (Tăng tốc)
				Excel.XlCalculation oldCalculation = xlApp.Calculation;
				xlApp.Calculation = Excel.XlCalculation.xlCalculationManual;

				// 2. QUAN TRỌNG: Đảm bảo ScreenUpdating = true để có hiệu ứng vẽ
				xlApp.ScreenUpdating = true;

				try
				{
					using (ViewTableRecord view = ed.GetCurrentView())
					{
						try
						{
							using (Transaction tr = db.TransactionManager.StartTransaction())
							{
								int count = 0;
								dynamic shapes = ws.Shapes;
								LayerTable lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);

								foreach (ObjectId id in ids)
								{
									Entity ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
									if (ent == null) continue;
									double lineWeightPts = GetEntityLineWeightInPoints(ent, lt, tr);

									if (ent is DBText || ent is MText)
									{
										string content = ""; Point3d pos = Point3d.Origin; double height = 1.0;
										if (ent is DBText txt) { content = txt.TextString; pos = (txt.Justify == AttachmentPoint.BaseLeft) ? txt.Position : txt.AlignmentPoint; height = txt.Height; }
										else if (ent is MText mtxt) { content = mtxt.Text; pos = mtxt.Location; height = mtxt.TextHeight; }
										double left = (pos.X - cadMinX) * scaleFactor + 50;
										double top = (cadMaxY - pos.Y) * scaleFactor + 50;
										var textBox = shapes.AddTextbox(1, (float)left, (float)top, 100, 20);
										textBox.TextFrame.Characters.Text = content;
										textBox.TextFrame.AutoSize = true;
										textBox.TextFrame.Characters.Font.Size = (float)(height * scaleFactor < 8 ? 8 : height * scaleFactor);
										textBox.Line.Visible = 0; textBox.Fill.Visible = 0;
									}
									else if (ent is Line line)
									{
										DrawLine(shapes, line.StartPoint, line.EndPoint, cadMinX, cadMaxY, scaleFactor, line.Color, lineWeightPts);
									}
									else if (ent is Circle cir)
									{
										double r = cir.Radius * scaleFactor;
										double cx = (cir.Center.X - cadMinX) * scaleFactor + 50;
										double cy = (cadMaxY - cir.Center.Y) * scaleFactor + 50;
										var shp = shapes.AddShape(9, (float)(cx - r), (float)(cy - r), (float)(2 * r), (float)(2 * r));
										shp.Fill.Visible = 0; ApplyStyle(shp, cir.Color, lineWeightPts);
									}
									else if (ent is Arc arc)
									{
										double totalAngle = arc.EndAngle - arc.StartAngle;
										if (totalAngle < 0) totalAngle += Math.PI * 2;
										int segments = (int)(Math.Abs(totalAngle) * 16 / Math.PI); if (segments < 8) segments = 8;
										double delta = totalAngle / segments; Point3d prevPt = Point3d.Origin;
										for (int i = 0; i <= segments; i++)
										{
											double angle = arc.StartAngle + delta * i;
											Point3d curPt = new Point3d(arc.Center.X + arc.Radius * Math.Cos(angle), arc.Center.Y + arc.Radius * Math.Sin(angle), 0);
											if (i > 0) DrawLine(shapes, prevPt, curPt, cadMinX, cadMaxY, scaleFactor, arc.Color, lineWeightPts);
											prevPt = curPt;
										}
									}
									else if (ent is Autodesk.AutoCAD.DatabaseServices.Polyline pl)
									{
										for (int i = 0; i < pl.NumberOfVertices - 1; i++) DrawLine(shapes, pl.GetPoint3dAt(i), pl.GetPoint3dAt(i + 1), cadMinX, cadMaxY, scaleFactor, pl.Color, lineWeightPts);
										if (pl.Closed) DrawLine(shapes, pl.GetPoint3dAt(pl.NumberOfVertices - 1), pl.GetPoint3dAt(0), cadMinX, cadMaxY, scaleFactor, pl.Color, lineWeightPts);
									}
									else if (ent is BlockReference || ent is Dimension || ent is Hatch)
									{
										string imgPath = CaptureEntity(doc, ed, ent, tempFolder, count++);
										if (!string.IsNullOrEmpty(imgPath))
										{
											Extents3d ext = ent.GeometricExtents;
											double x = (ext.MinPoint.X - cadMinX) * scaleFactor + 50;
											double y = (cadMaxY - ext.MaxPoint.Y) * scaleFactor + 50;
											double w = (ext.MaxPoint.X - ext.MinPoint.X) * scaleFactor;
											double h = (ext.MaxPoint.Y - ext.MinPoint.Y) * scaleFactor;
											if (w > 0 && h > 0) shapes.AddPicture(imgPath, 0, -1, (float)x, (float)y, (float)w, (float)h);
										}
									}
								}
								tr.Commit();
							}
						}
						finally { ed.SetCurrentView(view); }
					}
				}
				finally
				{
					// Khôi phục trạng thái tính toán
					xlApp.Calculation = oldCalculation;
				}

				ed.WriteMessage("\nG2E Hoàn tất!");
			}
			catch (System.Exception ex) { ed.WriteMessage("\n[ERROR G2E]: " + ex.Message); }
		}

		// --- CÁC HÀM XỬ LÝ CHÍNH CHO TBE/TTE ---

		private void ProcessExport(bool isTable)
		{
			Document doc = Application.DocumentManager.MdiActiveDocument;
			Editor ed = doc.Editor;
			Database db = doc.Database;

			PromptSelectionResult selRes = ed.SelectImplied();
			if (selRes.Status != PromptStatus.OK)
			{
				string dxfType = isTable ? "ACAD_TABLE" : "*TEXT";
				var filter = new SelectionFilter(new[] { new TypedValue((int)DxfCode.Start, dxfType) });
				selRes = ed.GetSelection(filter);
			}

			if (selRes.Status != PromptStatus.OK) return;

			double fuzz = 0.0;
			if (!isTable)
			{
				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					var heights = new List<double>();
					foreach (SelectedObject so in selRes.Value)
					{
						DBObject obj = tr.GetObject(so.ObjectId, OpenMode.ForRead);
						if (obj is DBText txt) heights.Add(txt.Height);
						else if (obj is MText mtxt) heights.Add(mtxt.TextHeight);
					}
					if (heights.Count > 0) fuzz = heights.Average() * 0.5;
					tr.Commit();
				}
			}

			string sortMode = "Matrix";
			if (!isTable)
			{
				var pko = new PromptKeywordOptions("\nSort [Matrix/Row/Col]:") { Keywords = { "Matrix", "Row", "Col" } };
				pko.Keywords.Default = "Matrix";
				PromptResult pr = ed.GetKeywords(pko);
				if (pr.Status == PromptStatus.OK) sortMode = pr.StringResult; else return;
			}

			string tempFolder = Path.Combine(Path.GetTempPath(), "CadToExcel_TableImgs");
			if (!Directory.Exists(tempFolder)) Directory.CreateDirectory(tempFolder);

			try
			{
				using (ViewTableRecord originalView = ed.GetCurrentView())
				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					var tables = new List<TableExportData>();

					if (isTable)
					{
						foreach (SelectedObject so in selRes.Value)
						{
							if (!(tr.GetObject(so.ObjectId, OpenMode.ForRead) is Table tb)) continue;

							var data = new TableExportData { Data = new string[tb.Rows.Count, tb.Columns.Count] };

							for (int r = 0; r < tb.Rows.Count; r++)
							{
								for (int c = 0; c < tb.Columns.Count; c++)
								{
									Cell cell = tb.Cells[r, c];
									string txt = TextUtils.ProcessTextComplete(cell.TextString);
									ObjectId sty = cell.TextStyleId ?? ObjectId.Null;
									data.Data[r, c] = TextUtils.ConvertToUnicode(txt, GetFontName(tr, sty));

									if (cell.IsMerged.GetValueOrDefault())
									{
										var range = cell.GetMergeRange();
										if (r == range.TopRow && c == range.LeftColumn)
											data.Merges.Add(new MergeInfo { RowMin = range.TopRow, RowMax = range.BottomRow, ColMin = range.LeftColumn, ColMax = range.RightColumn });
									}

									if (!cell.BlockTableRecordId.IsNull)
									{
										string blkImg = CaptureBlockFromCell(doc, ed, cell.BlockTableRecordId, tempFolder);
										if (!string.IsNullOrEmpty(blkImg))
										{
											data.CellImages.Add(new System.Drawing.Point(r, c), blkImg);
										}
									}
								}
							}
							tables.Add(data);
						}
					}
					else
					{
						var ents = new List<EntityData>();
						foreach (SelectedObject so in selRes.Value)
						{
							if (!(tr.GetObject(so.ObjectId, OpenMode.ForRead) is Entity ent)) continue;
							Point3d pt; string txt = ""; ObjectId sty = ObjectId.Null;
							if (ent is DBText t) { pt = (t.Justify != AttachmentPoint.BaseLeft) ? t.AlignmentPoint : t.Position; txt = t.TextString; sty = t.TextStyleId; }
							else if (ent is MText m) { pt = m.Location; txt = m.Contents; sty = m.TextStyleId; }
							else continue;
							txt = TextUtils.ConvertToUnicode(TextUtils.ProcessTextComplete(txt), GetFontName(tr, sty));
							ents.Add(new EntityData { Point = pt, Text = txt });
						}
						string[,] mat = null;
						if (sortMode == "Matrix") mat = Sorter.SortIntoMatrix(ents, fuzz * 2, fuzz);
						else if (sortMode == "Row") { var s = ents.OrderBy(e => e.Point.X).ToList(); mat = new string[1, s.Count]; for (int i = 0; i < s.Count; i++) mat[0, i] = s[i].Text; }
						else { var s = ents.OrderByDescending(e => e.Point.Y).ToList(); mat = new string[s.Count, 1]; for (int i = 0; i < s.Count; i++) mat[i, 0] = s[i].Text; }
						tables.Add(new TableExportData { Data = mat });
					}

					ed.SetCurrentView(originalView);
					ExcelHelper.ExportToExcel(tables, true);
					tr.Commit();
				}
			}
			catch (System.Exception ex) { ed.WriteMessage("\nLỗi: " + ex.Message); }
		}

		private string CaptureBlockFromCell(Document doc, Editor ed, ObjectId btrId, string folder)
		{
			try
			{
				Database db = doc.Database;
				string path = Path.Combine(folder, $"blk_{btrId.GetHashCode()}_{DateTime.Now.Ticks}.png");

				using (Transaction tr = db.TransactionManager.StartTransaction())
				{
					BlockTableRecord currentSpace = (BlockTableRecord)tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite);
					BlockReference tempRef = new BlockReference(Point3d.Origin, btrId);
					currentSpace.AppendEntity(tempRef);
					tr.AddNewlyCreatedDBObject(tempRef, true);
					Extents3d ext = tempRef.GeometricExtents;

					double w = ext.MaxPoint.X - ext.MinPoint.X;
					double h = ext.MaxPoint.Y - ext.MinPoint.Y;
					Point2d center = new Point2d((ext.MinPoint.X + ext.MaxPoint.X) / 2.0, (ext.MinPoint.Y + ext.MaxPoint.Y) / 2.0);

					if (w > 0 && h > 0)
					{
						ViewTableRecord view = new ViewTableRecord();
						view.CenterPoint = center;
						view.Height = h * 1.1;
						view.Width = w * 1.1;
						ed.SetCurrentView(view);
						using (Bitmap bmp = doc.CapturePreviewImage(200, 200))
						{
							bmp.Save(path, ImageFormat.Png);
						}
					}
					tempRef.Erase();
					tr.Commit();
				}
				return File.Exists(path) ? path : null;
			}
			catch { return null; }
		}

		private void DrawLine(dynamic shapes, Point3d pt1, Point3d pt2, double minX, double maxY, double scale, Autodesk.AutoCAD.Colors.Color color, double weightPts)
		{
			var shp = shapes.AddLine((float)((pt1.X - minX) * scale + 50), (float)((maxY - pt1.Y) * scale + 50), (float)((pt2.X - minX) * scale + 50), (float)((maxY - pt2.Y) * scale + 50));
			ApplyStyle(shp, color, weightPts);
		}
		private void ApplyStyle(dynamic shape, Autodesk.AutoCAD.Colors.Color cadColor, double weightPts)
		{
			try
			{
				if (!cadColor.IsByLayer) { System.Drawing.Color c = cadColor.ColorValue; shape.Line.ForeColor.RGB = c.R | (c.G << 8) | (c.B << 16); }
				else shape.Line.ForeColor.RGB = 0;
				if (weightPts > 0) shape.Line.Weight = (float)weightPts;
			}
			catch { }
		}
		private double GetEntityLineWeightInPoints(Entity ent, LayerTable lt, Transaction tr)
		{
			LineWeight lw = ent.LineWeight;
			if (lw == LineWeight.ByLayer && lt.Has(ent.Layer)) { lw = ((LayerTableRecord)tr.GetObject(lt[ent.Layer], OpenMode.ForRead)).LineWeight; }
			if (lw == LineWeight.ByBlock || lw == LineWeight.ByLayer || lw == LineWeight.ByLineWeightDefault) return 0.25 * 2.835;
			return ((int)lw / 100.0) * 2.835;
		}
		private string CaptureEntity(Document doc, Editor ed, Entity ent, string folder, int idx)
		{
			try
			{
				Extents3d ext = ent.GeometricExtents;
				double w = ext.MaxPoint.X - ext.MinPoint.X, h = ext.MaxPoint.Y - ext.MinPoint.Y;
				if (w <= 0 || h <= 0) return null;
				ViewTableRecord v = new ViewTableRecord(); v.CenterPoint = new Point2d((ext.MinPoint.X + ext.MaxPoint.X) / 2, (ext.MinPoint.Y + ext.MaxPoint.Y) / 2); v.Height = h * 1.1; v.Width = w * 1.1;
				ed.SetCurrentView(v);
				using (Bitmap bmp = doc.CapturePreviewImage(400, 400)) { string p = Path.Combine(folder, $"img_{idx}_{DateTime.Now.Ticks}.png"); bmp.Save(p, ImageFormat.Png); return p; }
			}
			catch { return null; }
		}
		private string GetFontName(Transaction tr, ObjectId id) { try { if (id == ObjectId.Null) return ""; if (tr.GetObject(id, OpenMode.ForRead) is TextStyleTableRecord s) return string.IsNullOrEmpty(s.Font.TypeFace) ? s.FileName : s.Font.TypeFace; return ""; } catch { return ""; } }
	}

	// =============================================================
	// HELPER CLASSES
	// =============================================================

	public static class Sorter
	{
		public static string[,] SortIntoMatrix(List<EntityData> list, double fx, double fy)
		{
			if (list.Count == 0) return new string[0, 0];
			var dx = list.Select(e => Round(e.Point.X, fx)).Distinct().OrderBy(x => x).ToList();
			var dy = list.Select(e => Round(e.Point.Y, fy)).Distinct().OrderByDescending(y => y).ToList();
			var m = new string[dy.Count, dx.Count];
			for (int r = 0; r < dy.Count; r++) for (int c = 0; c < dx.Count; c++) m[r, c] = "";
			foreach (var e in list) { int c = dx.IndexOf(Round(e.Point.X, fx)), r = dy.IndexOf(Round(e.Point.Y, fy)); if (r >= 0 && c >= 0) m[r, c] = string.IsNullOrEmpty(m[r, c]) ? e.Text : m[r, c] + "\n" + e.Text; }
			return m;
		}
		private static double Round(double n, double m) => m == 0 ? n : Math.Round(n / m) * m;
	}

	public static class ExcelHelper
	{
		public static TableExportData ReadActiveSelection()
		{
			Excel.Application app = null;
			try { app = (Excel.Application)Marshal.GetActiveObject("Excel.Application"); } catch { return null; }
			if (app == null || app.ActiveWindow == null) return null;
			Excel.Range rng; try { rng = app.ActiveWindow.RangeSelection; } catch { return null; }
			if (rng == null) return null;
			object[,] v = rng.Value2 as object[,];
			if (v == null && rng.Count == 1) return new TableExportData { Data = new string[,] { { rng.Value2?.ToString() ?? "" } }, RowHeights = new double[] { (double)rng.RowHeight }, ColWidths = new double[] { (double)rng.Width } };
			if (v == null) return null;
			int R = v.GetLength(0), C = v.GetLength(1);
			var res = new TableExportData { Data = new string[R, C], RowHeights = new double[R], ColWidths = new double[C] };
			for (int i = 0; i < R; i++) { try { res.RowHeights[i] = (double)rng.Rows[i + 1].RowHeight; } catch { res.RowHeights[i] = 15; } }
			for (int i = 0; i < C; i++) { try { res.ColWidths[i] = (double)rng.Columns[i + 1].Width; } catch { res.ColWidths[i] = 40; } }
			for (int r = 0; r < R; r++) for (int c = 0; c < C; c++) res.Data[r, c] = v[r + 1, c + 1]?.ToString() ?? "";
			var processed = new List<string>();
			for (int r = 1; r <= R; r++) { for (int c = 1; c <= C; c++) { Excel.Range cell = rng.Cells[r, c]; if (cell.MergeCells) { string ad = cell.MergeArea.Address; if (!processed.Contains(ad)) { processed.Add(ad); int r0 = cell.MergeArea.Row - rng.Row, c0 = cell.MergeArea.Column - rng.Column; if (r0 >= 0 && c0 >= 0) res.Merges.Add(new MergeInfo { RowMin = r0, ColMin = c0, RowMax = r0 + cell.MergeArea.Rows.Count - 1, ColMax = c0 + cell.MergeArea.Columns.Count - 1 }); } } } }
			return res;
		}

		public static void ExportToExcel(List<TableExportData> tabs, bool active)
		{
			Excel.Application app = null;
			try { if (active) try { app = (Excel.Application)Marshal.GetActiveObject("Excel.Application"); } catch { } } catch { }
			if (app == null) app = new Excel.Application { Visible = true }; else app.Visible = true;
			Excel.Workbook wb = (active && app.ActiveWorkbook != null) ? app.ActiveWorkbook : app.Workbooks.Add();

			// --- CÓ HOẠT ẢNH (ScreenUpdating = TRUE) ---
			// Chỉ tắt Calculation để tối ưu, không tắt ScreenUpdating
			bool oldScreenUpdating = app.ScreenUpdating;
			Excel.XlCalculation oldCalculation = app.Calculation;
			try
			{
				app.ScreenUpdating = true; // Bật vẽ hình
				app.Calculation = Excel.XlCalculation.xlCalculationManual; // Tắt tính toán công thức

				foreach (var t in tabs)
				{
					if (t.Data == null) continue;
					Excel.Worksheet ws = (Excel.Worksheet)wb.Sheets.Add();
					int R = t.Data.GetLength(0), C = t.Data.GetLength(1);
					if (R > 0 && C > 0)
					{
						try
						{
							Excel.Range r1 = (Excel.Range)ws.Cells[1, 1], r2 = (Excel.Range)ws.Cells[R, C];
							Excel.Range rg = ws.Range[r1, r2]; rg.NumberFormat = "@"; rg.Value2 = t.Data;
							rg.Borders.LineStyle = Excel.XlLineStyle.xlContinuous; rg.Columns.AutoFit();
						}
						catch { for (int r = 0; r < R; r++) for (int c = 0; c < C; c++) try { ws.Cells[r + 1, c + 1] = t.Data[r, c]; } catch { } }

						if (t.Merges != null) { app.DisplayAlerts = false; foreach (var m in t.Merges) try { ws.Range[ws.Cells[m.RowMin + 1, m.ColMin + 1], ws.Cells[m.RowMax + 1, m.ColMax + 1]].Merge(); } catch { } app.DisplayAlerts = true; }

						if (t.CellImages != null && t.CellImages.Count > 0)
						{
							dynamic shapes = ws.Shapes;
							foreach (var kvp in t.CellImages)
							{
								try
								{
									int r = kvp.Key.X + 1; int c = kvp.Key.Y + 1;
									Excel.Range cell = (Excel.Range)ws.Cells[r, c];
									shapes.AddPicture(kvp.Value, 0, -1, (float)cell.Left, (float)cell.Top, (float)cell.Width, (float)cell.Height);
								}
								catch { }
							}
						}
					}
				}
			}
			finally
			{
				app.ScreenUpdating = oldScreenUpdating;
				app.Calculation = oldCalculation;
			}
		}
	}

	public static class TextUtils
	{
		public static string ProcessTextComplete(string s) { if (string.IsNullOrEmpty(s)) return ""; s = Decode(s); s = UnformatMText(s); s = ReplaceStandardCodes(s); s = AutoFormatList(s); if (s.StartsWith("=")) s = "'" + s; if (s.Length > 32000) s = s.Substring(0, 32000) + "..."; return s; }
		public static string Decode(string s) => Regex.Replace(s, @"\\?U\+([0-9A-Fa-f]{4})", m => ((char)int.Parse(m.Groups[1].Value, System.Globalization.NumberStyles.HexNumber)).ToString());
		public static string UnformatMText(string s) { s = s.Replace("\\P", "\n").Replace("\\p", "\n"); s = Regex.Replace(s, @"\\S(.*?);", "$1"); s = Regex.Replace(s, @"\\[ACFHQTWacfhqtw][^;]*;", ""); s = Regex.Replace(s, @"\\[LOKlok]", ""); s = s.Replace("{", "").Replace("}", "").Replace("\\~", " ").Replace(@"\\", @"\"); return s; }
		public static string ReplaceStandardCodes(string s) { s = Regex.Replace(s, "%%([0-9]{3})", m => ((char)int.Parse(m.Groups[1].Value)).ToString()); s = s.Replace("%%c", "Ø").Replace("%%C", "Ø").Replace("%%d", "°").Replace("%%D", "°").Replace("%%p", "±").Replace("%%P", "±").Replace("%%%", "%").Replace("%%u", "").Replace("%%U", "").Replace("%%o", "").Replace("%%O", "").Replace("%%k", "").Replace("%%K", ""); return s; }
		public static string AutoFormatList(string s) { s = Regex.Replace(s, @"(GHI CHÚ:)\s*([^\n])", "$1\n$2", RegexOptions.IgnoreCase); s = Regex.Replace(s, @"\s+-\s+", "\n- "); s = Regex.Replace(s, @"\s{2,}", " "); return s.Trim(); }
		public static string ConvertToUnicode(string s, string f) { if (string.IsNullOrEmpty(s) || string.IsNullOrEmpty(f)) return s; if (f.StartsWith(".Vn", StringComparison.OrdinalIgnoreCase)) return ToUni(s, tcvn, uniTcvn); if (f.StartsWith("VNI-", StringComparison.OrdinalIgnoreCase)) return VniToUni(s); return s; }
		static char[] tcvn = { 'µ', '¸', '¶', '·', '¹', '¨', '»', '¾', '¼', '½', 'Æ', '©', 'Ç', 'Ê', 'È', 'É', 'Ë', '®', '§', 'Ð', 'Ì', 'Î', 'Ï', 'Ñ', 'ª', 'Õ', 'Ò', 'Ó', 'Ô', 'Ö', '×', 'Ø', 'Ü', 'Þ', 'ß', 'ã', 'á', 'â', 'ä', '«', 'å', 'è', 'æ', 'ç', 'é', '¬', 'ê', 'í', 'ë', 'ì', 'î', 'ï', 'ó', 'ñ', 'ò', 'ô', '­', 'õ', 'ø', 'ö', '÷', 'ù', 'ú', 'ý', 'û', 'ü', 'þ', '¡', '¢', '£', '¤', '¥', '¦' };
		static char[] uniTcvn = { 'à', 'á', 'ả', 'ã', 'ạ', 'ă', 'ằ', 'ắ', 'ẳ', 'ẵ', 'ặ', 'â', 'ầ', 'ấ', 'ẩ', 'ẫ', 'ậ', 'đ', 'Đ', 'è', 'é', 'ẻ', 'ẽ', 'ẹ', 'ê', 'ề', 'ế', 'ể', 'ễ', 'ệ', 'ì', 'í', 'ỉ', 'ĩ', 'ị', 'ò', 'ó', 'ỏ', 'õ', 'ọ', 'ô', 'ồ', 'ố', 'ổ', 'ỗ', 'ộ', 'ơ', 'ờ', 'ớ', 'ở', 'ỡ', 'ợ', 'ù', 'ú', 'ủ', 'ũ', 'ụ', 'ư', 'ừ', 'ứ', 'ử', 'ữ', 'ự', 'ỳ', 'ý', 'ỷ', 'ỹ', 'ỵ', 'Ă', 'Â', 'Ê', 'Ô', 'Ơ', 'Ư' };
		static string ToUni(string s, char[] src, char[] dst) { char[] c = s.ToCharArray(); for (int i = 0; i < c.Length; i++) { int k = Array.IndexOf(src, c[i]); if (k >= 0) c[i] = dst[k]; } return new string(c); }
		static string VniToUni(string s) { string r = ""; foreach (char c in s) r += MapVni(c); return r; }
		static char MapVni(char c) { switch ((int)c) { case 225: return 'á'; case 224: return 'à'; case 227: return 'ả'; case 226: return 'ã'; case 229: return 'ạ'; case 168: return 'ă'; case 174: return 'ắ'; case 175: return 'ằ'; case 182: return 'ẳ'; case 183: return 'ẵ'; case 184: return 'ặ'; case 228: return 'â'; case 190: return 'ấ'; case 185: return 'ầ'; case 202: return 'Ê'; case 191: return 'ẫ'; case 192: return 'ậ'; case 241: return 'đ'; case 208: return 'Đ'; case 233: return 'é'; case 232: return 'è'; case 235: return 'ẻ'; case 234: return 'ẽ'; case 237: return 'í'; case 236: return 'ê'; case 209: return 'ế'; case 201: return 'ề'; case 211: return 'ể'; case 210: return 'ễ'; case 213: return 'ệ'; case 239: return 'ỉ'; case 238: return 'ì'; case 244: return 'ô'; case 243: return 'ó'; case 242: return 'ò'; case 245: return 'õ'; case 161: return 'ọ'; case 214: return 'ố'; case 215: return 'ồ'; case 221: return 'ổ'; case 220: return 'ỗ'; case 222: return 'Ư'; case 218: return 'ỹ'; case 223: return 'ớ'; case 219: return 'ư'; case 217: return 'ỷ'; case 216: return 'ỳ'; case 250: return 'ú'; case 249: return 'ù'; case 251: return 'ủ'; case 252: return 'ũ'; case 187: return 'ụ'; case 206: return 'ứ'; case 203: return 'ừ'; case 204: return 'ử'; case 205: return 'ữ'; case 207: return 'ự'; case 253: return 'ý'; case 254: return 'ỵ'; case 200: return 'Ă'; case 194: return 'Â'; case 212: return 'Ô'; default: return c; } }
	}
}