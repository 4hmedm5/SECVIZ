using System;
using System.Globalization;
using System.IO;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;

[assembly: CommandClass(typeof(SecVizTables.Commands))]

namespace SecVizTables
{
    public class Commands
    {
        private const double TargetTableWidth = 51.0;
        private const int HeaderRowsToKeep = 3; // Keep rows 1-3 (indices 0, 1, 2) untouched

        private static double GetUnitScale(UnitsValue units)
        {
            switch (units)
            {
                case UnitsValue.Millimeters: return 25.4;
                case UnitsValue.Centimeters: return 2.54;
                case UnitsValue.Meters:      return 0.0254;
                case UnitsValue.Inches:
                default:                     return 1.0;
            }
        }

        [CommandMethod("SECVIZ_TABLE_ONE")]
        public void InsertOneLinkedTable()
        {
            Document doc = Application.DocumentManager.MdiActiveDocument;
            Database db = doc.Database;
            Editor ed = doc.Editor;

            PromptStringOptions pXlsx = new PromptStringOptions("\nExcel file path: ");
            pXlsx.AllowSpaces = true;
            PromptResult rXlsx = ed.GetString(pXlsx);
            if (rXlsx.Status != PromptStatus.OK || string.IsNullOrWhiteSpace(rXlsx.StringResult)) return;
            string xlsxPath = rXlsx.StringResult.Trim('"');

            PromptStringOptions pRange = new PromptStringOptions("\nSheet range: ");
            pRange.AllowSpaces = true;
            PromptResult rRange = ed.GetString(pRange);
            if (rRange.Status != PromptStatus.OK || string.IsNullOrWhiteSpace(rRange.StringResult)) return;
            string sheetRange = rRange.StringResult.Trim('"');

            PromptPointOptions pTopMid = new PromptPointOptions("\nTable top-mid point: ");
            PromptPointResult rTopMid = ed.GetPoint(pTopMid);
            if (rTopMid.Status != PromptStatus.OK) return;
            Point3d targetTopMid = rTopMid.Value;

            PromptStringOptions pOut = new PromptStringOptions("\nBounds output file: ");
            pOut.AllowSpaces = true;
            PromptResult rOut = ed.GetString(pOut);
            if (rOut.Status != PromptStatus.OK || string.IsNullOrWhiteSpace(rOut.StringResult)) return;
            string outPath = rOut.StringResult.Trim('"');

            ObjectId tbId = ObjectId.Null;
            string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff");

            // Transaction 1: Create live Excel DataLink ACAD_TABLE
            using (Transaction tr1 = db.TransactionManager.StartTransaction())
            {
                DataLinkManager dlm = db.DataLinkManager;
                BlockTable bt = (BlockTable)tr1.GetObject(db.BlockTableId, OpenMode.ForRead);
                BlockTableRecord ms = (BlockTableRecord)tr1.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);

                DataLink dl = new DataLink();
                dl.DataAdapterId = "AcExcel";
                dl.Name = "SecViz_" + stamp;
                dl.ConnectionString = xlsxPath + "!" + sheetRange;
                dl.UpdateOption |= (int)UpdateOption.AllowSourceUpdate;

                ObjectId dlId = dlm.AddDataLink(dl);
                tr1.AddNewlyCreatedDBObject(dl, true);

                Table tb = new Table();
                tb.TableStyle = db.Tablestyle;
                tb.Position = targetTopMid;
#pragma warning disable 618
                tb.SetDataLink(0, 0, dlId, true);
#pragma warning restore 618
                tb.UpdateDataLink(UpdateDirection.SourceToData, UpdateOption.None);
                tb.GenerateLayout();

                tbId = ms.AppendEntity(tb);
                tr1.AddNewlyCreatedDBObject(tb, true);
                tr1.Commit();
            }

            // Transaction 2: Widen table to 51.0, minimize rows 4..end (keep rows 1-3 untouched), snap TOP-MID
            double width = 0.0;
            double height = 0.0;
            double bottomY = targetTopMid.Y;
            double unitScale = GetUnitScale(db.Insunits);
            double totalScale = 0.8 * unitScale;

            using (Transaction tr2 = db.TransactionManager.StartTransaction())
            {
                Table tb = tr2.GetObject(tbId, OpenMode.ForWrite) as Table;
                if (tb != null)
                {
                    tb.RecomputeTableBlock(true);

                    // 1. Scale total table width to exact TargetTableWidth (51.0)
                    try
                    {
                        if (tb.Width > 0.0 && Math.Abs(tb.Width - TargetTableWidth) > 1e-4)
                        {
                            tb.Width = TargetTableWidth;
                        }
                    }
                    catch { }

                    // 2. Keep rows 1-3 untouched; tightly minimize rows 4..end (compatible with all AutoCAD .NET versions)
                    int numRows = tb.Rows.Count;
                    int numCols = tb.Columns.Count;
                    double defaultTextH = 0.18;
                    try
                    {
                        double? thRow = tb.Cells[HeaderRowsToKeep, 0].TextHeight;
                        if (thRow.HasValue && thRow.Value > 0.0) defaultTextH = thRow.Value;
                    }
                    catch { }

                    for (int r = HeaderRowsToKeep; r < numRows; r++)
                    {
                        double rowTextH = defaultTextH;
                        for (int c = 0; c < numCols; c++)
                        {
                            try
                            {
                                double? th = tb.Cells[r, c].TextHeight;
                                if (th.HasValue && th.Value > 0.0 && th.Value < 10.0)
                                    rowTextH = Math.Max(rowTextH, th.Value);
                            }
                            catch { }
                        }

                        // Collapse row height down to tight single-line fit (AutoCAD clamps automatically)
                        double targetH = Math.Max(rowTextH * 1.35, 0.05);
                        try
                        {
                            tb.Rows[r].Height = targetH;
                        }
                        catch { }
                    }

                    // 3. Rebuild layout, measure final bounds, and snap TOP-MID beneath section
                    tb.GenerateLayout();
                    tb.RecomputeTableBlock(true);

                    Extents3d ext = tb.GeometricExtents;
                    width = ext.MaxPoint.X - ext.MinPoint.X;
                    height = ext.MaxPoint.Y - ext.MinPoint.Y;

                    Point3d currTopMid = new Point3d(
                        0.5 * (ext.MinPoint.X + ext.MaxPoint.X),
                        ext.MaxPoint.Y,
                        0.0
                    );
                    tb.TransformBy(Matrix3d.Displacement(targetTopMid - currTopMid));
                    // Uniformly scale table by 0.8 * unitScale (1.0 for inches, 25.4 for mm, etc.) around top-mid anchor
                    tb.TransformBy(Matrix3d.Scaling(totalScale, targetTopMid));
                    width *= totalScale;
                    height *= totalScale;
                    bottomY = targetTopMid.Y - height;
                }
                tr2.Commit();
            }

            ed.WriteMessage(
                string.Format(CultureInfo.InvariantCulture, "\n  Table placed ({0}): width={1:F2}, height={2:F2}", db.Insunits, width, height)
            );

            File.WriteAllText(
                outPath,
                string.Format(CultureInfo.InvariantCulture, "{0:F6},{1:F6},{2:F6}", width, height, bottomY)
            );
        }
    }
}
