using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ExcelMigrationMapper
{
    class ExcelMapper
    {
        public List<string> MapSheets(string sourcePath, string targetPath)
        {
            var logs = new List<string>();

            ExcelPackage.License.SetNonCommercialPersonal("STRAURO");

            using (var source = new ExcelPackage(new FileInfo(sourcePath)))
            using (var target = new ExcelPackage(new FileInfo(targetPath)))
            {
                foreach (var sourceSheet in source.Workbook.Worksheets)
                {
                    var sourceKey = MakeMatchKey(sourceSheet.Name);

                    var targetSheet = target.Workbook.Worksheets
                        .FirstOrDefault(t => MakeMatchKey(t.Name)
                            .Contains(sourceKey, StringComparison.OrdinalIgnoreCase));

                    if (targetSheet == null)
                    {
                        logs.Add($"SKIPPED: No matching target sheet for '{sourceSheet.Name}'.");
                        continue;
                    }

                    logs.Add($"MAPPED: {sourceSheet.Name} >> {targetSheet.Name}");

                    var columnMap = BuildColumnMap(
                        sourceSheet,
                        targetSheet,
                        logs,
                        sourceSheet.Name,
                        targetSheet.Name);

                    CopyData(sourceSheet, targetSheet, columnMap);
                }

                target.Save();
                logs.Add("Target Excel updated successfully.");
            }

            return logs;
        }

        private List<(int SrcCol, int TgtCol)> BuildColumnMap(ExcelWorksheet src,
                                                            ExcelWorksheet tgt,
                                                            List<string> logs,
                                                            string sourceSheetName,
                                                            string targetSheetName)
        {
            var map = new List<(int SrcCol, int TgtCol)>();

            if (src.Dimension == null || tgt.Dimension == null)
            {
                logs.Add($"SKIPPED: Empty sheet '{sourceSheetName}' or '{targetSheetName}'.");
                return map;
            }

            int srcCols = src.Dimension.End.Column;
            int tgtCols = tgt.Dimension.End.Column;

            const int HEADER_ROW = 3;

            for (int c = 1; c <= srcCols; c++)
            {
                string srcHeader = src.Cells[HEADER_ROW, c].Text?.Trim() ?? "";
                bool mapped = false;

                if (string.IsNullOrWhiteSpace(srcHeader))
                    continue;

                for (int t = 1; t <= tgtCols; t++)
                {
                    string tgtHeader = tgt.Cells[HEADER_ROW, t].Text?.Trim() ?? "";

                    if (string.Equals(srcHeader, tgtHeader, StringComparison.OrdinalIgnoreCase))
                    {
                        map.Add((c, t));
                        mapped = true;
                        logs.Add($"  MAPPED column: '{srcHeader}' (source col {c}) -> '{tgtHeader}' (target col {t})");
                    }
                }

                if (!mapped)
                {
                    logs.Add($"  SKIPPED column: '{srcHeader}' (source col {c}) - no matching target header");
                }
            }

            return map;
        }

        private void CopyData(ExcelWorksheet src, ExcelWorksheet tgt, List<(int SrcCol, int TgtCol)> map)
        {
            if (src.Dimension == null)
                return;

            int srcRows = src.Dimension.End.Row;

            const int HEADER_ROW = 3;
            int startRow = HEADER_ROW + 1;

            for (int r = startRow; r <= srcRows; r++)
            {
                foreach (var m in map)
                {
                    tgt.Cells[r, m.TgtCol].Value = src.Cells[r, m.SrcCol].Value;
                }
            }
        }

        private string MakeMatchKey(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                return string.Empty;

            var s = name;

            s = s.Replace("Wise Waste", "", StringComparison.OrdinalIgnoreCase);
            s = s.Replace("WiseWaste", "", StringComparison.OrdinalIgnoreCase);
            s = s.Replace("WW", "", StringComparison.OrdinalIgnoreCase);

            s = s.Trim();

            while (s.Contains("  "))
                s = s.Replace("  ", " ");

            return s;
        }
    }
}