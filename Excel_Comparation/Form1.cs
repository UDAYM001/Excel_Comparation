using ClosedXML.Excel;
using System;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;

#nullable disable

namespace FileMergeApp
{
    public partial class Form1 : Form
    {
        string[] selectedMergeFiles = Array.Empty<string>();
        string mergedOutputPath = string.Empty;
        string savedMasterFilePath = string.Empty;
        string selectedConvertFilePath = string.Empty;

        readonly string appDataPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "FileMergeApp");
        readonly string masterFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "FileMergeApp", "MasterDB");
        readonly string addonsFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "FileMergeApp", "AddonsDB");
        readonly string configPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "FileMergeApp", "config.txt");

        Label lblMasterFileName;
        Label lblConvertFileName;
        Button btnDownloadLatestAddon; // 👈 Add here

        public Form1()
        {
            InitializeComponent();
            Directory.CreateDirectory(appDataPath);
            Directory.CreateDirectory(masterFolder);
            Directory.CreateDirectory(addonsFolder);
            InitializeUI();
        }

        private void InitializeUI()
        {
            this.Text = "Converter";
            this.Size = new Size(320, 570);
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.Icon = new Icon("file.ico");

            int left = 20, width = 250, height = 30, spacing = 15, top = 20;

            GroupBox grpMerge = new GroupBox
            {
                Text = "Merge Files",
                Location = new Point(left - 5, top),
                Size = new Size(width + 20, 150)
            };
            this.Controls.Add(grpMerge);

            Button btnSelectFiles = new Button() { Text = "Select Files", Location = new Point(10, 25), Size = new Size(width, height) };
            btnSelectFiles.Click += SelectMergeFiles;
            grpMerge.Controls.Add(btnSelectFiles);

            Button btnMerge = new Button() { Text = "Merge", Location = new Point((grpMerge.Width - 100) / 2, 60), Size = new Size(100, height) };
            btnMerge.Click += MergeFiles;
            grpMerge.Controls.Add(btnMerge);

            Label lblAddonPath = new Label()
            {
                Text = addonsFolder,  // This uses your existing folder path
                Location = new Point(10, 100),
                Size = new Size(width, 30),
                AutoSize = false,
                AutoEllipsis = true,
                Cursor = Cursors.Hand,
                ForeColor = Color.Blue,
                Font = new Font("Segoe UI", 9, FontStyle.Underline)
            };
            lblAddonPath.Click += (s, e) =>
            {
                Clipboard.SetText(addonsFolder);
                MessageBox.Show("📋 Path copied to clipboard!", "Copied", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };
            grpMerge.Controls.Add(lblAddonPath);


            top = grpMerge.Bottom + spacing;

            GroupBox grpAddons = new GroupBox()
            {
                Text = "Add-on's Checker",
                Location = new Point(left - 5, top),
                Size = new Size(width + 20, 310)
            };
            this.Controls.Add(grpAddons);

            Button btnUploadMaster = new Button() { Text = "Select Master File", Location = new Point(10, 25), Size = new Size(width, height) };
            btnUploadMaster.Click += UploadMasterFile;
            grpAddons.Controls.Add(btnUploadMaster);

            lblMasterFileName = new Label() { Text = "No file selected", Location = new Point(10, 60), Size = new Size(width, height), BackColor = Color.LightGray, AutoEllipsis = true };
            grpAddons.Controls.Add(lblMasterFileName);

            Button btnSave = new Button() { Text = "Save", Location = new Point(10, 100), Size = new Size((width / 2) - 5, height) };
            btnSave.Click += SaveMasterFile;
            grpAddons.Controls.Add(btnSave);

            Button btnDelete = new Button() { Text = "Delete", Location = new Point(15 + (width / 2), 100), Size = new Size((width / 2) - 5, height) };
            btnDelete.Click += DeleteMasterFile;
            grpAddons.Controls.Add(btnDelete);

            Button btnSelectConvert = new Button() { Text = "Select File to Convert", Location = new Point(10, 140), Size = new Size(width, height) };
            btnSelectConvert.Click += SelectConvertFile;
            grpAddons.Controls.Add(btnSelectConvert);

            lblConvertFileName = new Label() { Text = "No file selected", Location = new Point(10, 175), Size = new Size(width, height), BackColor = Color.LightBlue, AutoEllipsis = true };
            grpAddons.Controls.Add(lblConvertFileName);

            Button btnDownloadConvert = new Button() { Text = "Detect & Save Add-on", Location = new Point((grpAddons.ClientSize.Width - 150) / 2, 210), Size = new Size(150, height) };
            btnDownloadConvert.Click += DownloadConvertedFile;
            grpAddons.Controls.Add(btnDownloadConvert);

            // NEW: Download Latest Add-on Button
            btnDownloadLatestAddon = new Button()
            {
                Text = "Download Latest Add-on",
                Location = new Point(10, 260),
                Size = new Size(width, height)
            };
            btnDownloadLatestAddon.Click += DownloadLatestAddon;
            grpAddons.Controls.Add(btnDownloadLatestAddon);


            LoadSavedMasterFile();
        }

        private void SelectMergeFiles(object sender, EventArgs e)
        {
            using var dlg = new OpenFileDialog()
            {
                Multiselect = true,
                Filter = "CSV and Excel Files|*.csv;*.xlsx"
            };

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                selectedMergeFiles = dlg.FileNames;
                MessageBox.Show($"✅ Selected {selectedMergeFiles.Length} file(s).");
            }
        }

        private void MergeFiles(object sender, EventArgs e)
        {
            if (selectedMergeFiles.Length == 0)
            {
                MessageBox.Show("Select some files first.");
                return;
            }

            try
            {
                var tables = selectedMergeFiles.Select(file =>
                {
                    if (file.EndsWith(".csv"))
                        return ReadCsvToTable(file);
                    else
                        return LoadExcelAsDataTable(file);
                }).ToList();

                var headers = tables.Select(t => string.Join(",", t.Columns.Cast<DataColumn>().Select(c => c.ColumnName))).Distinct().ToList();
                if (headers.Count > 1)
                {
                    MessageBox.Show("❌ All files must have the same headers.");
                    return;
                }

                DataTable merged = tables[0].Clone();
                foreach (var table in tables)
                    foreach (DataRow row in table.Rows)
                        merged.ImportRow(row);

                // ✅ PASTE THE CLEAN DATE FORMATTING + SORTING LOGIC HERE
                if (merged.Columns.Contains("Date"))
                {
                    // Add temp DateTime column to sort on
                    if (!merged.Columns.Contains("ParsedDate"))
                        merged.Columns.Add("ParsedDate", typeof(DateTime));

                    foreach (DataRow row in merged.Rows)
                    {
                        string rawDate = row["Date"]?.ToString()?.Trim();
                        DateTime parsed;

                        if (string.IsNullOrWhiteSpace(rawDate))
                        {
                            parsed = DateTime.MinValue;
                        }
                        else if (!DateTime.TryParse(rawDate, out parsed))
                        {
                            parsed = DateTime.MinValue;
                        }

                        row["ParsedDate"] = parsed;
                    }

                    // Filter out rows with no valid date (optional but sharp)
                    merged = merged.AsEnumerable()
                        .Where(r => r.Field<DateTime>("ParsedDate") != DateTime.MinValue)
                        .OrderBy(r => r.Field<DateTime>("ParsedDate"))
                        .CopyToDataTable();

                    // Convert parsed date to clean string
                    foreach (DataRow row in merged.Rows)
                    {
                        DateTime d = row.Field<DateTime>("ParsedDate");
                        row["Date"] = d.ToString("dd/MM/yyyy");
                    }

                    // Drop helper column
                    merged.Columns.Remove("ParsedDate");
                }


                using SaveFileDialog saveDialog = new SaveFileDialog
                {
                    Title = "Save Merged File",
                    Filter = "Excel File (*.xlsx)|*.xlsx|CSV File (*.csv)|*.csv",
                    FileName = $"merged_output_{DateTime.Now:yyyyMMdd}"
                };

                if (saveDialog.ShowDialog() == DialogResult.OK)
                {
                    if (saveDialog.FileName.EndsWith(".xlsx"))
                        SaveDataTableToExcel(merged, saveDialog.FileName);
                    else
                        SaveDataTableToCsv(merged, saveDialog.FileName);

                    MessageBox.Show($"✅ Merged and saved:\n{saveDialog.FileName}");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ " + ex.Message);
            }
        }

        private void UploadMasterFile(object sender, EventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog { Filter = "Excel and CSV Files|*.xlsx;*.csv" };
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                savedMasterFilePath = ofd.FileName;
                lblMasterFileName.Text = Path.GetFileName(savedMasterFilePath);
            }
        }

        private void SaveMasterFile(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(savedMasterFilePath))
            {
                MessageBox.Show("❌ No master file selected.");
                return;
            }

            try
            {
                DataTable master = LoadFileAsDataTable(savedMasterFilePath);
                string name = $"master_{DateTime.Now:yyyy-MM-dd}.xlsx";
                string destPath = Path.Combine(masterFolder, name);
                SaveDataTableToExcel(master, destPath);

                File.WriteAllText(configPath, destPath);
                savedMasterFilePath = destPath;
                lblMasterFileName.Text = Path.GetFileName(destPath);

                MessageBox.Show("✅ Master file saved:\n" + destPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error saving master: " + ex.Message);
            }
        }

        private void DeleteMasterFile(object sender, EventArgs e)
        {
            if (File.Exists(configPath)) File.Delete(configPath);
            savedMasterFilePath = string.Empty;
            lblMasterFileName.Text = "No file selected";
            MessageBox.Show("🗑️ Master file path deleted.");
        }

        private void SelectConvertFile(object sender, EventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog { Filter = "Excel and CSV Files|*.xlsx;*.csv" };
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                selectedConvertFilePath = ofd.FileName;
                lblConvertFileName.Text = Path.GetFileName(selectedConvertFilePath);
            }
        }

        private void DownloadConvertedFile(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(savedMasterFilePath) || string.IsNullOrEmpty(selectedConvertFilePath))
            {
                MessageBox.Show("⚠️ Master and conversion files must be selected.");
                return;
            }

            DataTable master = LoadFileAsDataTable(savedMasterFilePath);
            DataTable upload = LoadFileAsDataTable(selectedConvertFilePath);

            var addonTables = Directory.GetFiles(addonsFolder, "addons_*.xlsx").Select(LoadFileAsDataTable);
            DataTable combined = master.Clone();

            foreach (DataRow r in master.Rows)
                combined.ImportRow(r);

            foreach (var table in addonTables)
            {
                foreach (DataRow row in table.Rows)
                {
                    if (row.ItemArray.Length == combined.Columns.Count)
                        combined.ImportRow(row);
                }
            }

            DataTable newAddons = GetNewAddOnRows(combined, upload);

            if (newAddons == null || newAddons.Columns.Count == 0 || newAddons.Rows.Count == 0)
            {
                MessageBox.Show("✅ No new add-on entries found.\nNo file will be created.");
                btnDownloadLatestAddon.Enabled = false;
                return;
            }
            else
            {
                btnDownloadLatestAddon.Enabled = true;
            }

            string path = Path.Combine(addonsFolder, $"addons_{DateTime.Now:yyyy-MM-dd_HH-mm-ss}.xlsx");
            SaveDataTableToExcel(newAddons, path);
            MessageBox.Show($"✅ Add-on file saved:\n{path}");
        }


        private void DownloadLatestAddon(object sender, EventArgs e)
        {
            var files = Directory.GetFiles(addonsFolder, "addons_*.xlsx").Where(f => new FileInfo(f).Length > 0).OrderByDescending(f => f).ToList();
            if (!files.Any())
            {
                MessageBox.Show("❌ No add-on files found.");
                return;
            }

            string latest = files.First();

            using SaveFileDialog dlg = new SaveFileDialog()
            {
                Filter = "Excel File (*.xlsx)|*.xlsx",
                FileName = Path.GetFileName(latest)
            };

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                File.Copy(latest, dlg.FileName, true);
                MessageBox.Show("✅ Downloaded latest add-on successfully.");
            }
        }

        private DataTable ReadCsvToTable(string path)
        {
            var dt = new DataTable();
            using var reader = new StreamReader(path);
            var headers = reader.ReadLine().Split(',');
            foreach (var h in headers) dt.Columns.Add(h);
            while (!reader.EndOfStream)
                dt.Rows.Add(reader.ReadLine().Split(','));
            return dt;
        }

        private DataTable LoadExcelAsDataTable(string filePath)
        {
            using var wb = new XLWorkbook(filePath);
            var ws = wb.Worksheet(1);
            var dt = new DataTable();
            bool first = true;

            foreach (var row in ws.RowsUsed())
            {
                if (first)
                {
                    foreach (var cell in row.Cells()) dt.Columns.Add(cell.Value.ToString());
                    first = false;
                }
                else
                {
                    var newRow = dt.NewRow();
                    for (int i = 0; i < dt.Columns.Count; i++)
                        newRow[i] = row.Cell(i + 1).Value.ToString();
                    dt.Rows.Add(newRow);
                }
            }

            return dt;
        }

        private DataTable LoadFileAsDataTable(string filePath)
        {
            if (filePath.EndsWith(".csv")) return ReadCsvToTable(filePath);
            return LoadExcelAsDataTable(filePath);
        }

        private void SaveDataTableToExcel(DataTable dt, string path)
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet1");

            for (int i = 0; i < dt.Columns.Count; i++)
            {
                ws.Cell(1, i + 1).Value = dt.Columns[i].ColumnName;
                ws.Cell(1, i + 1).Style.Font.Bold = true;
            }

            for (int r = 0; r < dt.Rows.Count; r++)
            {
                for (int c = 0; c < dt.Columns.Count; c++)
                {
                    var value = dt.Rows[r][c]?.ToString() ?? "";
                    if (dt.Columns[c].ColumnName.Equals("Date", StringComparison.OrdinalIgnoreCase)
                        && DateTime.TryParse(value, out DateTime date))
                        ws.Cell(r + 2, c + 1).Value = date.ToString("MM/dd/yyyy");
                    else
                        ws.Cell(r + 2, c + 1).Value = value;
                }
            }

            ws.Columns().AdjustToContents();
            wb.SaveAs(path);
        }

        private void SaveDataTableToCsv(DataTable dt, string path)
        {
            using var writer = new StreamWriter(path);
            writer.WriteLine(string.Join(",", dt.Columns.Cast<DataColumn>().Select(col => $"\"{col.ColumnName}\"")));

            foreach (DataRow row in dt.Rows)
            {
                var fields = row.ItemArray.Select(f => $"\"{(f?.ToString().Replace("\"", "\"\"") ?? "")}\"");
                writer.WriteLine(string.Join(",", fields));
            }
        }

        private string NormalizeValue(object val)
        {
            if (val == null)
                return "";

            string str = val.ToString().Trim().ToLowerInvariant(); // removes extra spaces and unifies casing

            // Try parsing as date with multiple possible formats
            string[] formats = { "dd/MM/yyyy", "d/M/yyyy", "MM/dd/yyyy", "M/d/yyyy", "yyyy-MM-dd", "dd-MM-yyyy", "d-M-yyyy" };
            if (DateTime.TryParseExact(str, formats, null, System.Globalization.DateTimeStyles.None, out DateTime dt))
                return dt.ToString("dd/MM/yyyy");  // 👈 unify all dates into dd/MM/yyyy format

            return str;
        }


        private DataTable GetNewAddOnRows(DataTable existing, DataTable upload)
        {
            DataTable result = upload.Clone();
            string[] keyFields = { "Pat F Name", "Pat L Name", "Pat Birthdate", "Date", "Appt Type" };

            foreach (var field in keyFields)
                if (!upload.Columns.Contains(field))
                {
                    MessageBox.Show($"❌ Missing column: {field}");
                    return result;
                }

            // Normalize both existing data and incoming uploaded data
            var existingKeys = new HashSet<string>(
                existing.AsEnumerable().Select(r =>
                    string.Join("||", keyFields.Select(k => NormalizeValue(r[k])))
                )
            );

            foreach (DataRow row in upload.Rows)
            {
                var key = string.Join("||", keyFields.Select(k => NormalizeValue(row[k])));
                if (!existingKeys.Contains(key))
                    result.ImportRow(row);
            }


            if (result.Columns.Contains("Date"))
                foreach (DataRow row in result.Rows)
                    if (DateTime.TryParse(row["Date"]?.ToString(), out var d))
                        row["Date"] = d.ToString("MM/dd/yyyy");

            return result;
        }

        private void LoadSavedMasterFile()
        {
            if (File.Exists(configPath))
            {
                savedMasterFilePath = File.ReadAllText(configPath);
                if (File.Exists(savedMasterFilePath))
                    lblMasterFileName.Text = Path.GetFileName(savedMasterFilePath);
            }
        }
    }
}