using System;
using System.Data;
using System.Runtime.InteropServices;
using System.Windows.Controls;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelEditor
{
    public partial class Form1 : Form
    {
        private string currentFilePath = null;

        public Form1()
        {
            InitializeComponent();
        }

        private void toolOpenFile_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Excel Files|*.xlsx;*.xls";
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    currentFilePath = ofd.FileName;
                    tabControl1.TabPages.Clear(); // clear previous tabs

                    Excel.Application excelApp = null;
                    Excel.Workbook workbook = null;
                    Excel.Worksheet worksheet = null;

                    try
                    {
                        excelApp = new Excel.Application();
                        workbook = excelApp.Workbooks.Open(currentFilePath);

                        // Try to get the sheet named "MAIN"
                        worksheet = null;
                        foreach (Excel.Worksheet ws in workbook.Sheets)
                        {
                            if (ws.Name.Equals("MAIN", StringComparison.OrdinalIgnoreCase))
                            {
                                worksheet = ws;
                                break;
                            }
                            Marshal.ReleaseComObject(ws);
                        }

                        if (worksheet == null)
                        {
                            MessageBox.Show("No worksheet named 'MAIN' found.");
                            return;
                        }

                        Excel.Range usedRange = worksheet.UsedRange;
                        object[,] values = usedRange.Value2;

                        DataTable dt = new DataTable();
                        if (values != null)
                        {
                            int rowCount = values.GetLength(0);
                            int colCount = values.GetLength(1);

                            // First row = headers
                            for (int c = 1; c <= colCount; c++)
                            {
                                string header = values[1, c]?.ToString() ?? $"Column {c}";
                                dt.Columns.Add(header);                                
                            }

                            // Remaining rows = data
                            for (int r = 2; r <= rowCount; r++)
                            {
                                DataRow dr = dt.NewRow();
                                for (int c = 1; c <= colCount; c++)
                                    dr[c - 1] = values[r, c];

                                dt.Rows.Add(dr);
                            }
                        }

                        // Add to TabControl
                        TabPage tab = new TabPage("MAIN");
                        tab.Name = "MAIN";
                        DataGridView dgv = new DataGridView
                        {
                            Dock = DockStyle.Fill,
                            DataSource = dt,
                            AllowUserToAddRows = false,
                            AllowUserToDeleteRows = false,
                            RowHeadersVisible = false,

                            //AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                        };

                        tab.Controls.Add(dgv);
                        tabControl1.TabPages.Add(tab);

                        dgv.Columns["No"].Width = 50;
                        dgv.Columns["Tasks"].Width = 400;
                        dgv.Columns["Start"].Width = 180;
                        dgv.Columns["Due"].Width = 180;
                        dgv.Columns["Assigned"].Width = 180;

                        // Auto-size
                        //dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;

                        // Replace "StartDate" with CalendarColumn
                        if (dgv.Columns.Contains("Start"))
                        {
                            var calCol = new CalendarColumn
                            {
                                DataPropertyName = "Start",
                                HeaderText = "Start"
                            };
                            int index = dgv.Columns["Start"].Index;
                            dgv.Columns.Remove("Start");
                            dgv.Columns.Insert(index, calCol);
                        }
                        if (dgv.Columns.Contains("Due"))
                        {
                            var calCol = new CalendarColumn
                            {
                                DataPropertyName = "Due",
                                HeaderText = "Due"
                            };
                            int index = dgv.Columns["Due"].Index;
                            dgv.Columns.Remove("Due");
                            dgv.Columns.Insert(index, calCol);
                        }
                        // Replace "Status" with a ComboBox
                        if (dgv.Columns.Contains("Status"))
                        {
                            var comboCol = new DataGridViewComboBoxColumn
                            {
                                DataPropertyName = "Status",
                                HeaderText = "Status",
                                FlatStyle = FlatStyle.Flat
                            };
                            comboCol.Items.AddRange("Not Started", "In Progress", "Completed");

                            int index = dgv.Columns["Status"].Index;
                            dgv.Columns.Remove("Status");
                            dgv.Columns.Insert(index, comboCol);
                        }
                        if (dgv.Columns.Contains("Assigned"))
                        {
                            var comboCol = new DataGridViewComboBoxColumn
                            {
                                DataPropertyName = "Assigned",
                                HeaderText = "Assigned",
                                FlatStyle = FlatStyle.Flat
                            };
                            comboCol.Items.AddRange("Jason", "Chee Yong", "Alvin", "Felix", "Jack");

                            int index = dgv.Columns["Assigned"].Index;
                            dgv.Columns.Remove("Assigned");
                            dgv.Columns.Insert(index, comboCol);
                        }
                        // Cleanup
                        Marshal.ReleaseComObject(usedRange);
                        Marshal.ReleaseComObject(worksheet);
                    }
                    finally
                    {
                        if (workbook != null)
                        {
                            workbook.Close(false);
                            Marshal.ReleaseComObject(workbook);
                        }
                        if (excelApp != null)
                        {
                            excelApp.Quit();
                            Marshal.ReleaseComObject(excelApp);
                        }
                    }
                }
            }
        }

        private void tsbtnSaveFile_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(currentFilePath))
            {
                MessageBox.Show("No Excel file is loaded.");
                return;
            }

            if (tabControl1.TabPages.Count == 0)
            {
                MessageBox.Show("No data to save.");
                return;
            }

            // Get the DataGridView from the MAIN tab
            TabPage mainTab = tabControl1.TabPages["MAIN"];
            if (mainTab == null)
            {
                MessageBox.Show("No 'MAIN' tab loaded.");
                return;
            }

            DataGridView dgv = mainTab.Controls[0] as DataGridView;
            if (dgv == null || dgv.DataSource == null)
            {
                MessageBox.Show("No data source found.");
                return;
            }
            // Commit any edits before harvesting DataTable
            if (dgv.IsCurrentCellInEditMode)
                dgv.EndEdit();

            BindingSource bs = dgv.DataSource as BindingSource;
            if (bs != null) bs.EndEdit();

            DataTable dt = (DataTable)dgv.DataSource;

            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;

            try
            {
                excelApp = new Excel.Application();
                workbook = excelApp.Workbooks.Open(currentFilePath);

                foreach (Excel.Worksheet ws in workbook.Sheets)
                {
                    if (ws.Name.Equals("MAIN", StringComparison.OrdinalIgnoreCase))
                    {
                        worksheet = ws;
                        break;
                    }
                    Marshal.ReleaseComObject(ws);
                }
                if (worksheet == null) return;

                worksheet.Cells.ClearContents();

                // Write headers
                for (int c = 0; c < dt.Columns.Count; c++)
                {
                    worksheet.Cells[1, c + 1] = dt.Columns[c].ColumnName;
                }

                // Write all cell values as strings
                for (int r = 0; r < dt.Rows.Count; r++)
                {
                    for (int c = 0; c < dt.Columns.Count; c++)
                    {
                        object val = dt.Rows[r][c];
                        worksheet.Cells[r + 2, c + 1] = val?.ToString() ?? "";
                    }
                }

                workbook.Save();
                MessageBox.Show("Changes saved to Excel!");
            }
            finally
            {
                if (worksheet != null) Marshal.ReleaseComObject(worksheet);
                if (workbook != null)
                {
                    workbook.Close();
                    Marshal.ReleaseComObject(workbook);
                }
                if (excelApp != null)
                {
                    excelApp.Quit();
                    Marshal.ReleaseComObject(excelApp);
                }
            }
        }
        private void Renumber(DataTable dt)
        {
            int[] counters = new int[20]; // supports up to 20 levels deep
            for (int i = 0; i < counters.Length; i++) counters[i] = 0;

            foreach (DataRow row in dt.Rows)
            {
                string current = row["No"].ToString();
                int level = current.Split('.').Length - 1; // depth = number of dots
                counters[level]++;

                // Reset deeper levels
                for (int i = level + 1; i < counters.Length; i++)
                    counters[i] = 0;

                // Build number like "1.2.3"
                string newNo = counters[0].ToString();
                for (int i = 1; i <= level; i++)
                    newNo += "." + counters[i];

                row["No"] = newNo;
            }
        }
        private void tsbtnAddTask_Click(object sender, EventArgs e)
        {
            if (tabControl1.TabPages.Count == 0) return;
            DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            if (dgv == null || dgv.CurrentRow == null) return;

            if (dgv.CurrentRow == null) return;
            var dt = dgv.DataSource as DataTable;
            if (dt == null) return;

            string currentNo = dgv.CurrentRow.Cells["No"].Value?.ToString();
            if (string.IsNullOrEmpty(currentNo)) return;

            // Get parent prefix (everything except last number)
            string[] parts = currentNo.Split('.');
            string prefix = string.Join(".", parts, 0, parts.Length - 1);
            int level = parts.Length;

            // Find max sibling number at this level
            int max = 0;
            foreach (DataRow row in dt.Rows)
            {
                string no = row["No"].ToString();
                string[] rowParts = no.Split('.');
                if (rowParts.Length == level &&
                    (prefix == "" || no.StartsWith(prefix + ".")))
                {
                    if (int.TryParse(rowParts[rowParts.Length-1], out int n) && n > max)
                        max = n;
                }
            }

            // Build new number
            string newNo = (prefix == "" ? "" : prefix + ".") + (max + 1);

            DataRow newRow = dt.NewRow();
            newRow["No"] = newNo;
            newRow["Tasks"] = "New Task";
            newRow["Status"] = "Not Started";
            newRow["Start"] = DateTime.Today.ToString("dd/mm/yy");
            newRow["Due"] = DateTime.Today.ToString("dd/mm/yy");

            // Insert after current row
            int insertIndex = dgv.CurrentRow.Index + 1;
            dt.Rows.InsertAt(newRow, insertIndex);

            Renumber(dt);
            //if (tabControl1.TabPages.Count == 0) return;

            //DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            //if (dgv == null) return;

            //DataTable dt = dgv.DataSource as DataTable;
            //if (dt == null) return;

            //DataRow newRow = dt.NewRow();
            //newRow["Tasks"] = "New Task";           // default name
            //if (dt.Columns.Contains("Start"))
            //    newRow["Start"] = DateTime.Today.ToString("dd/mm/yy");
            //if (dt.Columns.Contains("Status"))
            //    newRow["Status"] = "Not Started";
            //if (dt.Columns.Contains("IndentLevel"))
            //    newRow["IndentLevel"] = 0;              // top-level task

            //dt.Rows.Add(newRow);

            //dgv.CurrentCell = dgv.Rows[dgv.Rows.Count - 1].Cells[0]; // focus new task
            //dgv.BeginEdit(true);
        }

        private void tsbtnAddSubTask_Click(object sender, EventArgs e)
        {
            if (tabControl1.TabPages.Count == 0) return;
            DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            if (dgv == null || dgv.CurrentRow == null) return;

            if (dgv.CurrentRow == null) return;
            var dt = dgv.DataSource as DataTable;
            if (dt == null) return;

            string parentNo = dgv.CurrentRow.Cells["No"].Value?.ToString();
            if (string.IsNullOrEmpty(parentNo)) return;

            // Find max child number under this parent
            int max = 0;
            foreach (DataRow row in dt.Rows)
            {
                string no = row["No"].ToString();
                if (no.StartsWith(parentNo + "."))
                {
                    string[] parts = no.Split('.');
                    if (int.TryParse(parts[parts.Length - 1], out int n) && n > max)
                        max = n;
                }
            }

            // Build new child number
            string newNo = parentNo + "." + (max + 1);

            DataRow newRow = dt.NewRow();
            newRow["No"] = newNo;
            newRow["Tasks"] = "New Task";
            newRow["Status"] = "Not Started";
            newRow["Start"] = DateTime.Today.ToString("dd/mm/yy");
            newRow["Due"] = DateTime.Today.ToString("dd/mm/yy");

            // Insert after parent and all its children
            int insertIndex = dgv.CurrentRow.Index + 1;
            for (int i = insertIndex; i < dt.Rows.Count; i++)
            {
                string no = dt.Rows[i]["No"].ToString();
                if (!no.StartsWith(parentNo + ".")) break;
                insertIndex++;
            }

            dt.Rows.InsertAt(newRow, insertIndex);
            Renumber(dt);

            //if (tabControl1.TabPages.Count == 0) return;
            //DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            //if (dgv == null || dgv.CurrentRow == null) return;

            //DataTable dt = dgv.DataSource as DataTable;
            //if (dt == null) return;

            //int rowIndex = dgv.CurrentRow.Index;
            //DataRow newRow = dt.NewRow();
            //newRow["Tasks"] = "New Subtask";
            //newRow["Start"] = DateTime.Today.ToString("dd/mm/yy");
            //newRow["Status"] = "Not Started";

            //// Set indent = parent row + 1
            //newRow["IndentLevel"] = Convert.ToInt32(dgv.CurrentRow.Cells["IndentLevel"].Value) + 1;

            //dt.Rows.InsertAt(newRow, rowIndex + 1);
            //dgv.CurrentCell = dgv.Rows[rowIndex + 1].Cells[0];
            //dgv.BeginEdit(true);
        }

        private void tsbtnDeleteTask_Click(object sender, EventArgs e)
        {
            if (tabControl1.TabPages.Count == 0) return;
            DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            if (dgv == null || dgv.CurrentRow == null) return;

            if (dgv.CurrentRow == null) return;
            var dt = dgv.DataSource as DataTable;
            if (dt == null) return;

            string parentNo = dgv.CurrentRow.Cells["No"].Value?.ToString();
            if (string.IsNullOrEmpty(parentNo)) return;

            // Delete parent and all descendants
            for (int i = dt.Rows.Count - 1; i >= 0; i--)
            {
                string no = dt.Rows[i]["No"].ToString();
                if (no == parentNo || no.StartsWith(parentNo + "."))
                    dt.Rows.RemoveAt(i);
            }
            Renumber(dt);

            //if (tabControl1.TabPages.Count == 0) return;
            //DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            //if (dgv == null || dgv.CurrentRow == null) return;

            //DataTable dt = dgv.DataSource as DataTable;
            //if (dt == null) return;

            //int rowIndex = dgv.CurrentRow.Index;
            //int indent = Convert.ToInt32(dgv.CurrentRow.Cells["IndentLevel"].Value);

            //// Remove the task and all subtasks
            //int deleteCount = 1;
            //for (int i = rowIndex + 1; i < dt.Rows.Count; i++)
            //{
            //    int nextIndent = Convert.ToInt32(dt.Rows[i]["IndentLevel"]);
            //    if (nextIndent > indent)
            //        deleteCount++;
            //    else
            //        break;
            //}

            //for (int i = 0; i < deleteCount; i++)
            //    dt.Rows.RemoveAt(rowIndex);
        }

        private void tsbtnDemote_Click(object sender, EventArgs e)
        {
            if (tabControl1.TabPages.Count == 0) return;
            DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            if (dgv == null || dgv.CurrentRow == null) return;
            
            if (dgv.CurrentRow == null) return;
            var dt = dgv.DataSource as DataTable;
            if (dt == null) return;

            int rowIndex = dgv.CurrentRow.Index;
            if (rowIndex <= 0) return; // can’t demote first row (no parent above)

            string prevNo = dgv.Rows[rowIndex - 1].Cells["No"].Value?.ToString();
            if (string.IsNullOrEmpty(prevNo)) return;

            // Make current task a child of the previous row
            string newNo = prevNo + ".1";

            dgv.CurrentRow.Cells["No"].Value = newNo;

            Renumber(dt);
        }

        private void tsbtnPromote_Click(object sender, EventArgs e)
        {
            if (tabControl1.TabPages.Count == 0) return;
            DataGridView dgv = tabControl1.TabPages["MAIN"].Controls[0] as DataGridView;
            if (dgv == null || dgv.CurrentRow == null) return;

            if (dgv.CurrentRow == null) return;
            var dt = dgv.DataSource as DataTable;
            if (dt == null) return;

            string currentNo = dgv.CurrentRow.Cells["No"].Value?.ToString();
            if (string.IsNullOrEmpty(currentNo)) return;

            // Top-level tasks can’t be promoted
            if (!currentNo.Contains(".")) return;

            // Just trim one level off
            string[] parts = currentNo.Split('.');
            string newNo = string.Join(".", parts, 0, parts.Length - 1);

            dgv.CurrentRow.Cells["No"].Value = newNo;

            Renumber(dt);
        }
    }
}
