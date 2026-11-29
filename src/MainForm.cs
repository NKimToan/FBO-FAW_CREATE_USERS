using System;
using System.Collections.Generic;
using System.Data;
using System.Data.Sql;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace FBOCreateUser
{
    public class MainForm : Form
    {
        private const string AUTH_SQL = "SQL Server";
        private const string AUTH_WIN = "Windows";
        private const string COL_STT = "__STT";
        private const string COL_ADMIN = "__ADMIN";
        private const string COL_RESULT = "__RESULT";
        private static readonly Color ErrorBack = Color.FromArgb(255, 228, 225);

        private TextBox txtLogin, txtPassword, txtExcel;
        private ComboBox cboServer, cboAuth, cboDbSys, cboDbApp;
        private Button btnTest, btnRefreshServer, btnBrowse, btnReload, btnCreate, btnClose;
        private CheckBox chkAllAdmin;
        private DataGridView grid, gridGroups;
        private TabControl tabs;
        private TabPage tabUsers, tabGroups;
        private Label lblStatus;

        private ExcelData excelData;          // dữ liệu Excel đang hiển thị (dùng cho bước tạo user)
        // vị trí các cột trong Excel (tự nhận theo tiêu đề)
        private int colUser = 0, colName = 1, colMobile = 2, colEmail = 3;
        private bool running;
        private int colGroup = -1;            // cột "Mã nhóm" ở sheet user
        private ExcelData groupData;          // sheet "Nhóm" (có thể không có)
        private int gColCode = 0, gColName = 1;
        private bool suppressAdminEvent;
        private readonly string configPath;

        public MainForm()
        {
            configPath = Path.Combine(Application.StartupPath, "FBO_CreateUser.config");

            Text = "Tạo thông tin người dùng FBO/FAW";
            Font = new Font("Segoe UI", 10F);
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(920, 692);
            MinimumSize = new Size(900, 640);

            BuildUi();
            FillServers(FindLocalServers());
            LoadSettings();
            if (cboServer.Text.Length == 0 && cboServer.Items.Count > 0) cboServer.SelectedIndex = 0;

            Shown += delegate { AutoLoadExcel(); };
            FormClosing += delegate(object s, FormClosingEventArgs e)
            {
                if (running)
                {
                    MessageBox.Show("Đang tạo user, vui lòng chờ hoàn tất.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    e.Cancel = true;
                    return;
                }
                SaveSettings();
            };
        }

        // ===================================================== GIAO DIỆN
        private void BuildUi()
        {
            SuspendLayout();

            // --- Thanh tiêu đề
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 70;
            header.BackColor = Color.FromArgb(31, 78, 121);
            Controls.Add(header);

            Label lblTitle = new Label();
            lblTitle.Text = "TẠO THÔNG TIN NGƯỜI DÙNG FBO/FAW";
            lblTitle.Font = new Font("Segoe UI", 17F, FontStyle.Bold);
            lblTitle.ForeColor = Color.White;
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(22, 8);
            header.Controls.Add(lblTitle);

            Label lblSub = new Label();
            lblSub.Text = "Tạo nhanh người dùng cho Fast Business Online / Fast Accounting Online từ file Excel";
            lblSub.Font = new Font("Segoe UI", 10F);
            lblSub.ForeColor = Color.FromArgb(225, 235, 245);
            lblSub.AutoSize = true;
            lblSub.Location = new Point(25, 43);
            header.Controls.Add(lblSub);

            // 3 nhóm dùng chung một lưới cột để các ô thẳng hàng và co giãn theo chiều rộng cửa sổ:
            // [nhãn][ô nhập 50%][khoảng][nhãn][ô nhập 50%][khoảng][nút]

            // --- 1. Kết nối SQL Server
            GroupBox grpConn = MakeGroup("1. Kết nối SQL Server", 80, 106);
            TableLayoutPanel t1 = MakeGrid(grpConn, 2);

            TableLayoutPanel serverBox = new TableLayoutPanel();
            serverBox.ColumnCount = 2;
            serverBox.RowCount = 1;
            serverBox.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            serverBox.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 36F));
            serverBox.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            serverBox.Dock = DockStyle.Fill;
            serverBox.Margin = new Padding(0);

            cboServer = new ComboBox();
            cboServer.DropDownStyle = ComboBoxStyle.DropDown;
            cboServer.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            serverBox.Controls.Add(cboServer, 0, 0);

            btnRefreshServer = new Button();
            btnRefreshServer.Text = "↻";
            btnRefreshServer.Size = new Size(32, 28);
            btnRefreshServer.Anchor = AnchorStyles.Right;
            btnRefreshServer.Margin = new Padding(3, 0, 3, 0);
            btnRefreshServer.Click += BtnRefreshServer_Click;
            serverBox.Controls.Add(btnRefreshServer, 1, 0);
            new ToolTip().SetToolTip(btnRefreshServer, "Tìm lại SQL Server trên máy và trong mạng LAN");

            cboAuth = new ComboBox();
            cboAuth.DropDownStyle = ComboBoxStyle.DropDownList;
            cboAuth.Items.AddRange(new object[] { AUTH_SQL, AUTH_WIN });
            cboAuth.SelectedIndex = 0;
            cboAuth.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            cboAuth.SelectedIndexChanged += delegate { UpdateAuthState(); };

            txtLogin = MakeTextBox();
            txtPassword = MakeTextBox();
            txtPassword.UseSystemPasswordChar = true;

            btnTest = new Button();
            btnTest.Text = "Kiểm tra kết nối";
            btnTest.Dock = DockStyle.Fill;
            btnTest.Margin = new Padding(3, 4, 3, 4);
            btnTest.Click += BtnTest_Click;

            t1.Controls.Add(MakeLabel("Server"), 0, 0);
            t1.Controls.Add(serverBox, 1, 0);
            t1.Controls.Add(MakeLabel("Xác thực"), 3, 0);
            t1.Controls.Add(cboAuth, 4, 0);
            t1.Controls.Add(MakeLabel("User"), 0, 1);
            t1.Controls.Add(txtLogin, 1, 1);
            t1.Controls.Add(MakeLabel("Password"), 3, 1);
            t1.Controls.Add(txtPassword, 4, 1);
            t1.Controls.Add(btnTest, 6, 0);
            t1.SetRowSpan(btnTest, 2);

            // --- 2. Database
            GroupBox grpDb = MakeGroup("2. Thông tin Database", 192, 70);
            TableLayoutPanel t2 = MakeGrid(grpDb, 1);
            cboDbSys = MakeDbCombo();
            cboDbApp = MakeDbCombo();
            t2.Controls.Add(MakeLabel("Database Sys"), 0, 0);
            t2.Controls.Add(cboDbSys, 1, 0);
            t2.Controls.Add(MakeLabel("Database App"), 3, 0);
            t2.Controls.Add(cboDbApp, 4, 0);

            // --- 3. File Excel
            GroupBox grpExcel = MakeGroup("3. File Excel danh sách người dùng", 268, 70);
            TableLayoutPanel t3 = MakeGrid(grpExcel, 1);

            TableLayoutPanel excelBox = new TableLayoutPanel();
            excelBox.ColumnCount = 3;
            excelBox.RowCount = 1;
            excelBox.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            excelBox.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112F));
            excelBox.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100F));
            excelBox.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            excelBox.Dock = DockStyle.Fill;
            excelBox.Margin = new Padding(0);

            txtExcel = MakeTextBox();
            excelBox.Controls.Add(txtExcel, 0, 0);

            btnBrowse = new Button();
            btnBrowse.Text = "Chọn file...";
            btnBrowse.Dock = DockStyle.Fill;
            btnBrowse.Margin = new Padding(6, 4, 3, 4);
            btnBrowse.Click += BtnBrowse_Click;
            excelBox.Controls.Add(btnBrowse, 1, 0);

            btnReload = new Button();
            btnReload.Text = "Tải lại";
            btnReload.Dock = DockStyle.Fill;
            btnReload.Margin = new Padding(3, 4, 3, 4);
            btnReload.Click += delegate { LoadExcel(txtExcel.Text.Trim(), true); };
            excelBox.Controls.Add(btnReload, 2, 0);

            t3.Controls.Add(MakeLabel("File Excel"), 0, 0);
            t3.Controls.Add(excelBox, 1, 0);
            t3.SetColumnSpan(excelBox, 6);

            // --- 4. Danh sách user
            Label lblList = new Label();
            lblList.Text = "4. Danh sách người dùng";
            lblList.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            lblList.AutoSize = true;
            lblList.Location = new Point(12, 352);
            Controls.Add(lblList);

            chkAllAdmin = new CheckBox();
            chkAllAdmin.Text = "Chọn tất cả ADMIN";
            chkAllAdmin.AutoSize = true;
            chkAllAdmin.Location = new Point(210, 351);
            chkAllAdmin.CheckedChanged += ChkAllAdmin_CheckedChanged;
            Controls.Add(chkAllAdmin);

            lblStatus = new Label();
            lblStatus.AutoSize = false;
            lblStatus.SetBounds(380, 352, 528, 22);
            lblStatus.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            lblStatus.TextAlign = ContentAlignment.MiddleRight;
            Controls.Add(lblStatus);

            grid = MakeGridView();
            grid.CurrentCellDirtyStateChanged += delegate
            {
                if (grid.IsCurrentCellDirty) grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            grid.CellValueChanged += Grid_CellValueChanged;
            gridGroups = MakeGridView();
            gridGroups.ReadOnly = true;

            tabs = new TabControl();
            tabs.SetBounds(12, 380, 896, 256);
            tabs.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            tabUsers = new TabPage("Người dùng");
            tabGroups = new TabPage("Nhóm sử dụng");
            tabUsers.Controls.Add(grid);
            tabGroups.Controls.Add(gridGroups);
            tabs.TabPages.Add(tabUsers);
            tabs.TabPages.Add(tabGroups);
            Controls.Add(tabs);

            // --- Nút dưới
            btnCreate = new Button();
            btnCreate.Text = "Tạo user";
            btnCreate.SetBounds(680, 646, 110, 34);
            btnCreate.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnCreate.Click += BtnCreate_Click;
            Controls.Add(btnCreate);

            btnClose = new Button();
            btnClose.Text = "Đóng";
            btnClose.SetBounds(798, 646, 110, 34);
            btnClose.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnClose.Click += delegate { Close(); };
            Controls.Add(btnClose);

            CancelButton = btnClose;
            UpdateAuthState();
            ResumeLayout(false);
            PerformLayout();
        }

        // Nhóm có tiêu đề in đậm; các control bên trong vẫn dùng font thường
        private GroupBox MakeGroup(string text, int y, int height)
        {
            GroupBox g = new GroupBox();
            g.Text = text;
            g.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            g.SetBounds(12, y, 896, height);
            g.Padding = new Padding(8, 4, 8, 6);
            g.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            g.ControlAdded += delegate(object s, ControlEventArgs e) { e.Control.Font = Font; };
            Controls.Add(g);
            return g;
        }

        private static DataGridView MakeGridView()
        {
            DataGridView g = new DataGridView();
            g.Dock = DockStyle.Fill;
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.RowHeadersVisible = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.MultiSelect = false;
            g.BackgroundColor = SystemColors.Window;
            g.BorderStyle = BorderStyle.None;
            g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            g.RowTemplate.Height = 26;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(221, 235, 247);
            g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            return g;
        }

        // Lưới 7 cột dùng chung cho các nhóm phía trên
        private static TableLayoutPanel MakeGrid(GroupBox g, int rows)
        {
            TableLayoutPanel t = new TableLayoutPanel();
            t.Dock = DockStyle.Fill;
            t.ColumnCount = 7;
            t.RowCount = rows;
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 118F)); // nhãn trái
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));   // ô nhập trái
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 28F));  // khoảng cách
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 118F)); // nhãn phải
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));   // ô nhập phải
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 20F));  // khoảng cách
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160F)); // nút
            for (int i = 0; i < rows; i++) t.RowStyles.Add(new RowStyle(SizeType.Percent, 100F / rows));
            g.Controls.Add(t);
            return t;
        }

        private static Label MakeLabel(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.AutoSize = true;
            l.Anchor = AnchorStyles.Left;
            l.Margin = new Padding(4, 0, 3, 0);
            return l;
        }

        private static TextBox MakeTextBox()
        {
            TextBox t = new TextBox();
            t.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            return t;
        }

        private static ComboBox MakeDbCombo()
        {
            // Cho phép gõ tay hoặc chọn từ danh sách database sau khi kết nối
            ComboBox c = new ComboBox();
            c.DropDownStyle = ComboBoxStyle.DropDown;
            c.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            c.AutoCompleteSource = AutoCompleteSource.ListItems;
            c.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            return c;
        }

        private void UpdateAuthState()
        {
            bool sqlAuth = cboAuth.Text == AUTH_SQL;
            txtLogin.Enabled = sqlAuth;
            txtPassword.Enabled = sqlAuth;
        }

        private void SetStatus(string text, Color color)
        {
            lblStatus.Text = text;
            lblStatus.ForeColor = color;
        }

        // ===================================================== SQL SERVER
        public string BuildConnectionString(string database)
        {
            SqlConnectionStringBuilder b = new SqlConnectionStringBuilder();
            b.DataSource = cboServer.Text.Trim();
            b.InitialCatalog = string.IsNullOrWhiteSpace(database) ? "master" : database.Trim();
            if (cboAuth.Text == AUTH_WIN)
            {
                b.IntegratedSecurity = true;
            }
            else
            {
                b.UserID = txtLogin.Text.Trim();
                b.Password = txtPassword.Text;
            }
            b.ConnectTimeout = 15;
            b.ApplicationName = "FBO Create User";
            return b.ConnectionString;
        }

        private async void BtnTest_Click(object sender, EventArgs e)
        {
            if (cboServer.Text.Trim().Length == 0)
            {
                MessageBox.Show("Vui lòng nhập Server.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                cboServer.Focus();
                return;
            }
            if (cboAuth.Text == AUTH_SQL && txtLogin.Text.Trim().Length == 0)
            {
                MessageBox.Show("Vui lòng nhập User đăng nhập SQL Server.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtLogin.Focus();
                return;
            }

            string connStr = BuildConnectionString("master");
            btnTest.Enabled = false;
            UseWaitCursor = true;
            try
            {
                List<string> dbs = await Task.Run(() => GetDatabases(connStr));
                FillDbCombo(cboDbSys, dbs);
                FillDbCombo(cboDbApp, dbs);
                GuessDatabases(dbs);
                MessageBox.Show("Kết nối thành công!\r\nĐã tải " + dbs.Count + " database từ server.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Kết nối thất bại:\r\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                UseWaitCursor = false;
                btnTest.Enabled = true;
            }
        }

        private static List<string> GetDatabases(string connStr)
        {
            List<string> list = new List<string>();
            using (SqlConnection cn = new SqlConnection(connStr))
            using (SqlCommand cmd = new SqlCommand(
                "SELECT name FROM sys.databases WHERE database_id > 4 AND state = 0 ORDER BY name", cn))
            {
                cn.Open();
                using (SqlDataReader rd = cmd.ExecuteReader())
                    while (rd.Read()) list.Add(rd.GetString(0));
            }
            return list;
        }

        private static void FillDbCombo(ComboBox cbo, List<string> dbs)
        {
            string current = cbo.Text;
            cbo.BeginUpdate();
            cbo.Items.Clear();
            foreach (string d in dbs) cbo.Items.Add(d);
            cbo.EndUpdate();
            cbo.Text = current;
        }

        // Nếu chưa nhập, gợi ý database có chữ "SYS" / "APP" trong tên
        private void GuessDatabases(List<string> dbs)
        {
            if (cboDbSys.Text.Trim().Length == 0)
            {
                string s = dbs.FirstOrDefault(d => d.IndexOf("SYS", StringComparison.OrdinalIgnoreCase) >= 0);
                if (s != null) cboDbSys.Text = s;
            }
            if (cboDbApp.Text.Trim().Length == 0)
            {
                string a = dbs.FirstOrDefault(d => d.IndexOf("APP", StringComparison.OrdinalIgnoreCase) >= 0);
                if (a != null) cboDbApp.Text = a;
            }
        }

        // ===================================================== EXCEL
        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "Chọn file Excel danh sách người dùng";
                dlg.Filter = "Excel (*.xlsx)|*.xlsx";
                string cur = txtExcel.Text.Trim();
                if (cur.Length > 0 && File.Exists(cur)) dlg.InitialDirectory = Path.GetDirectoryName(cur);
                else dlg.InitialDirectory = Application.StartupPath;

                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    txtExcel.Text = dlg.FileName;
                    LoadExcel(dlg.FileName, true);
                }
            }
        }

        // Khi mở tool: dùng file lần trước, nếu không có thì lấy file .xlsx đầu tiên cạnh file .exe
        private void AutoLoadExcel()
        {
            string path = txtExcel.Text.Trim();
            if (path.Length == 0 || !File.Exists(path))
            {
                path = Directory.GetFiles(Application.StartupPath, "*.xlsx")
                    .Where(f => !Path.GetFileName(f).StartsWith("~$"))
                    .OrderBy(f => f)
                    .FirstOrDefault();
            }
            if (path == null)
            {
                SetStatus("Chưa chọn file Excel. Bấm \"Chọn file...\" để chọn.", Color.DimGray);
                return;
            }
            txtExcel.Text = path;
            LoadExcel(path, false);
        }

        private void LoadExcel(string path, bool showError)
        {
            if (path.Length == 0 || !File.Exists(path))
            {
                if (showError)
                    MessageBox.Show("Không tìm thấy file Excel:\r\n" + path, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            ExcelData data, grp;
            try
            {
                // Sheet tên "Nhóm" (hoặc "Group") là danh sách nhóm; sheet còn lại đầu tiên là danh sách user
                List<ExcelData> sheets = ExcelReader.ReadAllSheets(path);
                grp = sheets.FirstOrDefault(sh => IsGroupSheet(sh.SheetName));
                data = sheets.FirstOrDefault(sh => sh != grp) ?? sheets[0];
            }
            catch (Exception ex)
            {
                SetStatus("Không đọc được file Excel.", Color.Firebrick);
                MessageBox.Show("Không đọc được file Excel:\r\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            excelData = data;
            groupData = grp;
            BindGrid(data);
        }

        private void BindGrid(ExcelData data)
        {
            suppressAdminEvent = true;
            grid.SuspendLayout();
            grid.Rows.Clear();
            grid.Columns.Clear();

            DataGridViewTextBoxColumn stt = new DataGridViewTextBoxColumn();
            stt.Name = COL_STT;
            stt.HeaderText = "STT";
            stt.ReadOnly = true;
            stt.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            stt.Width = 50;
            stt.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            stt.SortMode = DataGridViewColumnSortMode.NotSortable;
            grid.Columns.Add(stt);

            // Hiển thị đầy đủ các cột trong file Excel
            for (int i = 0; i < data.Headers.Count; i++)
            {
                DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn();
                c.Name = "X" + i;
                c.HeaderText = data.Headers[i];
                c.ReadOnly = true;
                c.SortMode = DataGridViewColumnSortMode.NotSortable;
                c.FillWeight = 100;
                grid.Columns.Add(c);
            }

            DataGridViewCheckBoxColumn admin = new DataGridViewCheckBoxColumn();
            admin.Name = COL_ADMIN;
            admin.HeaderText = "ADMIN";
            admin.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            admin.Width = 70;
            admin.TrueValue = true;
            admin.FalseValue = false;
            admin.SortMode = DataGridViewColumnSortMode.NotSortable;
            grid.Columns.Add(admin);

            DataGridViewTextBoxColumn result = new DataGridViewTextBoxColumn();
            result.Name = COL_RESULT;
            result.HeaderText = "Kết quả";
            result.ReadOnly = true;
            result.SortMode = DataGridViewColumnSortMode.NotSortable;
            result.FillWeight = 130;
            grid.Columns.Add(result);

            // Nhận diện cột theo tiêu đề; không thấy thì lấy theo thứ tự cột A, B, C, D
            colUser = FindCol(data.Headers, 0, "đăng nhập", "username", "user name", "login");
            colName = FindCol(data.Headers, 1, "họ tên", "họ và tên", "full name", "fullname");
            colMobile = FindCol(data.Headers, 2, "sđt", "điện thoại", "mobile", "phone");
            colEmail = FindCol(data.Headers, 3, "email", "e-mail", "mail");
            colGroup = FindCol(data.Headers, -1, "mã nhóm", "nhóm", "group");

            // Mã nhóm đã khai báo ở sheet "Nhóm"
            declaredGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (groupData != null)
            {
                gColCode = FindCol(groupData.Headers, 0, "mã nhóm", "mã", "code");
                gColName = FindCol(groupData.Headers, 1, "tên nhóm", "tên", "name");
                foreach (string[] gr in groupData.Rows)
                    if (Cell(gr, gColCode).Length > 0) declaredGroups.Add(Cell(gr, gColCode));
            }

            Dictionary<string, int> nameCount = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (string[] r in data.Rows)
            {
                string n = Cell(r, colUser);
                if (n.Length == 0) continue;
                int cnt;
                nameCount.TryGetValue(n, out cnt);
                nameCount[n] = cnt + 1;
            }

            int errors = 0;
            int n0 = data.Headers.Count;
            for (int r = 0; r < data.Rows.Count; r++)
            {
                object[] values = new object[n0 + 3];
                values[0] = r + 1;
                for (int i = 0; i < n0; i++) values[i + 1] = data.Rows[r][i];
                values[n0 + 1] = false;
                values[n0 + 2] = "";
                int idx = grid.Rows.Add(values);

                string err = ValidateRow(data.Rows[r], nameCount);
                if (err != null)
                {
                    errors++;
                    DataGridViewRow row = grid.Rows[idx];
                    row.DefaultCellStyle.BackColor = ErrorBack;
                    row.Cells[COL_RESULT].Value = err;
                    row.Cells[COL_RESULT].Style.ForeColor = Color.Firebrick;
                    foreach (DataGridViewCell cell in row.Cells) cell.ToolTipText = err;
                }
            }

            grid.ResumeLayout();
            chkAllAdmin.Checked = false;
            suppressAdminEvent = false;
            BindGroups();
            tabUsers.Text = "Người dùng (" + grid.Rows.Count + ")";
            tabGroups.Text = "Nhóm sử dụng (" + gridGroups.Rows.Count + ")";
            UpdateStatus(CountErrorRows());
        }

        private string ValidateRow(string[] row, Dictionary<string, int> nameCount)
        {
            string name = Cell(row, colUser);
            if (name.Length == 0) return "Thiếu tên đăng nhập";
            if (name.Length > 30) return "Tên đăng nhập dài quá 30 ký tự";
            if (nameCount[name] > 1) return "Tên đăng nhập bị trùng trong file Excel";
            if (Cell(row, colName).Length == 0) return "Thiếu họ tên";
            if (Cell(row, colName).Length > 30) return "Họ tên dài quá 30 ký tự";
            if (Cell(row, colMobile).Length > 32) return "SĐT dài quá 32 ký tự";
            if (Cell(row, colEmail).Length > 128) return "Email dài quá 128 ký tự";
            foreach (string g in UserCreator.SplitList(Cell(row, colGroup)))
                if (!declaredGroups.Contains(g)) return "Mã nhóm " + g + " chưa khai báo ở sheet Nhóm";
            return null;
        }

        // ===================================================== NHÓM SỬ DỤNG
        private HashSet<string> declaredGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private List<GroupRow> groupRows = new List<GroupRow>();

        private static bool IsGroupSheet(string sheetName)
        {
            string n = RemoveAccents(sheetName ?? "").ToLowerInvariant();
            return n.Contains("nhom") || n.Contains("group");
        }

        private static string RemoveAccents(string s)
        {
            StringBuilder sb = new StringBuilder();
            foreach (char c in s.Normalize(NormalizationForm.FormD))
                if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark)
                    sb.Append(c == 'đ' ? 'd' : (c == 'Đ' ? 'D' : c));
            return sb.ToString();
        }

        // Lưới nhóm: Mã nhóm, Tên nhóm (sheet "Nhóm") + Thành viên (gom từ cột "Mã nhóm" của sheet user)
        private void BindGroups()
        {
            gridGroups.Rows.Clear();
            gridGroups.Columns.Clear();
            groupRows = new List<GroupRow>();

            string[] heads = { "STT", "Mã nhóm", "Tên nhóm", "Người sử dụng", "Kết quả" };
            string[] names = { COL_STT, "G_CODE", "G_NAME", "G_USERS", COL_RESULT };
            float[] weights = { 0, 60, 100, 160, 160 };
            for (int i = 0; i < heads.Length; i++)
            {
                DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn();
                c.Name = names[i];
                c.HeaderText = heads[i];
                c.SortMode = DataGridViewColumnSortMode.NotSortable;
                if (i == 0)
                {
                    c.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                    c.Width = 50;
                    c.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                }
                else c.FillWeight = weights[i];
                gridGroups.Columns.Add(c);
            }
            if (groupData == null) return;

            // Thành viên của từng nhóm theo thứ tự dòng trong sheet user
            Dictionary<string, List<string>> members = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> userNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string[] r in excelData.Rows)
            {
                string u = Cell(r, colUser);
                if (u.Length == 0) continue;
                userNames.Add(u);
                foreach (string g in UserCreator.SplitList(Cell(r, colGroup)))
                {
                    List<string> l;
                    if (!members.TryGetValue(g, out l)) { l = new List<string>(); members[g] = l; }
                    if (!l.Contains(u, StringComparer.OrdinalIgnoreCase)) l.Add(u);
                }
            }

            Dictionary<string, int> codeCount = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (string[] r in groupData.Rows)
            {
                string c = Cell(r, gColCode);
                int n;
                codeCount.TryGetValue(c, out n);
                codeCount[c] = n + 1;
            }

            for (int i = 0; i < groupData.Rows.Count; i++)
            {
                string[] r = groupData.Rows[i];
                GroupRow g = new GroupRow();
                g.RowIndex = i;
                g.Code = Cell(r, gColCode);
                g.Name = Cell(r, gColName);
                List<string> m;
                if (members.TryGetValue(g.Code, out m)) g.Members = m;
                groupRows.Add(g);

                int idx = gridGroups.Rows.Add(i + 1, g.Code, g.Name, string.Join(", ", g.Members), "");

                string err = null;
                if (g.Code.Length == 0) err = "Thiếu mã nhóm";
                else if (g.Code.Length > 30) err = "Mã nhóm dài quá 30 ký tự";
                else if (codeCount[g.Code] > 1) err = "Mã nhóm bị trùng trong sheet Nhóm";
                else if (userNames.Contains(g.Code)) err = "Mã nhóm trùng với tên đăng nhập của user";
                else if (g.Name.Length == 0) err = "Thiếu tên nhóm";
                else if (g.Name.Length > 30) err = "Tên nhóm dài quá 30 ký tự";
                if (err != null)
                {
                    DataGridViewRow row = gridGroups.Rows[idx];
                    row.DefaultCellStyle.BackColor = ErrorBack;
                    row.Cells[COL_RESULT].Value = err;
                    row.Cells[COL_RESULT].Style.ForeColor = Color.Firebrick;
                }
            }
        }

        private static int FindCol(List<string> headers, int fallback, params string[] keys)
        {
            for (int i = 0; i < headers.Count; i++)
            {
                string h = headers[i].Normalize(NormalizationForm.FormC).ToLowerInvariant();
                foreach (string k in keys)
                    if (h.Contains(k)) return i;
            }
            return fallback < headers.Count ? fallback : -1;
        }

        private static string Cell(string[] row, int idx)
        {
            return (idx >= 0 && idx < row.Length && row[idx] != null) ? row[idx].Trim() : "";
        }

        private void UpdateStatus(int errors)
        {
            if (excelData == null) return;
            int total = grid.Rows.Count;
            int admins = GetAdminFlags().Count(b => b);
            string msg = total + " user  |  ADMIN: " + admins + "  |  " + gridGroups.Rows.Count + " nhóm";
            if (errors > 0)
            {
                msg += "  |  " + errors + " dòng lỗi (xem cột Kết quả)";
                SetStatus(msg, Color.Firebrick);
            }
            else SetStatus(msg, Color.DarkGreen);
        }

        private int CountErrorRows()
        {
            int n = 0;
            foreach (DataGridViewRow r in grid.Rows)
                if (r.DefaultCellStyle.BackColor == ErrorBack) n++;
            foreach (DataGridViewRow r in gridGroups.Rows)
                if (r.DefaultCellStyle.BackColor == ErrorBack) n++;
            return n;
        }

        // ===================================================== BƯỚC 4: TẠO USER + ADMIN
        private List<UserRow> CollectUsers()
        {
            List<UserRow> list = new List<UserRow>();
            for (int i = 0; i < grid.Rows.Count; i++)
            {
                string[] row = excelData.Rows[i];
                UserRow u = new UserRow();
                u.RowIndex = i;
                u.UserName = Cell(row, colUser);
                u.FullName = Cell(row, colName);
                u.Mobile = Cell(row, colMobile);
                u.Email = Cell(row, colEmail);
                object v = grid.Rows[i].Cells[COL_ADMIN].Value;
                u.IsAdmin = v is bool && (bool)v;
                list.Add(u);
            }
            return list;
        }

        private async void BtnCreate_Click(object sender, EventArgs e)
        {
            grid.EndEdit();
            if (excelData == null || grid.Rows.Count == 0)
            {
                MessageBox.Show("Chưa có user nào trong file Excel.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (cboServer.Text.Trim().Length == 0)
            {
                MessageBox.Show("Vui lòng nhập Server.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                cboServer.Focus();
                return;
            }
            string dbSys = cboDbSys.Text.Trim(), dbApp = cboDbApp.Text.Trim();
            if (dbSys.Length == 0 || dbApp.Length == 0)
            {
                MessageBox.Show("Vui lòng nhập Database Sys và Database App.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            int errors = CountErrorRows();
            if (errors > 0)
            {
                MessageBox.Show("Còn " + errors + " dòng lỗi (tô đỏ). Vui lòng sửa file Excel rồi bấm \"Tải lại\".",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            List<UserRow> users = CollectUsers();
            int admins = users.Count(u => u.IsAdmin);
            string confirm = "Tạo " + users.Count + " user vào Database Sys [" + dbSys + "]" +
                             "\r\nMật khẩu mặc định: " + UserCreator.DefaultPassword + " (user đã tồn tại sẽ không tạo lại)." +
                             "\r\n\r\nMọi user được phân quyền tất cả đơn vị đang dùng (dmdvcs, status = 1)" +
                             "\r\nvào [" + dbApp + "]..sysunitrights, sysunitrights2 (nhóm sử dụng: sysunitrights2).";
            if (admins > 0)
                confirm += "\r\n\r\n" + admins + " user ADMIN: cập nhật admin = 1 trong userinfo, userinfo2.";
            List<GroupRow> groups = groupRows.ToList();
            if (groups.Count > 0)
                confirm += "\r\n\r\nKhai báo " + groups.Count + " nhóm sử dụng (nhóm đã có sẽ được thêm thành viên)" +
                           "\r\nvà tính lại quyền menu cho các user được đưa vào nhóm.";
            confirm += "\r\n\r\nTiếp tục?";
            if (MessageBox.Show(confirm, Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            foreach (DataGridView gv in new DataGridView[] { grid, gridGroups })
                foreach (DataGridViewRow r in gv.Rows)
                {
                    r.Cells[COL_RESULT].Value = "Đang chờ...";
                    r.Cells[COL_RESULT].Style.ForeColor = Color.DimGray;
                }

            string connStr = BuildConnectionString(dbSys);
            int done = 0, total = users.Count;
            Progress<RowResult> progress = new Progress<RowResult>(delegate(RowResult r)
            {
                DataGridViewCell cell = (r.IsGroup ? gridGroups : grid).Rows[r.RowIndex].Cells[COL_RESULT];
                cell.Value = r.Message;
                cell.Style.ForeColor = !r.Ok ? Color.Firebrick
                    : (r.Message.StartsWith("Đã tạo") ? Color.DarkGreen : Color.DimGray);
                if (r.IsGroup)
                    SetStatus("Đang khai báo nhóm...", Color.DarkBlue);
                else
                {
                    done++;
                    SetStatus("Đang tạo user " + done + "/" + total + "...", Color.DarkBlue);
                }
            });

            SetBusy(true);
            try
            {
                CreateSummary s = await Task.Run(() => UserCreator.Run(connStr, dbSys, dbApp, users, groups, progress));

                if (s.RightsError == null)
                {
                    foreach (UserRow u in users)
                    {
                        DataGridViewCell cell = grid.Rows[u.RowIndex].Cells[COL_RESULT];
                        string cur = Convert.ToString(cell.Value);
                        if (cur.StartsWith("Lỗi")) continue;
                        cell.Value = cur + " | Đã phân quyền" + (u.IsAdmin ? " | ADMIN ✓" : "");
                    }
                    foreach (GroupRow g in groups.Where(x => x.Done))
                    {
                        DataGridViewCell cell = gridGroups.Rows[g.RowIndex].Cells[COL_RESULT];
                        cell.Value = Convert.ToString(cell.Value) + " | Đã phân quyền đơn vị";
                    }
                }

                string msg = "Đã tạo mới: " + s.Created + " user" +
                             "\r\nĐã tồn tại (không tạo lại): " + s.Existed +
                             "\r\nLỗi: " + s.Failed;
                if (groups.Count > 0)
                {
                    msg += "\r\n\r\nNhóm: tạo mới " + s.GroupsCreated + ", cập nhật " + s.GroupsUpdated + ", lỗi " + s.GroupsFailed +
                           "\r\nTính lại quyền menu: " + s.RightsRecalculated + " user";
                    if (s.RecalcErrors.Count > 0)
                        msg += "\r\nLỗi tính lại quyền:\r\n  " + string.Join("\r\n  ", s.RecalcErrors);
                }
                if (s.RightsError == null)
                {
                    msg += "\r\n\r\nsysunitrights: thêm " + s.UnitRightsInserted + " dòng" +
                           (s.UnitRights2Inserted >= 0 ? "\r\nsysunitrights2: thêm " + s.UnitRights2Inserted + " dòng" : "\r\nKhông có bảng sysunitrights2") +
                           "\r\nvsysunitrights: " + s.VRightsInfo;
                    if (s.VRightsInserted + s.VRightsUpdated + s.VRightsDeleted > 0)
                        msg += "\r\n   thêm " + s.VRightsInserted + ", sửa " + s.VRightsUpdated +
                               ", xóa dòng sai (ma_dvcs NULL) " + s.VRightsDeleted;
                    if (s.AdminUsers > 0)
                        msg += "\r\n\r\nADMIN: userinfo " + s.AdminUpdated + " dòng, userinfo2 " + s.AdminUpdated2 + " dòng";
                }
                else
                    msg += "\r\n\r\nLỗi khi phân quyền / cập nhật ADMIN (đã hoàn tác toàn bộ phần này):\r\n" + s.RightsError;

                bool ok = s.Failed == 0 && s.RightsError == null && s.GroupsFailed == 0 && s.RecalcErrors.Count == 0;
                SetStatus(ok ? "Hoàn tất." : "Hoàn tất, có lỗi - xem cột Kết quả.", ok ? Color.DarkGreen : Color.Firebrick);
                MessageBox.Show(msg, Text, MessageBoxButtons.OK, ok ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                foreach (DataGridView gv in new DataGridView[] { grid, gridGroups })
                    foreach (DataGridViewRow r in gv.Rows)
                        if ((r.Cells[COL_RESULT].Value as string) == "Đang chờ...") r.Cells[COL_RESULT].Value = "";
                SetStatus("Không thực hiện được.", Color.Firebrick);
                MessageBox.Show(ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void SetBusy(bool busy)
        {
            running = busy;
            UseWaitCursor = busy;
            foreach (Control c in new Control[] { btnCreate, btnTest, btnRefreshServer, btnBrowse, btnReload, chkAllAdmin })
                c.Enabled = !busy;
            grid.ReadOnly = busy;
            if (!busy)
            {
                // ReadOnly của lưới ghi đè từng cột -> trả lại cột ADMIN cho phép tick
                foreach (DataGridViewColumn col in grid.Columns) col.ReadOnly = col.Name != COL_ADMIN;
            }
        }

        // ===================================================== TÌM SQL SERVER
        // Đọc các instance SQL Server cài trên máy từ registry (nhanh, không cần SQL Browser)
        private static List<string> FindLocalServers()
        {
            List<string> list = new List<string>();
            string machine = Environment.MachineName;
            foreach (RegistryView view in new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (RegistryKey hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (RegistryKey k = hklm.OpenSubKey(@"SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL"))
                    {
                        if (k == null) continue;
                        foreach (string inst in k.GetValueNames())
                        {
                            string name = inst.Equals("MSSQLSERVER", StringComparison.OrdinalIgnoreCase)
                                ? machine : machine + "\\" + inst;
                            if (!list.Contains(name, StringComparer.OrdinalIgnoreCase)) list.Add(name);
                        }
                    }
                }
                catch { /* không có quyền đọc registry thì bỏ qua */ }
            }
            return list;
        }

        // Dò SQL Server trong mạng LAN (cần dịch vụ SQL Browser, mất vài giây)
        private static List<string> FindNetworkServers()
        {
            List<string> list = new List<string>();
            try
            {
                DataTable t = SqlDataSourceEnumerator.Instance.GetDataSources();
                foreach (DataRow r in t.Rows)
                {
                    string server = Convert.ToString(r["ServerName"]);
                    string inst = Convert.ToString(r["InstanceName"]);
                    if (server.Length == 0) continue;
                    list.Add(inst.Length > 0 ? server + "\\" + inst : server);
                }
            }
            catch { }
            return list;
        }

        private void FillServers(IEnumerable<string> servers)
        {
            string current = cboServer.Text;
            foreach (string s in servers)
            {
                bool found = false;
                foreach (object o in cboServer.Items)
                    if (string.Equals(o.ToString(), s, StringComparison.OrdinalIgnoreCase)) { found = true; break; }
                if (!found) cboServer.Items.Add(s);
            }
            cboServer.Text = current;
        }

        private async void BtnRefreshServer_Click(object sender, EventArgs e)
        {
            btnRefreshServer.Enabled = false;
            UseWaitCursor = true;
            SetStatus("Đang tìm SQL Server...", Color.DarkBlue);
            try
            {
                List<string> local = FindLocalServers();
                FillServers(local);
                List<string> net = await Task.Run(() => FindNetworkServers());
                FillServers(net);
                SetStatus("Tìm thấy " + cboServer.Items.Count + " SQL Server. Bấm mũi tên ở ô Server để chọn.", Color.DarkGreen);
                if (cboServer.Text.Length == 0 && cboServer.Items.Count > 0) cboServer.SelectedIndex = 0;
                cboServer.DroppedDown = cboServer.Items.Count > 0;
            }
            finally
            {
                UseWaitCursor = false;
                btnRefreshServer.Enabled = true;
            }
        }

        /// <summary>Danh sách đánh dấu ADMIN theo thứ tự dòng trong Excel.</summary>
        public List<bool> GetAdminFlags()
        {
            List<bool> list = new List<bool>();
            foreach (DataGridViewRow r in grid.Rows)
            {
                object v = r.Cells[COL_ADMIN].Value;
                list.Add(v is bool && (bool)v);
            }
            return list;
        }

        private void Grid_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (suppressAdminEvent || e.RowIndex < 0) return;
            if (grid.Columns[e.ColumnIndex].Name != COL_ADMIN) return;

            List<bool> flags = GetAdminFlags();
            suppressAdminEvent = true;
            chkAllAdmin.Checked = flags.Count > 0 && flags.All(b => b);
            suppressAdminEvent = false;
            UpdateStatus(CountErrorRows());
        }

        private void ChkAllAdmin_CheckedChanged(object sender, EventArgs e)
        {
            if (suppressAdminEvent) return;
            grid.EndEdit();
            suppressAdminEvent = true;
            foreach (DataGridViewRow r in grid.Rows) r.Cells[COL_ADMIN].Value = chkAllAdmin.Checked;
            suppressAdminEvent = false;
            UpdateStatus(CountErrorRows());
        }

        // ===================================================== LƯU CẤU HÌNH (không lưu mật khẩu)
        private void LoadSettings()
        {
            try
            {
                if (!File.Exists(configPath)) return;
                foreach (string line in File.ReadAllLines(configPath, Encoding.UTF8))
                {
                    int p = line.IndexOf('=');
                    if (p <= 0) continue;
                    string key = line.Substring(0, p).Trim();
                    string val = line.Substring(p + 1).Trim();
                    switch (key)
                    {
                        case "Server": cboServer.Text = val; break;
                        case "Auth": if (cboAuth.Items.Contains(val)) cboAuth.SelectedItem = val; break;
                        case "Login": txtLogin.Text = val; break;
                        case "DbSys": cboDbSys.Text = val; break;
                        case "DbApp": cboDbApp.Text = val; break;
                        case "Excel": txtExcel.Text = val; break;
                    }
                }
                UpdateAuthState();
            }
            catch { /* bỏ qua file cấu hình lỗi */ }
        }

        private void SaveSettings()
        {
            try
            {
                string[] lines = new string[]
                {
                    "Server=" + cboServer.Text.Trim(),
                    "Auth=" + cboAuth.Text,
                    "Login=" + txtLogin.Text.Trim(),
                    "DbSys=" + cboDbSys.Text.Trim(),
                    "DbApp=" + cboDbApp.Text.Trim(),
                    "Excel=" + txtExcel.Text.Trim()
                };
                File.WriteAllLines(configPath, lines, Encoding.UTF8);
            }
            catch { /* thư mục chỉ đọc thì bỏ qua */ }
        }
    }
}
