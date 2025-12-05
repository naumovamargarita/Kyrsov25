using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using ClosedXML.Excel;
using MySql.Data.MySqlClient;
using Xceed.Words.NET;

namespace OBDII
{
    // --------- Theme colors -------------
    public static class Theme
    {
        public static Color DarkBackground = ColorTranslator.FromHtml("#1A1A1A"); // Темний фон
        public static Color DarkPanel = ColorTranslator.FromHtml("#2B2B2B");
        public static Color AccentGreen = ColorTranslator.FromHtml("#C2F8CB"); // Салатовий
        public static Color AccentPurple = ColorTranslator.FromHtml("#BCB6FF"); // Фіолетовий
        public static Color TextLight = Color.WhiteSmoke;
    }

    // --------- Data access -------------

    public static class DataAccess
    {
        public static string ConnectionString = "server=localhost;user=root;password=3352;database=avto_diagnos;port=3307;Charset=utf8;";

        public static DataTable Query(string sql, Dictionary<string, object> pars = null)
        {
            var dt = new DataTable();
            using (var conn = new MySqlConnection(ConnectionString))
            using (var cmd = new MySqlCommand(sql, conn))
            {
                if (pars != null)
                    foreach (var p in pars) cmd.Parameters.AddWithValue(p.Key, p.Value);
                using (var da = new MySqlDataAdapter(cmd))
                {
                    da.Fill(dt);
                }
            }
            return dt;
        }

        public static int Execute(string sql, Dictionary<string, object> pars = null)
        {
            using (var conn = new MySqlConnection(ConnectionString))
            using (var cmd = new MySqlCommand(sql, conn))
            {
                if (pars != null)
                    foreach (var p in pars) cmd.Parameters.AddWithValue(p.Key, p.Value);
                conn.Open();
                return cmd.ExecuteNonQuery();
            }
        }

        public static object Scalar(string sql, Dictionary<string, object> pars = null)
        {
            using (var conn = new MySqlConnection(ConnectionString))
            using (var cmd = new MySqlCommand(sql, conn))
            {
                if (pars != null)
                    foreach (var p in pars) cmd.Parameters.AddWithValue(p.Key, p.Value);
                conn.Open();
                return cmd.ExecuteScalar();
            }
        }
    }

    // -------- Iterator pattern for DTC collection --------


    public class DtcCollection : IEnumerable<DiagnosticCode>
    {
        private List<DiagnosticCode> _codes = new List<DiagnosticCode>();
        public void Add(DiagnosticCode c) => _codes.Add(c);
        public IEnumerator<DiagnosticCode> GetEnumerator() => new DtcEnumerator(_codes);
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        private class DtcEnumerator : IEnumerator<DiagnosticCode>
        {
            private List<DiagnosticCode> _list;
            private int pos = -1;
            public DtcEnumerator(List<DiagnosticCode> list) { _list = list; }
            public DiagnosticCode Current => _list[pos];
            object IEnumerator.Current => Current;
            public void Dispose() { }
            public bool MoveNext() { pos++; return pos < _list.Count; }
            public void Reset() { pos = -1; }
        }
    }

    // ---------- Bridge pattern for report exporters ----------

    public interface IReportExporter
    {
        void ExportReport(ReportData data, string filePath);
    }

    public abstract class Report
    {
        protected IReportExporter exporter;
        public Report(IReportExporter exporter) { this.exporter = exporter; }
        public abstract void Generate(ReportData data, string filePath);
    }

    public class SimpleReport : Report
    {
        public SimpleReport(IReportExporter exporter) : base(exporter) { }
        public override void Generate(ReportData data, string filePath)
        {
            exporter.ExportReport(data, filePath);
        }
    }

    public class ExcelExporter : IReportExporter
    {
        public void ExportReport(ReportData data, string filePath)
        {
            using (var sw = new StreamWriter(filePath))
            {
                sw.WriteLine("Автомобіль," + data.VehicleInfo);
                sw.WriteLine("DTC,Кількість");
                foreach (var r in data.Rows)
                    sw.WriteLine($"{r.Key},{r.Value}");
            }
        }
    }

    public class WordExporter : IReportExporter
    {
        public void ExportReport(ReportData data, string filePath)
        {
            using (var sw = new StreamWriter(filePath))
            {
                sw.WriteLine("Звіт\n");
                sw.WriteLine("Автомобіль: " + data.VehicleInfo);
                foreach (var r in data.Rows)
                    sw.WriteLine($"{r.Key} - {r.Value}");
            }
        }
    }

    public class ReportData
    {
        public string VehicleInfo { get; set; }
        public Dictionary<string, int> Rows { get; set; } = new Dictionary<string, int>();
    }

    // ---------- Login form ----------

    public class LoginForm : Form
    {
        private Label lblLogin = new Label();
        private Label lblPass = new Label();
        private TextBox txtLogin = new TextBox();
        private TextBox txtPass = new TextBox();
        private Button btnLogin = new Button();
        private PictureBox btnEye = new PictureBox();
        private Label lblMsg = new Label();
        private PictureBox picLang = new PictureBox();
        private CheckBox chkShowPass = new CheckBox();

        private bool isUkrainian = true;
        private bool isPassVisible = false;

        public LoginForm()
        {
            this.Text = "Діагностика автомобілів - Вхід";
            this.BackColor = Theme.DarkBackground;
            this.Size = new Size(420, 260);
            this.StartPosition = FormStartPosition.CenterScreen;
            InitializeComponents();
            UpdateLanguage();
        }

        void InitializeComponents()
        {
            lblLogin.Location = new Point(40, 38);
            lblLogin.Size = new Size(80, 28);
            lblLogin.ForeColor = Theme.TextLight;
            lblLogin.Font = new Font("Garamond", 11);

            txtLogin.Location = new Point(130, 35);
            txtLogin.Width = 210;
            txtLogin.Font = new Font("Garamond", 11);

            lblPass.Location = new Point(40, 78);
            lblPass.Size = new Size(80, 28);
            lblPass.ForeColor = Theme.TextLight;
            lblPass.Font = new Font("Garamond", 11);

            txtPass.Location = new Point(130, 75);
            txtPass.Width = 170;
            txtPass.Font = new Font("Garamond", 11);
            txtPass.UseSystemPasswordChar = true;

            btnEye.Size = new Size(28, 28);
            btnEye.Location = new Point(310, 75);
            btnEye.SizeMode = PictureBoxSizeMode.StretchImage;
            btnEye.Cursor = Cursors.Hand;
            btnEye.Click += (s, e) => SwitchPassVisible();

            // чекбокс "Показувати пароль"
            chkShowPass.AutoSize = true;
            chkShowPass.ForeColor = Theme.TextLight;
            chkShowPass.BackColor = Theme.DarkBackground;
            chkShowPass.Location = new Point(130, 115); // трохи під полем пароля
            chkShowPass.CheckedChanged += (s, e) =>
            {
                txtPass.UseSystemPasswordChar = !chkShowPass.Checked;
            };

            btnLogin.Text = "Увійти";
            btnLogin.Location = new Point(130, 145);
            btnLogin.Size = new Size(170, 36);
            btnLogin.BackColor = Theme.AccentGreen;
            btnLogin.ForeColor = Theme.DarkBackground;
            btnLogin.Font = new Font("Garamond", 11, FontStyle.Bold);
            btnLogin.FlatStyle = FlatStyle.Flat;
            btnLogin.Click += BtnLogin_Click;

            picLang.Size = new Size(32, 32);
            picLang.Location = new Point(370, 20);
            picLang.Cursor = Cursors.Hand;
            picLang.Click += (s, e) => { isUkrainian = !isUkrainian; UpdateLanguage(); };

            lblMsg.Location = new Point(130, 190);
            lblMsg.Size = new Size(210, 30);
            lblMsg.ForeColor = Color.Red;
            lblMsg.Font = new Font("Garamond", 10);

            this.Controls.Add(lblLogin);
            this.Controls.Add(txtLogin);
            this.Controls.Add(lblPass);
            this.Controls.Add(txtPass);
            this.Controls.Add(btnEye);
            this.Controls.Add(chkShowPass);
            this.Controls.Add(btnLogin);
            this.Controls.Add(lblMsg);
            this.Controls.Add(picLang);
        }

        private void SwitchPassVisible()
        {
            isPassVisible = !isPassVisible;
            txtPass.UseSystemPasswordChar = !isPassVisible;
            txtPass.UseSystemPasswordChar = !txtPass.UseSystemPasswordChar;

        }


        private void UpdateLanguage()
        {
            this.Text = isUkrainian ? "Діагностика автомобілів - Вхід" : "Vehicle Diagnostics - Login";
            lblLogin.Text = isUkrainian ? "Логін:" : "Login:";
            lblPass.Text = isUkrainian ? "Пароль:" : "Password:";
            chkShowPass.Text = isUkrainian ? "Показувати пароль" : "Show password";
            btnLogin.Text = isUkrainian ? "Увійти" : "Sign in";
            lblMsg.Text = "";
        }

        private void BtnLogin_Click(object sender, EventArgs e)
        {
            var login = txtLogin.Text.Trim();
            var pass = txtPass.Text;

            string sql = "SELECT id, role FROM users WHERE login=@login AND password=@pass LIMIT 1";
            var dt = DataAccess.Query(sql, new Dictionary<string, object> { { "@login", login }, { "@pass", pass } });
            if (dt.Rows.Count == 1)
            {
                string role = dt.Rows[0]["role"].ToString();
                this.Hide();
                var mainForm = new MainForm(role, isUkrainian);
                mainForm.FormClosed += (s, args) => this.Close();
                mainForm.Show();
            }
            else
            {
                lblMsg.Text = isUkrainian ? "Невірні дані для входу" : "Invalid credentials";
            }
        }
    }

    // --------------- MainForm with role and language switch -----------

    public partial class MainForm : Form
    {
        private string _role;
        private bool _isUkrainian;

        private Panel leftPanel = new Panel();
        private Panel contentPanel = new Panel();

        // Admin
        private Button btnManageRecords = new Button();
        private Button btnVehicles = new Button();
        private Button btnGenerateReport = new Button();

        // Mechanic
        private Button btnDtcCatalog = new Button();
        private Button btnDtcCounts = new Button();
        private Button btnSessions = new Button();

        // Language
        private Button btnLanguageSwitch = new Button();

        public MainForm(string role, bool isUkrainian)
        {
            _role = role;
            _isUkrainian = isUkrainian;
            this.Resize += MainForm_Resize;
            InitializeComponent();
            InitializeLayout();
            UpdateLanguage();
        }
        private void MainForm_Resize(object sender, EventArgs e)
        {
            if (dgv != null)
                dgv.Width = this.ClientSize.Width - 40;
        }
        private void InitializeComponent()
        {
            this.Text = _isUkrainian ? "Діагностика автомобілів - Головна" : "Vehicle Diagnostics - Main";
            this.WindowState = FormWindowState.Maximized;
            this.BackColor = Theme.DarkBackground;
        }

        private void InitializeLayout()
        {
            leftPanel.Dock = DockStyle.Left;
            leftPanel.Width = 220;
            leftPanel.BackColor = Theme.DarkPanel;

            contentPanel.Dock = DockStyle.Fill;
            contentPanel.BackColor = Theme.DarkPanel;

            // Buttons common style
            Action<Button, Color, Color> setupButton = (btn, backcol, forecol) =>
            {
                btn.Dock = DockStyle.Top;
                btn.Height = 50;
                btn.FlatStyle = FlatStyle.Flat;
                btn.BackColor = backcol;
                btn.ForeColor = forecol;
                btn.TextAlign = ContentAlignment.MiddleLeft;
                btn.Padding = new Padding(10, 0, 0, 0);
                btn.Font = new Font("Garamond", 10, FontStyle.Bold);
            };

            // Admin buttons
            setupButton(btnGenerateReport, Theme.AccentPurple, Color.Black);
            setupButton(btnVehicles, Theme.AccentGreen, Color.Black);
            setupButton(btnManageRecords, Theme.AccentPurple, Color.Black);

            // Mechanic buttons
            setupButton(btnDtcCatalog, Theme.AccentPurple, Color.White);
            setupButton(btnDtcCounts, Theme.AccentGreen, Color.Black);
            setupButton(btnSessions, Theme.AccentGreen, Color.Black);
            setupButton(btnSessions, Theme.AccentGreen, Color.Black);
            btnSessions.Text = _isUkrainian ? "Перегляд сесій" : "Sessions";
            btnSessions.Click += BtnSessions_Click;
            leftPanel.Controls.Add(btnSessions);
            // Language button
            btnLanguageSwitch.Text = _isUkrainian ? "EN" : "UA";
            btnLanguageSwitch.Dock = DockStyle.Bottom;
            btnLanguageSwitch.Height = 40;
            btnLanguageSwitch.FlatStyle = FlatStyle.Flat;
            btnLanguageSwitch.BackColor = Theme.AccentPurple;
            btnLanguageSwitch.ForeColor = Color.Black;
            btnLanguageSwitch.Click += BtnLanguageSwitch_Click;

            // Add label for role
            var roleLabel = new Label()
            {
                Text = (_role == "admin")
                    ? (_isUkrainian ? "АДМІНІСТРАТОР" : "ADMINISTRATOR")
                    : (_isUkrainian ? "МЕХАНІК" : "MECHANIC"),
                ForeColor = Theme.TextLight,
                Dock = DockStyle.Top,
                Height = 40,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Garamond", 12, FontStyle.Bold)
            };

            leftPanel.Controls.Add(btnLanguageSwitch);
            if (_role == "admin")
            {
                leftPanel.Controls.Add(btnGenerateReport);
                leftPanel.Controls.Add(btnVehicles);
                leftPanel.Controls.Add(btnManageRecords);
            }
            else
            {
                leftPanel.Controls.Add(btnDtcCounts);
                leftPanel.Controls.Add(btnDtcCatalog);
                leftPanel.Controls.Add(btnSessions);
            }
            leftPanel.Controls.Add(roleLabel);

            this.Controls.Add(contentPanel);
            this.Controls.Add(leftPanel);

            // Default content - DataGridView
            dgv = new DataGridView()
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                ReadOnly = true,
                Font = new Font("Garamond", 9)
            };
            contentPanel.Controls.Add(dgv);

            // Events for buttons
            btnManageRecords.Click += BtnManageRecords_Click;
            btnVehicles.Click += BtnVehicles_Click;
            btnGenerateReport.Click += BtnGenerateReport_Click;

            btnDtcCatalog.Click += BtnDtcCatalog_Click;
            btnDtcCounts.Click += BtnDtcCounts_Click;
            btnSessions.Click += BtnSessions_Click;
        }

        private DataGridView dgv;
        private void BtnSessions_Click(object sender, EventArgs e)
        {
            var sessions = new SessionsControl(_isUkrainian, _role);
            ShowControlInContent(sessions);
        }

        private void BtnLanguageSwitch_Click(object sender, EventArgs e)
        {
            _isUkrainian = !_isUkrainian;
            UpdateLanguage();
        }

        private void UpdateLanguage()
        {
            btnLanguageSwitch.Text = _isUkrainian ? "EN" : "UA";

            btnGenerateReport.Text = _isUkrainian ? "Генерувати звіт" : "Generate Report";
            btnManageRecords.Text = _isUkrainian ? "Редагувати записи" : "Edit Records";
            btnVehicles.Text = _isUkrainian ? "Автомобілі" : "Vehicles";

            btnDtcCatalog.Text = _isUkrainian ? "Каталог кодів DTC" : "DTC Catalog";
            btnDtcCounts.Text = _isUkrainian ? "Кількість помилок" : "Error Counts";
            btnSessions.Text = _isUkrainian ? "Перегляд сесій" : "Sessions";

            // update role label at top of left panel
            ((Label)leftPanel.Controls[leftPanel.Controls.Count - 1]).Text =
                (_role == "admin")
                ? (_isUkrainian ? "АДМІНІСТРАТОР" : "ADMINISTRATOR")
                : (_isUkrainian ? "МЕХАНІК" : "MECHANIC");

            // Refresh currently loaded control if needed
            if (contentPanel.Controls.Count == 1)
            {
                // If user control supports language change, update
                if (contentPanel.Controls[0] is ILanguageAware langAware)
                    langAware.SetLanguage(_isUkrainian);
            }
        }

        private void BtnManageRecords_Click(object sender, EventArgs e)
        {
            var editor = new DiagnosticCodesEditor(_isUkrainian);
            ShowControlInContent(editor);
        }

        private void BtnVehicles_Click(object sender, EventArgs e)
        {
            var viewer = new VehiclesViewer(_isUkrainian, _role);
            ShowControlInContent(viewer);
        }

        private void BtnGenerateReport_Click(object sender, EventArgs e)
        {
            var rg = new ReportGeneratorControl(_isUkrainian);
            ShowControlInContent(rg);
        }

        private void BtnDtcCatalog_Click(object sender, EventArgs e)
        {
            var catalog = new DtcCatalogControl(_isUkrainian);
            ShowControlInContent(catalog);
        }

        private void BtnDtcCounts_Click(object sender, EventArgs e)
        {
            var counts = new DtcCountsControl(_isUkrainian);
            ShowControlInContent(counts);
        }

        private void ShowControlInContent(Control c)
        {
            contentPanel.Controls.Clear();
            c.Dock = DockStyle.Fill;
            contentPanel.Controls.Add(c);
        }
    }

    // Interface for user controls supporting language switching
    public interface ILanguageAware
    {
        void SetLanguage(bool isUkrainian);
    }

    // -------- Admin: Diagnostic Codes Editor ---------

    public class DiagnosticCodesEditor : UserControl, ILanguageAware
    {
        private DataGridView dgv = new DataGridView();
        private Button btnRefresh = new Button();
        private Button btnAdd = new Button();
        private Button btnSave = new Button();
        private bool _isUkrainian;

        public DiagnosticCodesEditor(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            Initialize();
            LoadData();
            SetLanguage(_isUkrainian);
        }

        void Initialize()
        {
            this.BackColor = Theme.DarkPanel;

            var panel = new Panel() { Height = 40, Dock = DockStyle.Top };
            panel.Controls.Add(btnRefresh);
            panel.Controls.Add(btnAdd);
            panel.Controls.Add(btnSave);

            var spacer = new Panel() { Height = 10, Dock = DockStyle.Top, BackColor = this.BackColor };

            dgv.Dock = DockStyle.Top;
            dgv.Height = 400;
            dgv.Dock = DockStyle.Fill; // замість DockStyle.Top і height
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgv.BackgroundColor = Color.White;

            btnRefresh.Dock = DockStyle.Left;
            btnRefresh.Width = 100;
            btnRefresh.Click += (s, e) => LoadData();
            btnRefresh.BackColor = ColorTranslator.FromHtml("#BBBDF6");  // світлий блакитний
            btnRefresh.ForeColor = Theme.DarkBackground;
            btnRefresh.FlatStyle = FlatStyle.Flat;

            btnAdd.Dock = DockStyle.Left;
            btnAdd.Width = 100;
            btnAdd.Click += BtnAdd_Click;
            btnAdd.BackColor = Theme.AccentGreen;            // зелена «Додати»
            btnAdd.ForeColor = Theme.DarkBackground;
            btnAdd.FlatStyle = FlatStyle.Flat;

            btnSave.Dock = DockStyle.Left;
            btnSave.Width = 130;
            btnSave.Click += BtnSave_Click;
            btnSave.BackColor = Theme.AccentPurple;          // наприклад, фіолетова «Зберегти»
            btnSave.ForeColor = Color.Black;
            btnSave.FlatStyle = FlatStyle.Flat;


            this.Controls.Add(dgv);
            this.Controls.Add(panel);
            this.Controls.Add(spacer);
            

        }

        public void SetLanguage(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            btnRefresh.Text = _isUkrainian ? "Оновити" : "Refresh";
            btnAdd.Text = _isUkrainian ? "Додати" : "Add";
            btnSave.Text = _isUkrainian ? "Зберегти зміни" : "Save changes";

            dgv.Columns[0].HeaderText = _isUkrainian ? "ID" : "ID";
            dgv.Columns[1].HeaderText = _isUkrainian ? "Назва" : "Name";
            dgv.Columns[2].HeaderText = _isUkrainian ? "Опис" : "Description";
            dgv.Columns[3].HeaderText = _isUkrainian ? "Можлива причина" : "Possible cause";
        }

        void LoadData()
        {
            var dt = DataAccess.Query("SELECT code_id, code_name, code_description, code_possible FROM diagnostic_code");
            dgv.DataSource = dt;
            if (dgv.Columns.Contains("code_id"))
                dgv.Columns["code_id"].Visible = false;
            if (dgv.Columns.Count >= 4)
            {
                dgv.Columns[0].ReadOnly = true;
                dgv.Columns[1].ReadOnly = false;
                dgv.Columns[2].ReadOnly = false;
                dgv.Columns[3].ReadOnly = false;
                SetLanguage(_isUkrainian);
            }
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            var f = new AddCodeForm(_isUkrainian);
            f.CodeAdded += (s, ev) => LoadData();
            f.ShowDialog();
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            var dt = (DataTable)dgv.DataSource;

            foreach (DataRow row in dt.Rows)
            {
                if (row.RowState == DataRowState.Modified)
                {
                    string sql = "UPDATE diagnostic_code SET code_name=@name, code_description=@desc, code_possible=@poss WHERE code_id=@id";
                    DataAccess.Execute(sql, new Dictionary<string, object> {
                        {"@name", row["code_name"]},
                        {"@desc", row["code_description"]},
                        {"@poss", row["code_possible"]},
                        {"@id", row["code_id"]}
                    });
                }
            }
            MessageBox.Show(_isUkrainian ? "Збережено" : "Saved");
            LoadData();
        }
    }

    public class AddCodeForm : Form
    {
        public event EventHandler CodeAdded;

        private TextBox txtName = new TextBox();
        private TextBox txtDesc = new TextBox();
        private TextBox txtPoss = new TextBox();
        private Button btnOk = new Button();

        private bool _isUkrainian;

        public AddCodeForm(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Size = new Size(400, 300);
            this.BackColor = Theme.DarkBackground;

            InitializeComponents();
            SetLanguage(_isUkrainian);
        }

        private void InitializeComponents()
        {
            txtName.Top = 20; txtName.Left = 20; txtName.Width = 340;
            txtDesc.Top = 60; txtDesc.Left = 20; txtDesc.Width = 340;
            txtPoss.Top = 100; txtPoss.Left = 20; txtPoss.Width = 340;

            btnOk.Top = 140;
            btnOk.Left = 20;
            btnOk.Width = 100;
            btnOk.Height = 45;
            btnOk.Top = txtPoss.Top + txtPoss.Height + 16;
            btnOk.BackColor = Theme.AccentGreen;
            btnOk.ForeColor = Theme.DarkBackground;
            btnOk.FlatStyle = FlatStyle.Flat;
            btnOk.Click += BtnOk_Click;

            this.Controls.Add(txtName);
            this.Controls.Add(txtDesc);
            this.Controls.Add(txtPoss);
            this.Controls.Add(btnOk);

            SetPlaceholder(txtName, _isUkrainian ? "Назва" : "Name");
            SetPlaceholder(txtDesc, _isUkrainian ? "Опис" : "Description");
            SetPlaceholder(txtPoss, _isUkrainian ? "Можлива причина" : "Possible cause");
        }

        public static void SetPlaceholder(TextBox tb, string placeholder)
        {
            tb.ForeColor = Color.Gray;
            tb.Text = placeholder;

            tb.GotFocus += (s, e) =>
            {
                if (tb.ForeColor == Color.Gray)
                {
                    tb.Text = "";
                    tb.ForeColor = Color.Black;
                }
            };

            tb.LostFocus += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(tb.Text))
                {
                    tb.ForeColor = Color.Gray;
                    tb.Text = placeholder;
                }
            };
        }

        public void SetLanguage(bool isUkrainian)
        {
            btnOk.Text = isUkrainian ? "Додати" : "Add";
            if (txtName.ForeColor == Color.Gray) txtName.Text = isUkrainian ? "Назва" : "Name";
            if (txtDesc.ForeColor == Color.Gray) txtDesc.Text = isUkrainian ? "Опис" : "Description";
            if (txtPoss.ForeColor == Color.Gray) txtPoss.Text = isUkrainian ? "Можлива причина" : "Possible cause";
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            string name = txtName.ForeColor == Color.Gray ? "" : txtName.Text.Trim();
            string desc = txtDesc.ForeColor == Color.Gray ? "" : txtDesc.Text.Trim();
            string poss = txtPoss.ForeColor == Color.Gray ? "" : txtPoss.Text.Trim();

            if (string.IsNullOrEmpty(name))
            {
                MessageBox.Show(_isUkrainian ? "Введіть назву коду" : "Enter code name");
                return;
            }
            string checkSql = "SELECT COUNT(*) FROM diagnostic_code WHERE code_name=@name";
            object found = DataAccess.Scalar(checkSql, new Dictionary<string, object> { { "@name", name } });
            if (Convert.ToInt32(found) > 0)
            {
                MessageBox.Show(_isUkrainian ? "Такий код вже існує!" : "This DTC already exists!");
                return;
            }
            string sql = "INSERT INTO diagnostic_code(code_name, code_description, code_possible) VALUES(@n,@d,@p)";
            DataAccess.Execute(sql, new Dictionary<string, object> {
                { "@n", name },
                { "@d", desc },
                { "@p", poss }
            });

            CodeAdded?.Invoke(this, EventArgs.Empty);
            this.Close();
        }
    }

    public class AddVehicleForm : Form
    {
        public event EventHandler VehicleAdded;

        private TextBox txtVin = new TextBox();
        private TextBox txtMake = new TextBox();
        private TextBox txtModel = new TextBox();
        private TextBox txtYear = new TextBox();
        private Button btnOk = new Button();
        private TextBox txtOwnerFirstName = new TextBox();
        private TextBox txtOwnerLastName = new TextBox();
        private TextBox txtOwnerPhone = new TextBox();
        private bool _isUkrainian;

        public AddVehicleForm(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Size = new Size(600, 500);
            this.BackColor = Theme.DarkBackground;

            InitializeComponents();
            SetLanguage(_isUkrainian);
        }

        private void InitializeComponents()
        {
            txtVin.Top = 20; txtVin.Left = 20; txtVin.Width = 340;
            txtMake.Top = 60; txtMake.Left = 20; txtMake.Width = 340;
            txtModel.Top = 100; txtModel.Left = 20; txtModel.Width = 340;
            txtYear.Top = 140; txtYear.Left = 20; txtYear.Width = 340;
            txtOwnerFirstName.Top = 180; txtOwnerFirstName.Left = 20; txtOwnerFirstName.Width = 340;
            txtOwnerLastName.Top = 220; txtOwnerLastName.Left = 20; txtOwnerLastName.Width = 340;
            txtOwnerPhone.Top = 260; txtOwnerPhone.Left = 20; txtOwnerPhone.Width = 340;

            btnOk.Top = txtOwnerPhone.Top + txtOwnerPhone.Height + 15;
            btnOk.Left = 20;
            btnOk.Width = 100;
            btnOk.Height = 45;
            btnOk.Text = _isUkrainian ? "Додати авто" : "Add vehicle";
            btnOk.BackColor = Theme.AccentGreen;
            btnOk.ForeColor = Theme.DarkBackground;
            btnOk.FlatStyle = FlatStyle.Flat;
            btnOk.Click += BtnOk_Click;

            this.Controls.Add(txtVin);
            this.Controls.Add(txtMake);
            this.Controls.Add(txtModel);
            this.Controls.Add(txtYear);
            this.Controls.Add(txtOwnerFirstName);
            this.Controls.Add(txtOwnerLastName);
            this.Controls.Add(txtOwnerPhone);
            this.Controls.Add(btnOk);

            SetPlaceholder(txtVin, _isUkrainian ? "VIN" : "VIN");
            SetPlaceholder(txtMake, _isUkrainian ? "Виробник" : "Make");
            SetPlaceholder(txtModel, _isUkrainian ? "Модель" : "Model");
            SetPlaceholder(txtYear, _isUkrainian ? "Рік" : "Year");
            SetPlaceholder(txtOwnerFirstName, _isUkrainian ? "Ім'я власника" : "Owner's First Name");
            SetPlaceholder(txtOwnerLastName, _isUkrainian ? "Прізвище власника" : "Owner's Last Name");
            SetPlaceholder(txtOwnerPhone, _isUkrainian ? "Телефон власника" : "Owner's Phone");
        }

        public static void SetPlaceholder(TextBox tb, string placeholder)
        {
            tb.ForeColor = Color.Gray;
            tb.Text = placeholder;

            tb.GotFocus += (s, e) =>
            {
                if (tb.ForeColor == Color.Gray)
                {
                    tb.Text = "";
                    tb.ForeColor = Color.Black;
                }
            };

            tb.LostFocus += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(tb.Text))
                {
                    tb.ForeColor = Color.Gray;
                    tb.Text = placeholder;
                }
            };
        }

        public void SetLanguage(bool isUkrainian)
        {
            btnOk.Text = isUkrainian ? "Додати авто" : "Add vehicle";
            if (txtVin.ForeColor == Color.Gray) txtVin.Text = isUkrainian ? "VIN" : "VIN";
            if (txtMake.ForeColor == Color.Gray) txtMake.Text = isUkrainian ? "Виробник" : "Make";
            if (txtModel.ForeColor == Color.Gray) txtModel.Text = isUkrainian ? "Модель" : "Model";
            if (txtYear.ForeColor == Color.Gray) txtYear.Text = isUkrainian ? "Рік" : "Year";
            if (txtOwnerFirstName.ForeColor == Color.Gray) txtOwnerFirstName.Text = _isUkrainian ? "Ім'я власника" : "Owner's First Name";
            if (txtOwnerLastName.ForeColor == Color.Gray) txtOwnerLastName.Text = isUkrainian ? "Прізвище власника" : "Owner's Last Name";
            if (txtOwnerPhone.ForeColor == Color.Gray) txtOwnerPhone.Text = isUkrainian ? "Номер телефону" : "Number phone";
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            string vin = txtVin.ForeColor == Color.Gray ? "" : txtVin.Text.Trim();
            string make = txtMake.ForeColor == Color.Gray ? "" : txtMake.Text.Trim();
            string model = txtModel.ForeColor == Color.Gray ? "" : txtModel.Text.Trim();
            string yearStr = txtYear.ForeColor == Color.Gray ? "" : txtYear.Text.Trim();
            string ownerFirstName = txtOwnerFirstName.ForeColor == Color.Gray ? "" : txtOwnerFirstName.Text.Trim();
            string ownerLastName = txtOwnerLastName.ForeColor == Color.Gray ? "" : txtOwnerLastName.Text.Trim();
            string ownerPhone = txtOwnerPhone.ForeColor == Color.Gray ? "" : txtOwnerPhone.Text.Trim();


            if (string.IsNullOrEmpty(vin) || string.IsNullOrEmpty(make) || string.IsNullOrEmpty(model) || string.IsNullOrEmpty(yearStr))
            {
                MessageBox.Show(_isUkrainian ? "Заповніть всі поля" : "Fill all fields");
                return;
            }

            if (!int.TryParse(yearStr, out int year))
            {
                MessageBox.Show(_isUkrainian ? "Рік має бути числом" : "Year must be a number");
                return;
            }
            string checkSql = "SELECT COUNT(*) FROM vehicles WHERE vin=@vin";
            object found = DataAccess.Scalar(checkSql, new Dictionary<string, object> { { "@vin", vin } });
            if (Convert.ToInt32(found) > 0)
            {
                MessageBox.Show(_isUkrainian ? "Такий VIN вже існує!" : "This VIN already exists!");
                return;
            }
            string sql = "INSERT INTO vehicles (vin, make, model, year, owner_first_name, owner_last_name, owner_phone) VALUES (@vin, @make, @model, @year, @ownerFirstName, @ownerLastName, @ownerPhone)";
            DataAccess.Execute(sql, new Dictionary<string, object> {
    { "@vin", vin },
    { "@make", make },
    { "@model", model },
    { "@year", year },
    { "@ownerFirstName", ownerFirstName },
    { "@ownerLastName", ownerLastName },
    { "@ownerPhone", ownerPhone }
});

            VehicleAdded?.Invoke(this, EventArgs.Empty);
            this.Close();
        }
    }

    // -------- Admin: Vehicles viewer ---------
    public class VehiclesViewer : UserControl, ILanguageAware
    {
        private DataGridView dgv = new DataGridView();
        private Button btnRefresh = new Button();
        private Button btnAdd = new Button();
        private Button btnDelete = new Button();
        private bool _isUkrainian;
        private TextBox txtSearch = new TextBox();
        private CheckBox chkArchived = new CheckBox();
        private string role;


        private void BtnAdd_Click(object sender, EventArgs e)
        {
            var f = new AddVehicleForm(_isUkrainian);
            f.VehicleAdded += (s, ev) => LoadData();
            f.ShowDialog();
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            if (dgv.CurrentRow == null) return;

            string vin = dgv.CurrentRow.Cells["vin"].Value.ToString();
            bool showArchived = chkArchived.Checked;

            if (!showArchived)
            {
                var msg = _isUkrainian
                    ? $"Архівувати авто з VIN {vin}?"
                    : $"Archive vehicle with VIN {vin}?";
                var caption = _isUkrainian ? "Підтвердження" : "Confirmation";

                if (MessageBox.Show(msg, caption, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;

                string sql = "UPDATE vehicles SET is_archived = 1 WHERE vin = @vin";
                DataAccess.Execute(sql, new Dictionary<string, object> { { "@vin", vin } });
            }
            else
            {
                var msg = _isUkrainian
                    ? $"Повернути авто з VIN {vin} з архіву?"
                    : $"Unarchive vehicle with VIN {vin}?";
                var caption = _isUkrainian ? "Підтвердження" : "Confirmation";

                if (MessageBox.Show(msg, caption, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;

                string sql = "UPDATE vehicles SET is_archived = 0 WHERE vin = @vin";
                DataAccess.Execute(sql, new Dictionary<string, object> { { "@vin", vin } });
            }

            LoadData();
        }

        private void HighlightFirstMatch(string searchTerm)
        {
            foreach (DataGridViewRow row in dgv.Rows)
            {
                foreach (DataGridViewCell cell in row.Cells)
                {
                    if (cell.Value != null && cell.Value.ToString().IndexOf(searchTerm, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        row.Selected = true;
                        dgv.CurrentCell = cell;
                        dgv.FirstDisplayedScrollingRowIndex = row.Index;
                        return;
                    }
                }
            }
        }

        public VehiclesViewer(bool isUkrainian, string role)
        {
            _isUkrainian = isUkrainian;
            this.role = role;
            this.BackColor = Theme.DarkPanel;

            var garamond = new Font("Garamond", 10);

            // верхня панель з кнопками
            var topPanel = new Panel { Dock = DockStyle.Top, Height = 40 };

            // панель пошуку
            var searchPanel = new Panel
            {
                Height = 40,
                Dock = DockStyle.Top,
                BackColor = Theme.DarkBackground
            };

            // TextBox пошуку
            txtSearch.Parent = searchPanel;
            txtSearch.Top = 5;
            txtSearch.Left = 30;
            txtSearch.Width = 350;
            txtSearch.Height = 28;
            txtSearch.ForeColor = Color.Gray;
            txtSearch.Text = _isUkrainian
                ? "Пошук за VIN, ім'ям, прізвищем, виробником..."
                : "Search by VIN, name, surname, make...";
            txtSearch.GotFocus += (s, e) =>
            {
                if (txtSearch.ForeColor == Color.Gray)
                {
                    txtSearch.Text = "";
                    txtSearch.ForeColor = Color.Black;
                }
            };
            txtSearch.LostFocus += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtSearch.Text))
                {
                    txtSearch.ForeColor = Color.Gray;
                    txtSearch.Text = _isUkrainian
                        ? "Пошук за VIN, ім'ям, прізвищем, виробником..."
                        : "Search by VIN, name, surname, make...";
                }
            };
            txtSearch.TextChanged += (s, e) => LoadData();

            // чекбокс "Архівовані авто"
            chkArchived.AutoSize = true;
            chkArchived.Top = 10;
            chkArchived.Left = txtSearch.Right + 20;
            chkArchived.ForeColor = Theme.TextLight;
            chkArchived.BackColor = Theme.DarkBackground;
            chkArchived.CheckedChanged += (s, e) => LoadData();
            searchPanel.Controls.Add(chkArchived);

            this.Font = garamond;
            txtSearch.Font = garamond;
            chkArchived.Font = garamond;
            btnRefresh.Font = garamond;
            btnAdd.Font = garamond;
            btnDelete.Font = garamond;

            dgv.Dock = DockStyle.Fill;
            dgv.BackgroundColor = Color.White;
            dgv.RowHeadersVisible = false;
            dgv.AllowUserToAddRows = false;
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.MultiSelect = false;
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
            dgv.DefaultCellStyle.Font = new Font("Garamond", 10);
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Garamond", 10, FontStyle.Bold);

            // кнопки
            btnRefresh.Dock = DockStyle.Left;
            btnRefresh.Width = 120;
            btnRefresh.Click += BtnRefresh_Click;
            btnRefresh.BackColor = ColorTranslator.FromHtml("#9CA3DB");
            btnRefresh.ForeColor = Theme.DarkBackground;
            btnRefresh.FlatStyle = FlatStyle.Flat;

            btnAdd.Dock = DockStyle.Left;
            btnAdd.Width = 120;
            btnAdd.Click += BtnAdd_Click;
            btnAdd.BackColor = Theme.AccentGreen;
            btnAdd.ForeColor = Theme.DarkBackground;
            btnAdd.FlatStyle = FlatStyle.Flat;

            btnDelete.Dock = DockStyle.Left;
            btnDelete.Width = 120;
            btnDelete.Click += BtnDelete_Click;
            btnDelete.BackColor = ColorTranslator.FromHtml("#EE6352");
            btnDelete.ForeColor = Color.Black;
            btnDelete.FlatStyle = FlatStyle.Flat;

            topPanel.Controls.Add(btnDelete);
            topPanel.Controls.Add(btnAdd);
            topPanel.Controls.Add(btnRefresh);

            var spacer = new Panel { Height = 10, Dock = DockStyle.Top, BackColor = this.BackColor };
            this.Controls.Add(dgv);
            this.Controls.Add(spacer);
            this.Controls.Add(searchPanel);
            this.Controls.Add(topPanel);

            LoadData();
            SetLanguage(_isUkrainian);
        }


        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            if (role == "admin")
                SaveOwnerChanges();

            LoadData();
        }

        public void SetLanguage(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            btnRefresh.Text = _isUkrainian ? "Оновити" : "Refresh";
            btnAdd.Text = _isUkrainian ? "Додати авто" : "Add vehicle";
            btnDelete.Text = chkArchived.Checked
                ? (_isUkrainian ? "З архіву" : "Unarchive")
                : (_isUkrainian ? "Архівувати" : "Archive");
            chkArchived.Text = _isUkrainian ? "Архівовані авто" : "Archived";

            if (dgv.Columns.Count == 8)
            {
                dgv.Columns[0].HeaderText = _isUkrainian ? "VIN" : "VIN";
                dgv.Columns[1].HeaderText = _isUkrainian ? "Виробник" : "Make";
                dgv.Columns[2].HeaderText = _isUkrainian ? "Модель" : "Model";
                dgv.Columns[3].HeaderText = _isUkrainian ? "Рік" : "Year";
                dgv.Columns[4].HeaderText = _isUkrainian ? "Ім'я" : "First name";
                dgv.Columns[5].HeaderText = _isUkrainian ? "Прізвище" : "Last name";
                dgv.Columns[6].HeaderText = _isUkrainian ? "Телефон" : "Phone";
                dgv.Columns[7].HeaderText = _isUkrainian ? "Помилки DTC" : "Errors (DTC)";
            }
        }
        private void SaveVehicleEdits()
        {
            var dt = dgv.DataSource as DataTable;
            if (dt == null) return;

            foreach (DataRow row in dt.Rows)
            {
                if (row.RowState != DataRowState.Modified) continue;

                string sql = @"
            UPDATE vehicles SET
                owner_first_name = @fn,
                owner_last_name  = @ln,
                owner_phone      = @ph
            WHERE vin = @vin";

                DataAccess.Execute(sql, new Dictionary<string, object>
        {
            { "@fn",  row["owner_first_name"] },
            { "@ln",  row["owner_last_name"] },
            { "@ph",  row["owner_phone"] },
            { "@vin", row["vin"] }
        });
            }
        }
        private void SaveOwnerChanges()
        {
            if (role != "admin") return;

            var dt = dgv.DataSource as DataTable;
            if (dt == null) return;

            foreach (DataRow row in dt.Rows)
            {
                if (row.RowState != DataRowState.Modified) continue;

                DataAccess.Execute(@"
            UPDATE vehicles SET
                owner_first_name = @fn,
                owner_last_name  = @ln,
                owner_phone      = @ph
            WHERE vin = @vin",
                    new Dictionary<string, object>
                    {
                { "@fn",  row["owner_first_name"] },
                { "@ln",  row["owner_last_name"] },
                { "@ph",  row["owner_phone"] },
                { "@vin", row["vin"] }
                    });
            }
        }

        void LoadData()
        {
            string searchTerm = txtSearch.ForeColor == Color.Gray ? "" : txtSearch.Text.Trim();
            string pattern = "%" + searchTerm + "%";
            bool showArchived = chkArchived.Checked;

            string sql = @"
SELECT v.vin,
       v.make,
       v.model,
       v.year,
       v.owner_first_name,
       v.owner_last_name,
       v.owner_phone,
       COALESCE(GROUP_CONCAT(DISTINCT dc.code_name SEPARATOR ', '), '') AS errors
FROM vehicles v
LEFT JOIN diagnostic_sessions ds ON ds.vehicle_id = v.vehicles_id
LEFT JOIN detected_errors de    ON de.session_id = ds.id
LEFT JOIN diagnostic_code dc    ON de.dtc_code_id = dc.code_id
WHERE v.is_archived = @arch
  AND (
        @search = ''
     OR v.vin              LIKE @search
     OR v.make             LIKE @search
     OR v.owner_first_name LIKE @search
     OR v.owner_last_name  LIKE @search
     OR v.owner_phone      LIKE @search
     OR dc.code_name       LIKE @search
  )
GROUP BY v.vin, v.make, v.model, v.year,
         v.owner_first_name, v.owner_last_name, v.owner_phone
ORDER BY v.vin";

            var dt = DataAccess.Query(sql, new Dictionary<string, object>
        {
            { "@arch", showArchived ? 1 : 0 },
            { "@search", pattern }
        });

            dgv.DataSource = dt;
            if (dgv.Columns.Count > 0)
            {
                dgv.ReadOnly = false;
                DataGridViewColumn col;

                col = dgv.Columns["vin"]; if (col != null) col.ReadOnly = true;
                col = dgv.Columns["make"]; if (col != null) col.ReadOnly = true;
                col = dgv.Columns["model"]; if (col != null) col.ReadOnly = true;
                col = dgv.Columns["year"]; if (col != null) col.ReadOnly = true;
                col = dgv.Columns["errors"]; if (col != null) col.ReadOnly = true;

                bool canEditOwner = (role == "admin");

                col = dgv.Columns["owner_first_name"]; if (col != null) col.ReadOnly = !canEditOwner;
                col = dgv.Columns["owner_last_name"]; if (col != null) col.ReadOnly = !canEditOwner;
                col = dgv.Columns["owner_phone"]; if (col != null) col.ReadOnly = !canEditOwner;
            }
            SetLanguage(_isUkrainian);
            dgv.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells);
        }
    }


    // -------- Mechanic: DTC Catalog ---------
    public class DtcCatalogControl : UserControl, ILanguageAware
    {
        private DataGridView dgv = new DataGridView();
        private Button btnRefresh = new Button();
        private TextBox txtSearch = new TextBox();
        private Label lblSearch = new Label();
        private bool _isUkrainian;

        public DtcCatalogControl(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            this.BackColor = Theme.DarkPanel;

            lblSearch.Dock = DockStyle.Top;
            lblSearch.Height = 20;
            lblSearch.Text = _isUkrainian ? "Пошук:" : "Search:";
            lblSearch.ForeColor = Theme.TextLight;

            txtSearch.Dock = DockStyle.Top;
            txtSearch.Height = 35;
            txtSearch.Font = new Font("Garamond", 10);
            txtSearch.TextChanged += (s, e) => LoadData();

            dgv.Dock = DockStyle.Fill;
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgv.BackgroundColor = Color.White;

            btnRefresh.Dock = DockStyle.Top;
            btnRefresh.Height = 40;
            btnRefresh.Click += (s, e) => LoadData();
            btnRefresh.BackColor = ColorTranslator.FromHtml("#9CA3DB");
            btnRefresh.ForeColor = Theme.DarkBackground;
            btnRefresh.FlatStyle = FlatStyle.Flat;

            var panelSearch = new Panel() { Dock = DockStyle.Top, Height = 70 };
            panelSearch.Controls.Add(txtSearch);
            panelSearch.Controls.Add(lblSearch);

            this.Controls.Add(dgv);
            this.Controls.Add(btnRefresh);
            this.Controls.Add(panelSearch);

            LoadData();
            SetLanguage(_isUkrainian);
        }

        void LoadData()
        {
            string searchTerm = txtSearch.Text.Trim();
            string sql = @"
                SELECT code_name, code_description, code_possible 
                FROM diagnostic_code
                WHERE code_name LIKE @search OR code_description LIKE @search OR code_possible LIKE @search
            ";
            var dt = DataAccess.Query(sql, new Dictionary<string, object> {
                { "@search", "%" + searchTerm + "%" }
            });
            dgv.DataSource = dt;
            SetLanguage(_isUkrainian);
        }

        public void SetLanguage(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            btnRefresh.Text = _isUkrainian ? "Оновити" : "Refresh";
            lblSearch.Text = _isUkrainian ? "Пошук:" : "Search:";

            if (dgv.Columns.Count >= 3)
            {
                dgv.Columns[0].HeaderText = _isUkrainian ? "Назва" : "Name";
                dgv.Columns[1].HeaderText = _isUkrainian ? "Опис" : "Description";
                dgv.Columns[2].HeaderText = _isUkrainian ? "Можлива причина" : "Possible cause";
            }
        }
    }

    // -------- Mechanic: DTC Counts ---------

    public class DtcCountsControl : UserControl, ILanguageAware
    {
        private DataGridView dgv = new DataGridView();
        private Button btnRefresh = new Button();
        private bool _isUkrainian;

        public DtcCountsControl(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            this.BackColor = Theme.DarkPanel;

            dgv.Dock = DockStyle.Fill;
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgv.BackgroundColor = Color.White;

            btnRefresh.Dock = DockStyle.Top;
            btnRefresh.Height = 40;
            btnRefresh.Click += (s, e) => LoadData();
            btnRefresh.BackColor = ColorTranslator.FromHtml("#9CA3DB");
            btnRefresh.ForeColor = Theme.DarkBackground;
            btnRefresh.FlatStyle = FlatStyle.Flat;


            this.Controls.Add(dgv);
            this.Controls.Add(btnRefresh);

            LoadData();
            SetLanguage(_isUkrainian);
        }

        void LoadData()
        {
            string sql = @"
                SELECT dc.code_name AS DTC, SUM(de.lf_requests) AS Repetitions
                FROM detected_errors de
                JOIN diagnostic_code dc ON de.dtc_code_id = dc.code_id
                GROUP BY dc.code_name
                ORDER BY Repetitions DESC
            ";
            var dt = DataAccess.Query(sql);
            dgv.DataSource = dt;
            SetLanguage(_isUkrainian);
        }

        public void SetLanguage(bool isUkrainian)
        {
            _isUkrainian = isUkrainian;
            btnRefresh.Text = _isUkrainian ? "Оновити" : "Refresh";

            if (dgv.Columns.Count >= 2)
            {
                dgv.Columns[0].HeaderText = _isUkrainian ? "Код помилки (DTC)" : "DTC";
                dgv.Columns[1].HeaderText = _isUkrainian ? "Кількість повторень" : "Repetitions";
            }
        }
    }
    // -------- Mechanic: Sessions viewer ---------
    public class SessionsControl : UserControl, ILanguageAware
    {
        private DataGridView dgv;
        private Button btnRefresh;
        private Button btnAddSession;
        private TextBox txtSearch;
        private Label lblSearch;
        private bool isUkrainian;
        private string role;
        private CheckBox chkArchived;

        public SessionsControl(bool isUkrainian, string role)
        {
            this.isUkrainian = isUkrainian;
            this.role = role;
            this.BackColor = Theme.DarkPanel;

            lblSearch = new Label
            {
                Left = 22,
                Top = 9,
                AutoSize = true,
                ForeColor = Theme.TextLight,
                Font = new Font("Garamond", 11)
            };

            txtSearch = new TextBox
            {
                Left = 120,
                Top = 5,
                Width = 360,
                Font = new Font("Garamond", 11)
            };
            txtSearch.TextChanged += (s, e) => LoadData();

            var searchPanel = new Panel
            {
                Height = 40,
                Dock = DockStyle.Top,
                BackColor = Theme.DarkBackground
            };
            searchPanel.Controls.Add(lblSearch);
            searchPanel.Controls.Add(txtSearch);

            dgv = new DataGridView
            {
                Dock = DockStyle.Fill,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White
            };
            dgv.RowHeadersVisible = false;
            dgv.AllowUserToAddRows = false;
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.MultiSelect = false;
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
            dgv.DefaultCellStyle.Font = new Font("Garamond", 10);
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Garamond", 10, FontStyle.Bold);

            var topButtonsPanel = new Panel
            {
                Height = 50,
                Dock = DockStyle.Top,
                BackColor = Theme.DarkPanel
            };

            btnAddSession = new Button
            {
                Width = 150,
                Height = 35,
                Left = 20,
                Top = 7,
                BackColor = Theme.AccentGreen,
                ForeColor = Theme.DarkBackground,
                FlatStyle = FlatStyle.Flat
            };
            btnAddSession.Click += BtnAddSessionClick;

            btnRefresh = new Button
            {
                Width = 150,
                Height = 35,
                Left = btnAddSession.Right + 10,
                Top = 7,
                BackColor = ColorTranslator.FromHtml("#9CA3DB"),
                ForeColor = Theme.DarkBackground,
                FlatStyle = FlatStyle.Flat
            };
            btnRefresh.Click += (s, e) => LoadData();


            topButtonsPanel.Controls.Add(btnAddSession);
            topButtonsPanel.Controls.Add(btnRefresh);
            btnAddSession.Visible = (role == "mechanic");

            Controls.Add(dgv);
            Controls.Add(searchPanel);
            Controls.Add(topButtonsPanel);

            SetLanguage(isUkrainian);
            SetSearchPlaceholder();
            LoadData();
        }


        public void SetLanguage(bool isUkrainian)
        {
            this.isUkrainian = isUkrainian;
            lblSearch.Text = isUkrainian ? "Пошук" : "Search";
            btnRefresh.Text = isUkrainian ? "Оновити" : "Refresh";
            btnAddSession.Text = isUkrainian ? "Додати сесію" : "Add session";
            SetSearchPlaceholder();
        }

        private void SetSearchPlaceholder()
        {
            txtSearch.ForeColor = Color.Gray;
            txtSearch.Text = isUkrainian
                ? "VIN, виробник, ім'я, прізвище, телефон..."
                : "VIN, make, name, surname, phone...";
            txtSearch.GotFocus += (s, e) =>
            {
                if (txtSearch.ForeColor == Color.Gray)
                {
                    txtSearch.Text = "";
                    txtSearch.ForeColor = Color.Black;
                }
            };
            txtSearch.LostFocus += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtSearch.Text))
                {
                    txtSearch.ForeColor = Color.Gray;
                    txtSearch.Text = isUkrainian
                        ? "VIN, виробник, ім'я, прізвище, телефон..."
                        : "VIN, make, name, surname, phone...";
                }
            };
        }

        private void BtnAddSessionClick(object sender, EventArgs e)
        {
            var f = new AddSessionForm(isUkrainian, role);
            f.SessionAdded += (s, ev) => LoadData();
            f.ShowDialog();
        }

        private void LoadData()
        {
            string term = txtSearch.ForeColor == Color.Gray ? "" : txtSearch.Text.Trim();
            string pattern = $"%{term}%";

            string sql = @"
SELECT 
    v.vin,
    v.make,
    v.model,
    v.year,
    ds.date,
    v.owner_first_name,
    v.owner_last_name,
    v.owner_phone,
    GROUP_CONCAT(DISTINCT dc.code_name SEPARATOR ', ') AS errors
FROM diagnostic_sessions ds
JOIN vehicles v 
    ON ds.vehicle_id = v.vehicles_id
LEFT JOIN detected_errors de 
    ON de.session_id = ds.id
LEFT JOIN diagnostic_code dc 
    ON de.dtc_code_id = dc.code_id
WHERE
      @search = ''
   OR v.vin              LIKE @search
   OR v.make             LIKE @search
   OR v.model            LIKE @search
   OR v.owner_first_name LIKE @search
   OR v.owner_last_name  LIKE @search
   OR v.owner_phone      LIKE @search
   OR dc.code_name       LIKE @search
GROUP BY 
    v.vin, v.make, v.model, v.year,
    ds.date,
    v.owner_first_name, v.owner_last_name, v.owner_phone
ORDER BY ds.date DESC";

            var dt = DataAccess.Query(sql, new Dictionary<string, object>
    {
        { "@search", pattern }
    });

            dgv.DataSource = dt;

            if (dgv.Columns.Count >= 9)
            {
                dgv.Columns[0].HeaderText = "VIN";
                dgv.Columns[1].HeaderText = isUkrainian ? "Виробник" : "Make";
                dgv.Columns[2].HeaderText = isUkrainian ? "Модель" : "Model";
                dgv.Columns[3].HeaderText = isUkrainian ? "Рік" : "Year";
                dgv.Columns[4].HeaderText = isUkrainian ? "Дата сесії" : "Session date";
                dgv.Columns[5].HeaderText = isUkrainian ? "Ім'я" : "First name";
                dgv.Columns[6].HeaderText = isUkrainian ? "Прізвище" : "Last name";
                dgv.Columns[7].HeaderText = isUkrainian ? "Телефон" : "Phone";
                dgv.Columns[8].HeaderText = isUkrainian ? "Помилки DTC" : "Errors (DTC)";
            }
        }
    }
    public class AddSessionForm : Form
        {
            public event EventHandler SessionAdded;
            private readonly string role;
            private TextBox txtVin, txtMake, txtModel, txtYear, txtOwnerFirstName, txtOwnerLastName, txtOwnerPhone, txtErrors; // список кодів DTC через кому
            private Button btnOk;
            private bool isUkrainian;

        public AddSessionForm(bool isUkrainian, string role)
        {
            this.isUkrainian = isUkrainian;
            this.role = role;                                  // зберігаємо роль

            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(700, 450);
            BackColor = Theme.DarkBackground;

            InitControls();
            SetLanguage(isUkrainian);
        }

        void InitControls()
            {
                txtVin = CreateTextBox(20);
                txtMake = CreateTextBox(60);
                txtModel = CreateTextBox(100);
                txtYear = CreateTextBox(140);
                txtOwnerFirstName = CreateTextBox(180);
                txtOwnerLastName = CreateTextBox(220);
                txtOwnerPhone = CreateTextBox(260);
                txtErrors = CreateTextBox(300);
                txtErrors.Width = 350;

                btnOk = new Button
                {
                    Width = 160,
                    Height = 40,
                    Top = txtErrors.Bottom + 15,                    // нижче текстбокса
                    Left = (this.ClientSize.Width - 160) / 2,       // по центру
                    BackColor = Theme.AccentGreen,
                    ForeColor = Theme.DarkBackground,
                    FlatStyle = FlatStyle.Flat
                };
                btnOk.Click += BtnOkClick;

                Controls.AddRange(new Control[]
                {
        txtVin, txtMake, txtModel, txtYear,
        txtOwnerFirstName, txtOwnerLastName, txtOwnerPhone,
        txtErrors,
        btnOk
                });

            }

            TextBox CreateTextBox(int top)
            {
                return new TextBox
                {
                    Left = 20,
                    Top = top,
                    Width = 340
                };
            }

            void SetPlaceholder(TextBox tb, string text)
            {
                tb.ForeColor = Color.Gray;
                tb.Text = text;
                tb.GotFocus += (s, e) =>
                {
                    if (tb.ForeColor == Color.Gray)
                    {
                        tb.Text = "";
                        tb.ForeColor = Color.Black;
                    }
                };
                tb.LostFocus += (s, e) =>
                {
                    if (string.IsNullOrWhiteSpace(tb.Text))
                    {
                        tb.ForeColor = Color.Gray;
                        tb.Text = text;
                    }
                };
            }

        public void SetLanguage(bool isUkrainian)
            {
                this.isUkrainian = isUkrainian;

                btnOk.Text = isUkrainian ? "Додати сесію" : "Add session";

                SetPlaceholder(txtVin, isUkrainian ? "VIN" : "VIN");
                SetPlaceholder(txtMake, isUkrainian ? "Виробник" : "Make");
                SetPlaceholder(txtModel, isUkrainian ? "Модель" : "Model");
                SetPlaceholder(txtYear, isUkrainian ? "Рік" : "Year");
                SetPlaceholder(txtOwnerFirstName, isUkrainian ? "Ім'я власника" : "Owner first name");
                SetPlaceholder(txtOwnerLastName, isUkrainian ? "Прізвище власника" : "Owner last name");
                SetPlaceholder(txtOwnerPhone, isUkrainian ? "Телефон власника" : "Owner phone");
                SetPlaceholder(txtErrors, isUkrainian ? "Коди помилок DTC через кому, напр.: P0300,P0420" : "DTC codes comma-separated, e.g. P0300,P0420");

            }

            string GetValue(TextBox tb)
                => tb.ForeColor == Color.Gray ? "" : tb.Text.Trim();


            void BtnOkClick(object sender, EventArgs e)
            {
                string vin = GetValue(txtVin);
                string make = GetValue(txtMake);
                string model = GetValue(txtModel);
                string yearStr = GetValue(txtYear);
                string ownerFirstName = GetValue(txtOwnerFirstName);
                string ownerLastName = GetValue(txtOwnerLastName);
                string ownerPhone = GetValue(txtOwnerPhone);
                string errorsStr = GetValue(txtErrors);


                if (string.IsNullOrEmpty(vin) ||
                    string.IsNullOrEmpty(make) ||
                    string.IsNullOrEmpty(model) ||
                    string.IsNullOrEmpty(yearStr))
                {
                    MessageBox.Show(isUkrainian ? "Заповніть усі поля" : "Fill all fields");
                    return;
                }

                if (!int.TryParse(yearStr, out int year))
                {
                    MessageBox.Show(isUkrainian ? "Рік має бути числом" : "Year must be a number");
                    return;
                }

                try
                {
                    var pars = new Dictionary<string, object>
            {
                { "@vin", vin },
                { "@make", make },
                { "@model", model },
                { "@year", year },
                { "@ownerFirstName", ownerFirstName },
                { "@ownerLastName", ownerLastName },
                { "@ownerPhone", ownerPhone }
            };

                object found = DataAccess.Scalar(
    "SELECT COUNT(*) FROM vehicles WHERE vin = @vin", pars);

                if (Convert.ToInt32(found) == 0)
                {
                    // VIN новий – створюємо авто (і для механіка, і для адміна)
                    DataAccess.Execute(@"
        INSERT INTO vehicles
        (vin, make, model, year, owner_first_name, owner_last_name, owner_phone, is_archived)
        VALUES (@vin, @make, @model, @year, @ownerFirstName, @ownerLastName, @ownerPhone, 0)", pars);
                }
                else
                {
                    // VIN існує – перевіряємо, що введені дані збігаються з базою
                    var row = DataAccess.Query(@"
        SELECT make, model, year, owner_first_name, owner_last_name, owner_phone
        FROM vehicles
        WHERE vin = @vin",
                        new Dictionary<string, object> { { "@vin", vin } }).Rows[0];

                    bool sameVehicle =
                        string.Equals(row["make"]?.ToString(), make, StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(row["model"]?.ToString(), model, StringComparison.OrdinalIgnoreCase) &&
                        Convert.ToInt32(row["year"]) == year;

                    if (!sameVehicle)
                    {
                        MessageBox.Show(isUkrainian
                            ? "Для цього VIN уже зареєстроване інше авто. Введіть ті самі дані (виробник, модель, рік)."
                            : "Another vehicle is already registered with this VIN. Enter the same make/model/year.");
                        return; // не створюємо сесію
                    }

                    // якщо авто те саме:
                    if (role == "admin")
                    {
                        // адмін може оновити дані власника
                        DataAccess.Execute(@"
            UPDATE vehicles SET
                owner_first_name = @ownerFirstName,
                owner_last_name  = @ownerLastName,
                owner_phone      = @ownerPhone
            WHERE vin = @vin", pars);
                    }
                }

                object vehicleIdObj = DataAccess.Scalar(
                        "SELECT vehicles_id FROM vehicles WHERE vin = @vin",
                        new Dictionary<string, object> { { "@vin", vin } });

                    // вставка сесії
                    DataAccess.Execute(@"
    INSERT INTO diagnostic_sessions (vehicle_id, date)
    VALUES (@vid, @date)",
                        new Dictionary<string, object>
                        {
        { "@vid", Convert.ToInt32(vehicleIdObj) },
        { "@date", DateTime.Now }
                        });

                    // Отримуємо id сесії
                    object sessionIdObj = DataAccess.Scalar(
                        "SELECT id FROM diagnostic_sessions WHERE vehicle_id=@vid ORDER BY date DESC LIMIT 1",
                        new Dictionary<string, object> { { "@vid", Convert.ToInt32(vehicleIdObj) } });

                    int sessionId = Convert.ToInt32(sessionIdObj);

                    // Розбираємо рядок з кодами помилок
                    if (!string.IsNullOrWhiteSpace(errorsStr))
                    {
                        string[] codes = errorsStr.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);

                        foreach (string rawCode in codes)
                        {
                            string code = rawCode.Trim();
                            if (string.IsNullOrEmpty(code)) continue;

                            object codeIdObj = DataAccess.Scalar(
                                "SELECT code_id FROM diagnostic_code WHERE code_name = @name LIMIT 1",
                                new Dictionary<string, object> { { "@name", code } });

                            if (codeIdObj == null || codeIdObj == DBNull.Value)
                                continue;

                            int codeId = Convert.ToInt32(codeIdObj);

                            DataAccess.Execute(@"
            INSERT INTO detected_errors (session_id, dtc_code_id, lf_requests)
            VALUES (@sid, @cid, 1)",
                                new Dictionary<string, object>
                                {
                { "@sid", sessionId },
                { "@cid", codeId }
                                });
                        }
                    }

                    SessionAdded?.Invoke(this, EventArgs.Empty);
                    Close();

                }
                catch (Exception ex)
                {
                    MessageBox.Show("Помилка: " + ex.Message);
                }
            }

    }


    // -------- Report Generator Control for admin ---------
    public class ReportGeneratorControl : UserControl, ILanguageAware
    {
      private ComboBox cbVehicles = new ComboBox();
      private Button btnExportExcel = new Button();
      private Button btnExportWord = new Button();
      private TextBox txtOwnerSearch = new TextBox();
      private TextBox txtPhoneSearch = new TextBox();
      private TextBox txtMakeSearch = new TextBox();
      private TextBox txtModelSearch = new TextBox();
      private bool _isUkrainian;

      public ReportGeneratorControl(bool isUkrainian)
      {
         _isUkrainian = isUkrainian;
         this.BackColor = Theme.DarkPanel;

          // Пошукові поля
          var lblOwner = new Label() { Text = _isUkrainian ? "Власник:" : "Owner:", ForeColor = Theme.TextLight, Dock = DockStyle.Top, Height = 20 };
          txtOwnerSearch.Dock = DockStyle.Top;
          txtOwnerSearch.Height = 30;
          txtOwnerSearch.Font = new Font("Segoe UI", 10);
          txtOwnerSearch.TextChanged += (s, e) => LoadVehicles();

          var lblPhone = new Label() { Text = _isUkrainian ? "Телефон:" : "Phone:", ForeColor = Theme.TextLight, Dock = DockStyle.Top, Height = 20 };
          txtPhoneSearch.Dock = DockStyle.Top;
          txtPhoneSearch.Height = 30;
          txtPhoneSearch.Font = new Font("Segoe UI", 10);
          txtPhoneSearch.TextChanged += (s, e) => LoadVehicles();

          var lblMake = new Label() { Text = _isUkrainian ? "Виробник:" : "Make:", ForeColor = Theme.TextLight, Dock = DockStyle.Top, Height = 20 };
          txtMakeSearch.Dock = DockStyle.Top;
          txtMakeSearch.Height = 30;
                txtMakeSearch.Font = new Font("Segoe UI", 10);
                txtMakeSearch.TextChanged += (s, e) => LoadVehicles();

                var lblModel = new Label() { Text = _isUkrainian ? "Модель:" : "Model:", ForeColor = Theme.TextLight, Dock = DockStyle.Top, Height = 20 };
                txtModelSearch.Dock = DockStyle.Top;
                txtModelSearch.Height = 30;
                txtModelSearch.Font = new Font("Segoe UI", 10);
                txtModelSearch.TextChanged += (s, e) => LoadVehicles();

                cbVehicles.Dock = DockStyle.Top;
                cbVehicles.Height = 30;

                var panelButtons = new Panel() { Dock = DockStyle.Top, Height = 50 };

                btnExportExcel.Height = 32;
                btnExportExcel.Width = 180;
                btnExportExcel.Left = 10;
                btnExportExcel.Top = 4;
                btnExportExcel.Click += BtnExportExcel_Click;
                btnExportExcel.BackColor = Theme.AccentGreen;
                btnExportExcel.ForeColor = Theme.DarkBackground;
                btnExportExcel.FlatStyle = FlatStyle.Flat;

                btnExportWord.Height = 32;
                btnExportWord.Width = 180;
                btnExportWord.Left = 200;
                btnExportWord.Top = 4;
                btnExportWord.Click += BtnExportWord_Click;
                btnExportWord.BackColor = Theme.AccentPurple;
                btnExportWord.ForeColor = Color.Black;
                btnExportWord.FlatStyle = FlatStyle.Flat;

                panelButtons.Controls.Add(btnExportExcel);
                panelButtons.Controls.Add(btnExportWord);

                this.Controls.Add(panelButtons);
                this.Controls.Add(cbVehicles);
                this.Controls.Add(lblModel);
                this.Controls.Add(txtModelSearch);
                this.Controls.Add(lblMake);
                this.Controls.Add(txtMakeSearch);
                this.Controls.Add(lblPhone);
                this.Controls.Add(txtPhoneSearch);
                this.Controls.Add(lblOwner);
                this.Controls.Add(txtOwnerSearch);

                LoadVehicles();
                SetLanguage(_isUkrainian);
            }

            void LoadVehicles()
            {
                string owner = txtOwnerSearch.Text.Trim();
                string phone = txtPhoneSearch.Text.Trim();
                string make = txtMakeSearch.Text.Trim();
                string model = txtModelSearch.Text.Trim();

                string sql = @"
SELECT vehicles_id, vin, make, model, year
FROM vehicles
WHERE is_archived = 0
AND (owner_first_name LIKE @owner OR @owner = '')
AND (owner_phone LIKE @phone OR @phone = '')
AND (make LIKE @make OR @make = '')
AND (model LIKE @model OR @model = '')
";

                var dt = DataAccess.Query(sql, new Dictionary<string, object> {
                { "@owner", "%" + owner + "%" },
                { "@phone", "%" + phone + "%" },
                { "@make", "%" + make + "%" },
                { "@model", "%" + model + "%" }
            });

                cbVehicles.DisplayMember = "vin";
                cbVehicles.ValueMember = "vehicles_id";
                cbVehicles.DataSource = dt;
            }

            public void SetLanguage(bool isUkrainian)
            {
                _isUkrainian = isUkrainian;
                btnExportExcel.Text = _isUkrainian ? "Експорт (Excel)" : "Export (Excel)";
                btnExportWord.Text = _isUkrainian ? "Експорт (Word)" : "Export (Word)";
            }

            private void BtnExportExcel_Click(object sender, EventArgs e)
            {
                if (cbVehicles.SelectedValue == null) return;
                int vid = Convert.ToInt32(cbVehicles.SelectedValue);

                try
                {
                    var wb = new XLWorkbook();
                    var ws = wb.Worksheets.Add(_isUkrainian ? "Звіт" : "Report");

                    // Заголовки таблиці
                    ws.Cell(1, 1).Value = _isUkrainian ? "VIN" : "VIN";
                    ws.Cell(1, 2).Value = _isUkrainian ? "Виробник" : "Make";
                    ws.Cell(1, 3).Value = _isUkrainian ? "Модель" : "Model";
                    ws.Cell(1, 4).Value = _isUkrainian ? "Рік" : "Year";
                    ws.Cell(1, 5).Value = _isUkrainian ? "Помилка (DTC)" : "Error (DTC)";
                    ws.Cell(1, 6).Value = _isUkrainian ? "Кількість" : "Count";

                    // Дані авто
                    var dtVehicle = DataAccess.Query("SELECT vin, make, model, year FROM vehicles WHERE vehicles_id=@id",
                        new Dictionary<string, object> { { "@id", vid } });

                    if (dtVehicle.Rows.Count > 0)
                    {
                        var row = dtVehicle.Rows[0];
                        string vin = row["vin"].ToString();
                        string make = row["make"].ToString();
                        string model = row["model"].ToString();
                        string year = row["year"].ToString();

                        // Помилки для цього авто
                        string sql = @"
                        SELECT dc.code_name, SUM(de.lf_requests) as cnt
                        FROM detected_errors de
                        JOIN diagnostic_sessions ds ON de.session_id = ds.id
                        JOIN diagnostic_code dc ON de.dtc_code_id = dc.code_id
                        WHERE ds.vehicle_id = @vid
                        GROUP BY dc.code_name
                        ORDER BY cnt DESC
                    ";
                        var dtErrors = DataAccess.Query(sql, new Dictionary<string, object> { { "@vid", vid } });

                        int rowIdx = 2;
                        foreach (DataRow errRow in dtErrors.Rows)
                        {
                            ws.Cell(rowIdx, 1).Value = vin;
                            ws.Cell(rowIdx, 2).Value = make;
                            ws.Cell(rowIdx, 3).Value = model;
                            ws.Cell(rowIdx, 4).Value = year;
                            ws.Cell(rowIdx, 5).Value = errRow["code_name"].ToString();
                            ws.Cell(rowIdx, 6).Value = Convert.ToInt32(errRow["cnt"]);
                            rowIdx++;
                        }
                    }

                    ws.Columns().AdjustToContents();
                    string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                    string file = Path.Combine(desktop, $"report_vehicle_{vid}.xlsx");
                    wb.SaveAs(file);

                    MessageBox.Show((_isUkrainian ? "Звіт збережено у " : "Report saved to ") + file);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: " + ex.Message);
                }
            }

            private void BtnExportWord_Click(object sender, EventArgs e)
            {
                if (cbVehicles.SelectedValue == null) return;
                int vid = Convert.ToInt32(cbVehicles.SelectedValue);

                try
                {
                    string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                    string file = Path.Combine(desktop, $"report_vehicle_{vid}.docx");

                    using (var doc = DocX.Create(file))
                    {
                        // Заголовок
                        var p = doc.InsertParagraph();
                        p.Append(_isUkrainian ? "Звіт про діагностику" : "Diagnostic Report").FontSize(16).Bold();
                        doc.InsertParagraph("");

                        // Дані авто
                        var dtVehicle = DataAccess.Query("SELECT vin, make, model, year FROM vehicles WHERE vehicles_id=@id",
                            new Dictionary<string, object> { { "@id", vid } });

                        if (dtVehicle.Rows.Count > 0)
                        {
                            var row = dtVehicle.Rows[0];
                            string vin = row["vin"].ToString();
                            string make = row["make"].ToString();
                            string model = row["model"].ToString();
                            string year = row["year"].ToString();

                            doc.InsertParagraph($"VIN: {vin}");
                            doc.InsertParagraph($"{(_isUkrainian ? "Виробник" : "Make")}: {make}");
                            doc.InsertParagraph($"{(_isUkrainian ? "Модель" : "Model")}: {model}");
                            doc.InsertParagraph($"{(_isUkrainian ? "Рік" : "Year")}: {year}");
                            doc.InsertParagraph("");

                            // Таблиця помилок
                            doc.InsertParagraph(_isUkrainian ? "Виявлені помилки:" : "Detected Errors:");

                            string sql = @"
                            SELECT dc.code_name, SUM(de.lf_requests) as cnt
                            FROM detected_errors de
                            JOIN diagnostic_sessions ds ON de.session_id = ds.id
                            JOIN diagnostic_code dc ON de.dtc_code_id = dc.code_id
                            WHERE ds.vehicle_id = @vid
                            GROUP BY dc.code_name
                            ORDER BY cnt DESC
                        ";
                            var dtErrors = DataAccess.Query(sql, new Dictionary<string, object> { { "@vid", vid } });

                            var table = doc.AddTable(dtErrors.Rows.Count + 1, 2);
                            table.Rows[0].Cells[0].Paragraphs[0].Append(_isUkrainian ? "Помилка (DTC)" : "Error (DTC)").Bold();
                            table.Rows[0].Cells[1].Paragraphs[0].Append(_isUkrainian ? "Кількість" : "Count").Bold();

                            int rowIdx = 1;
                            foreach (DataRow errRow in dtErrors.Rows)
                            {
                                table.Rows[rowIdx].Cells[0].Paragraphs[0].Append(errRow["code_name"].ToString());
                                table.Rows[rowIdx].Cells[1].Paragraphs[0].Append(errRow["cnt"].ToString());
                                rowIdx++;
                            }

                            doc.InsertTable(table);
                        }

                        doc.Save();
                    }

                    MessageBox.Show((_isUkrainian ? "Звіт збережено у " : "Report saved to ") + file);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: " + ex.Message);
                }
            }
        }
}


