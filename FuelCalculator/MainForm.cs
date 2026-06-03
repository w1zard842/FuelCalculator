using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeOpenXml;
using PdfSharp.Pdf;
using PdfSharp.Drawing;

namespace FuelCalculator
{
    public class MainForm : Form
    {
        // Custom Controls & Variables
        private BindingList<VehicleModel> _vehicles = new BindingList<VehicleModel>();
        private const string HistoryFileName = "history.json";
        private const string SettingsFileName = "settings.json";
        private bool _isEnglish = false;

        private Point _dragStartPoint;
        private bool _isDragging = false;

        // UI References
        private Panel pnlTitleLeft;
        private Panel pnlTitleRight;
        private Panel pnlSidebar;
        private Panel pnlWorkspace;
        private Panel pnlLogo;

        private Button btnNewCalc;
        private Button btnImport;
        private Button btnExport;
        private Button btnAbout;
        private Button btnMaximize;
        private LanguageToggle langToggle;

        private RoundedPanel card1;
        private RoundedPanel card2;
        private RoundedPanel card3;

        private Label lblTotalCarsHeader;
        private Label lblTotalCarsVal;
        private Label lblAvgFuelHeader;
        private Label lblAvgFuelVal;
        private Label lblBestResultHeader;
        private Label lblBestResultVal;

        private RoundedPanel pnlDataGridContainer;
        private Label lblVehicleListHeader;
        private Button btnClearAll;
        private Button btnEditVehicle;
        private Button btnDeleteVehicle;
        private DataGridView dgvVehicles;

        private RoundedPanel pnlInputs;
        private Label lblInputNameHeader;
        private TextBox txtInputName;
        private Label lblInputFuelHeader;
        private TextBox txtInputFuel;
        private Label lblInputDistanceHeader;
        private TextBox txtInputDistance;
        private Label lblInputPriceHeader;
        private TextBox txtInputPrice;
        private Button btnAddVehicle;

        private Label lblLangHeader;

        private Panel pnlInputName;
        private Panel pnlInputFuel;
        private Panel pnlInputDistance;
        private Panel pnlInputPrice;

        private CustomDialogForm _activeDialog = null;
        private OverlayForm _activeOverlay = null;

        private Stack<string> _undoStack = new Stack<string>();
        private ToolTip _toolTip;

        // Navigation
        private Panel pnlViewsContainer;
        private Panel pnlViewsContent;
        private Panel pnlNavBar;
        private Button btnNavHome;
        private Button btnNavBack;
        private Stack<Control> _viewHistory = new Stack<Control>();
        private Control _currentView;
        private Panel pnlAboutView;
        private Panel pnlStatsView;
        private Panel pnlChartPanel;
        private Button btnStats;

        // Context Menu
        private ContextMenuStrip dgvContextMenu;
        private ToolStripMenuItem menuDelete;

        public class AppSettings
        {
            public string Language { get; set; }
        }

        public MainForm()
        {
            this.Size = new Size(950, 650);
            this.MinimumSize = new Size(900, 600);
            this.FormBorderStyle = FormBorderStyle.None;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(203, 213, 223); // Border color
            this.Padding = new Padding(1); // 1px unified border padding
            this.DoubleBuffered = true;

            InitializeFormLayout();
            LoadSettings();

            // Sync toggle state
            langToggle.IsChecked = _isEnglish;

            UpdateUIStrings();
            LoadData();
            UpdateStatistics();
            GenerateSampleFiles();

            this.KeyPreview = true;
            this.KeyDown += MainForm_KeyDown;
            
            _toolTip = new ToolTip();
            _toolTip.SetToolTip(btnClearAll, GetText("Видалити всі записи з таблиці", "Delete all records from table"));
            _toolTip.SetToolTip(btnEditVehicle, GetText("Редагувати поточний вибраний запис", "Edit the currently selected record"));
            _toolTip.SetToolTip(btnDeleteVehicle, GetText("Видалити поточний вибраний запис", "Delete the currently selected record"));
            _toolTip.SetToolTip(txtInputName, GetText("Введіть назву транспортного засобу", "Enter vehicle name"));
            _toolTip.SetToolTip(txtInputFuel, GetText("Введіть витрату пального", "Enter fuel consumption"));
            _toolTip.SetToolTip(txtInputDistance, GetText("Введіть подолану відстань", "Enter traveled distance"));
            _toolTip.SetToolTip(txtInputPrice, GetText("Введіть вартість за літр", "Enter price per liter"));

            txtInputFuel.TextChanged += ValidateNumericInput;
            txtInputDistance.TextChanged += ValidateNumericInput;
            txtInputPrice.TextChanged += ValidateNumericInput;
        }

        private void ValidateNumericInput(object sender, EventArgs e)
        {
            if (sender is TextBox tb)
            {
                Panel pnl = tb.Parent as Panel;
                if (pnl != null)
                {
                    if (string.IsNullOrEmpty(tb.Text))
                    {
                        tb.BackColor = Color.White;
                        pnl.BackColor = Color.White;
                        pnl.Invalidate();
                        return;
                    }

                    if (!TryParseDouble(tb.Text, out double val) || val < 0)
                    {
                        tb.BackColor = Color.MistyRose;
                        pnl.BackColor = Color.MistyRose;
                    }
                    else
                    {
                        tb.BackColor = Color.White;
                        pnl.BackColor = Color.White;
                    }
                    pnl.Invalidate();
                }
            }
        }

        private void MainForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.Z)
            {
                if (_undoStack.Count > 0)
                {
                    string json = _undoStack.Pop();
                    var list = JsonSerializer.Deserialize<List<VehicleModel>>(json);
                    if (list != null)
                    {
                        _vehicles.Clear();
                        foreach (var item in list) _vehicles.Add(item);
                        UpdateStatistics();
                        SaveData();
                        ShowAlert(GetText("Відновлення (Undo)", "Undo action"), GetText("Попередній стан успішно відновлено.", "Previous state successfully restored."));
                    }
                }
            }
        }

        #region Rounded Window and Native Shadow Support

        [System.Runtime.InteropServices.DllImport("Gdi32.dll", EntryPoint = "CreateRoundRectRgn")]
        private static extern IntPtr CreateRoundRectRgn(int nLeftRect, int nTopRect, int nRightRect, int nBottomRect, int nWidthEllipse, int nHeightEllipse);

        protected override CreateParams CreateParams
        {
            get
            {
                const int CS_DROPSHADOW = 0x00020000;
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_DROPSHADOW;
                return cp;
            }
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            UpdateRegion();
        }

        private void UpdateRegion()
        {
            IntPtr ptr = CreateRoundRectRgn(0, 0, this.Width, this.Height, 20, 20);
            this.Region = System.Drawing.Region.FromHrgn(ptr);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateRegion();
        }

        #endregion

        #region UI Layout Generation

        private void InitializeFormLayout()
        {
            // --- Title Bar (Top 30px) ---
            var pnlTitle = new Panel { Height = 30, Dock = DockStyle.Top };
            
            pnlTitleLeft = new Panel { Width = 240, Dock = DockStyle.Left, BackColor = Color.White };
            pnlTitleLeft.MouseDown += TitleBar_MouseDown;
            pnlTitleLeft.MouseMove += TitleBar_MouseMove;
            pnlTitleLeft.MouseUp += TitleBar_MouseUp;

            pnlTitleRight = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(240, 244, 248) };
            pnlTitleRight.MouseDown += TitleBar_MouseDown;
            pnlTitleRight.MouseMove += TitleBar_MouseMove;
            pnlTitleRight.MouseUp += TitleBar_MouseUp;

            var pnlWindowActions = new FlowLayoutPanel 
            { 
                FlowDirection = FlowDirection.RightToLeft, 
                Dock = DockStyle.Right, 
                Width = 135, 
                Height = 30, 
                Margin = new Padding(0), 
                WrapContents = false 
            };
            var btnClose = CreateTitleBarButton("✕", Color.Transparent, Color.FromArgb(232, 17, 35), Color.White);
            btnClose.Click += (s, e) => this.Close();
            btnMaximize = CreateTitleBarButton("☐", Color.Transparent, Color.FromArgb(226, 232, 240), Color.FromArgb(26, 32, 44));
            btnMaximize.Click += (s, e) => ToggleMaximize();
            var btnMinimize = CreateTitleBarButton("—", Color.Transparent, Color.FromArgb(226, 232, 240), Color.FromArgb(26, 32, 44));
            btnMinimize.Click += (s, e) => this.WindowState = FormWindowState.Minimized;

            pnlWindowActions.Controls.Add(btnClose);
            pnlWindowActions.Controls.Add(btnMaximize);
            pnlWindowActions.Controls.Add(btnMinimize);
            pnlTitleRight.Controls.Add(pnlWindowActions);

            pnlTitle.Controls.Add(pnlTitleRight);
            pnlTitle.Controls.Add(pnlTitleLeft);

            // --- Sidebar (Left Panel) ---
            pnlSidebar = new Panel { Width = 240, Dock = DockStyle.Left, BackColor = Color.White };
            pnlSidebar.Paint += PnlSidebar_Paint;

            // Sidebar Logo Header
            pnlLogo = new Panel { Size = new Size(240, 60), Location = new Point(0, 10) };
            pnlLogo.Paint += PnlLogo_Paint;
            pnlSidebar.Controls.Add(pnlLogo);

            // Sidebar Buttons Panel
            var pnlMenu = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, Width = 220, Height = 250, Location = new Point(10, 80) };
            btnNewCalc = CreateSidebarButton("Новий розрахунок");
            btnNewCalc.Click += BtnNewCalculation_Click;
            btnImport = CreateSidebarButton("Імпорт даних");
            btnImport.Click += BtnImport_Click;
            btnExport = CreateSidebarButton("Експорт");
            btnExport.Click += BtnExport_Click;
            btnAbout = CreateSidebarButton("Про програму");
            btnAbout.Click += BtnAbout_Click;

            pnlMenu.Controls.Add(btnNewCalc);
            pnlMenu.Controls.Add(btnImport);
            pnlMenu.Controls.Add(btnExport);
            
            btnStats = CreateSidebarButton("Статистика");
            btnStats.Click += (s, e) => NavigateTo(pnlStatsView);
            pnlMenu.Controls.Add(btnStats);
            
            pnlMenu.Controls.Add(btnAbout);
            pnlSidebar.Controls.Add(pnlMenu);

            // Language Toggle Switch at the bottom of Sidebar
            var pnlLangContainer = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, Width = 240, Height = 75, Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
            lblLangHeader = new Label { Text = "Мова / Language", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 9, FontStyle.Bold), AutoSize = true, Margin = new Padding(80, 0, 0, 8) };
            langToggle = new LanguageToggle { Margin = new Padding(80, 0, 0, 0) };
            langToggle.CheckedChanged += LangToggle_CheckedChanged;

            pnlLangContainer.Controls.Add(lblLangHeader);
            pnlLangContainer.Controls.Add(langToggle);
            pnlSidebar.Controls.Add(pnlLangContainer);
            pnlSidebar.Resize += (s, e) => pnlLangContainer.Location = new Point(0, pnlSidebar.Height - 85);
 
            // --- Workspace Panel (Content Area) ---
            pnlWorkspace = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(240, 244, 248) };
            pnlWorkspace.SizeChanged += (s, e) => ArrangeResponsiveLayout();
            
            // Stats Cards
            card1 = new RoundedPanel { BackColor = Color.White, CornerRadius = 8, Padding = new Padding(15, 12, 15, 12) };
            lblTotalCarsHeader = new Label { Text = "Всього авто", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Location = new Point(15, 10) };
            lblTotalCarsVal = new Label { Text = "0", ForeColor = Color.FromArgb(26, 54, 93), Font = new Font("Segoe UI", 18, FontStyle.Bold), AutoSize = true, Location = new Point(12, 28) };
            card1.Controls.Add(lblTotalCarsHeader);
            card1.Controls.Add(lblTotalCarsVal);

            card2 = new RoundedPanel { BackColor = Color.White, CornerRadius = 8, Padding = new Padding(15, 12, 15, 12) };
            lblAvgFuelHeader = new Label { Text = "Середня витрата", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Location = new Point(15, 10) };
            lblAvgFuelVal = new Label { Text = "—", ForeColor = Color.FromArgb(26, 54, 93), Font = new Font("Segoe UI", 18, FontStyle.Bold), AutoSize = true, Location = new Point(12, 28) };
            card2.Controls.Add(lblAvgFuelHeader);
            card2.Controls.Add(lblAvgFuelVal);

            card3 = new RoundedPanel { BackColor = Color.White, CornerRadius = 8, Padding = new Padding(15, 12, 15, 12) };
            lblBestResultHeader = new Label { Text = "Найкращий результат", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Location = new Point(15, 10) };
            lblBestResultVal = new Label { Text = "—", ForeColor = Color.FromArgb(47, 133, 90), Font = new Font("Segoe UI", 18, FontStyle.Bold), AutoSize = true, Location = new Point(12, 28) };
            card3.Controls.Add(lblBestResultHeader);
            card3.Controls.Add(lblBestResultVal);

            pnlWorkspace.Controls.Add(card1);
            pnlWorkspace.Controls.Add(card2);
            pnlWorkspace.Controls.Add(card3);

            // DataGrid Card Container
            pnlDataGridContainer = new RoundedPanel { BackColor = Color.White, CornerRadius = 12 };
            lblVehicleListHeader = new Label { Text = "Список транспортних засобів", ForeColor = Color.FromArgb(45, 55, 72), Font = new Font("Segoe UI", 11, FontStyle.Bold), AutoSize = true, Location = new Point(20, 18) };

            btnClearAll = CreateStyledButton("Очистити все", "OutlineDanger");
            btnClearAll.Click += BtnClearAll_Click;
            btnEditVehicle = CreateStyledButton("Змінити дані", "Secondary");
            btnEditVehicle.Click += BtnEditVehicle_Click;
            btnDeleteVehicle = CreateStyledButton("Видалити вибране", "Danger");
            btnDeleteVehicle.Click += BtnDeleteVehicle_Click;

            // Context Menu Setup
            dgvContextMenu = new ContextMenuStrip();
            menuDelete = new ToolStripMenuItem { Text = "Видалити" };
            menuDelete.Click += MenuItemDelete_Click;
            dgvContextMenu.Items.Add(menuDelete);

            // Styled DataGridView
            dgvVehicles = new DataGridView
            {
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                GridColor = Color.FromArgb(226, 232, 240),
                RowHeadersVisible = false,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                ReadOnly = true,
                EnableHeadersVisualStyles = false,
                RowTemplate = { Height = 36 },
                ColumnHeadersHeight = 36,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                AllowUserToResizeRows = false,
                ContextMenuStrip = dgvContextMenu
            };
            dgvVehicles.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(247, 250, 252);
            dgvVehicles.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(74, 85, 104);
            dgvVehicles.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(247, 250, 252);
            dgvVehicles.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.FromArgb(74, 85, 104);
            dgvVehicles.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9, FontStyle.Bold);
            dgvVehicles.DefaultCellStyle.BackColor = Color.White;
            dgvVehicles.DefaultCellStyle.ForeColor = Color.FromArgb(45, 55, 72);
            dgvVehicles.DefaultCellStyle.Font = new Font("Segoe UI", 9, FontStyle.Regular);
            dgvVehicles.DefaultCellStyle.SelectionBackColor = Color.FromArgb(235, 248, 255);
            dgvVehicles.DefaultCellStyle.SelectionForeColor = Color.FromArgb(43, 108, 176);
            dgvVehicles.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(249, 250, 251);
            dgvVehicles.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            dgvVehicles.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            dgvVehicles.CellFormatting += DgvVehicles_CellFormatting;
            dgvVehicles.MouseDown += DgvVehicles_MouseDown;
            dgvVehicles.RowPrePaint += (s, e) => { e.PaintParts &= ~DataGridViewPaintParts.Focus; };

            dgvVehicles.AutoGenerateColumns = false;
            dgvVehicles.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Name", FillWeight = 200, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            dgvVehicles.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Fuel", FillWeight = 100, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            dgvVehicles.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Distance", FillWeight = 100, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            dgvVehicles.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Result", FillWeight = 110, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            dgvVehicles.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "CostPer100Km", FillWeight = 130, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });

            dgvVehicles.Columns[1].DefaultCellStyle.Format = "G";
            dgvVehicles.Columns[2].DefaultCellStyle.Format = "G";
            dgvVehicles.Columns[3].DefaultCellStyle.Format = "F2";
            dgvVehicles.Columns[4].DefaultCellStyle.Format = "F2";

            dgvVehicles.DataSource = _vehicles;

            pnlDataGridContainer.Controls.Add(lblVehicleListHeader);
            pnlDataGridContainer.Controls.Add(btnClearAll);
            pnlDataGridContainer.Controls.Add(btnEditVehicle);
            pnlDataGridContainer.Controls.Add(btnDeleteVehicle);
            pnlDataGridContainer.Controls.Add(dgvVehicles);
            pnlWorkspace.Controls.Add(pnlDataGridContainer);

            // Inputs Card Container
            pnlInputs = new RoundedPanel { BackColor = Color.White, CornerRadius = 8, Padding = new Padding(20, 15, 20, 15) };
            
            lblInputNameHeader = new Label { Text = "Назва авто", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Location = new Point(20, 8) };
            pnlInputName = CreateModernTextBox(out txtInputName);

            lblInputFuelHeader = new Label { Text = "Витрата (л)", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Location = new Point(220, 8) };
            pnlInputFuel = CreateModernTextBox(out txtInputFuel);

            lblInputDistanceHeader = new Label { Text = "Відстань (км)", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Location = new Point(370, 8) };
            pnlInputDistance = CreateModernTextBox(out txtInputDistance);

            lblInputPriceHeader = new Label { Text = "Ціна (грн/л)", ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Location = new Point(520, 8) };
            pnlInputPrice = CreateModernTextBox(out txtInputPrice);

            btnAddVehicle = CreateStyledButton("Додати авто", "Primary");
            btnAddVehicle.Click += BtnAddVehicle_Click;

            // Manual positioning of inputs (updated dynamically in ArrangeResponsiveLayout)
            pnlInputs.Controls.Add(lblInputNameHeader);
            pnlInputs.Controls.Add(pnlInputName);
            pnlInputs.Controls.Add(lblInputFuelHeader);
            pnlInputs.Controls.Add(pnlInputFuel);
            pnlInputs.Controls.Add(lblInputDistanceHeader);
            pnlInputs.Controls.Add(pnlInputDistance);
            pnlInputs.Controls.Add(lblInputPriceHeader);
            pnlInputs.Controls.Add(pnlInputPrice);
            pnlInputs.Controls.Add(btnAddVehicle);
            pnlWorkspace.Controls.Add(pnlInputs);
 
            pnlWorkspace.Controls.Add(pnlInputs);
 
            InitializeNavigation();
            
            this.Controls.Add(pnlSidebar);
            this.Controls.Add(pnlTitle);
        }

        private void InitializeNavigation()
        {
            pnlViewsContainer = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(240, 244, 248) };
            
            pnlViewsContent = new Panel { Dock = DockStyle.Fill };
            pnlWorkspace.Dock = DockStyle.Fill;
            pnlViewsContent.Controls.Add(pnlWorkspace);
            _currentView = pnlWorkspace;

            pnlViewsContainer.Controls.Add(pnlViewsContent);
            this.Controls.Add(pnlViewsContainer);

            BuildAboutView();
            BuildStatsView();
            UpdateNavButtons();
        }

        private Panel CreateNavBar()
        {
            var pnlTop = new Panel { Height = 60, Dock = DockStyle.Top, BackColor = Color.FromArgb(247, 250, 252) };
            var btnHome = CreateStyledButton(GetText("Головна", "Home"), "Primary");
            btnHome.Width = 100;
            btnHome.Location = new Point(20, 10);
            btnHome.Click += (s, e) => NavigateHome();
            
            var btnBack = CreateStyledButton(GetText("Назад", "Back"), "Secondary");
            btnBack.Width = 100;
            btnBack.Location = new Point(130, 10);
            btnBack.Click += (s, e) => NavigateBack();
            
            pnlTop.Controls.Add(btnHome);
            pnlTop.Controls.Add(btnBack);
            return pnlTop;
        }

        private void BuildAboutView()
        {
            pnlAboutView = new Panel { BackColor = Color.FromArgb(247, 250, 252), Dock = DockStyle.Fill };

            var pnlDraw = new Panel { Dock = DockStyle.Fill };
            pnlDraw.Resize += (s, e) => pnlDraw.Invalidate();
            pnlDraw.Paint += (s, ev) =>
            {
                var g = ev.Graphics;
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                g.Clear(Color.FromArgb(247, 250, 252));

                int W = pnlDraw.Width;
                int H = pnlDraw.Height;
                int pad = Math.Max(30, W / 15);
                int cy = 30;

                // ── LOGO ──────────────────────────────────────────────────────
                int iconSize = 44;
                int logoX = W / 2 - 100;
                DrawDropletIcon(g, new Rectangle(logoX, cy, iconSize, iconSize), Color.FromArgb(0, 120, 212));
                using (var fBold = new Font("Segoe UI", 22, FontStyle.Bold))
                using (var fReg  = new Font("Segoe UI", 22, FontStyle.Regular))
                using (var bDark = new SolidBrush(Color.FromArgb(30, 41, 59)))
                using (var bBlue = new SolidBrush(Color.FromArgb(0, 120, 212)))
                {
                    float w1 = g.MeasureString("Fuel", fBold).Width - 8;
                    float tx = logoX + iconSize + 10;
                    g.DrawString("Fuel", fBold, bDark, tx, cy + 4);
                    g.DrawString("Calc", fReg,  bBlue, tx + w1, cy + 4);
                }
                cy += iconSize + 8;

                // ── TAGLINE ──────────────────────────────────────────────────
                string tagline = GetText(
                    "Розумний облік палива для вашого автопарку",
                    "Smart fuel tracking for your vehicle fleet");
                using (var fTag = new Font("Segoe UI", 11, FontStyle.Italic))
                using (var bTag = new SolidBrush(Color.FromArgb(113, 128, 150)))
                {
                    var sz = g.MeasureString(tagline, fTag);
                    g.DrawString(tagline, fTag, bTag, (W - sz.Width) / 2f, cy);
                }
                cy += 28;

                // ── SEPARATOR ────────────────────────────────────────────────
                using (var pen = new Pen(Color.FromArgb(226, 232, 240), 1))
                    g.DrawLine(pen, pad, cy, W - pad, cy);
                cy += 16;

                // ── FEATURE CARDS (2×3 grid) ──────────────────────────────
                var titlesUA = new[] { "Розрахунок витрат",     "Авто-збереження",           "Двомовний UI",                "Експорт звітів",                "Undo / Відміна",               "Графік і Статистика" };
                var titlesEN = new[] { "Smart Calculation",     "Auto-Save History",         "Bilingual UI",                "Report Export",                 "Undo Function",                "Chart & Statistics" };
                var textsUA  = new[] {
                    "Середня витрата, повна вартість\nі витрати на 100 км — миттєво.",
                    "Усі дані зберігаються у JSON\nавтоматично. Нічого не загублено.",
                    "Повна підтримка 🇺🇦 UA та 🇬🇧 EN.\nПеремикайся одним кліком.",
                    "Excel XLSX з графіком та PDF\nдля швидкого друку та архіву.",
                    "Натисни Ctrl+Z — і відновиш\nбудь-яке видалення миттєво.",
                    "Стовпчикова діаграма у реальному\nчасі, що масштабується."
                };
                var textsEN  = new[] {
                    "Avg consumption, total cost\nand per-100km — instantly.",
                    "All data auto-saved to JSON.\nNothing ever gets lost.",
                    "Full 🇺🇦 UA and 🇬🇧 EN support.\nSwitch with one click.",
                    "Excel XLSX with chart & PDF\nready for print and archive.",
                    "Press Ctrl+Z to instantly undo\nany deletion or clear action.",
                    "Live bar chart that scales\nto any window size."
                };
                var icons = new[] { "📊", "💾", "🌐", "📂", "↩", "📈" };

                string[] titles = !_isEnglish ? titlesUA : titlesEN;
                string[] texts  = !_isEnglish ? textsUA  : textsEN;

                int cols = 3;
                int rows = 2;
                int gapX = 14, gapY = 12;
                int cardW = (W - pad * 2 - gapX * (cols - 1)) / cols;
                int cardH = Math.Max(90, (H - cy - 80 - gapY * (rows - 1)) / rows);
                if (cardH > 130) cardH = 130;

                for (int i = 0; i < 6; i++)
                {
                    int col = i % cols;
                    int row = i / cols;
                    int cx2 = pad + col * (cardW + gapX);
                    int cy2 = cy + row * (cardH + gapY);
                    var cardRect = new Rectangle(cx2, cy2, cardW, cardH);

                    // Card shadow
                    using (var shadowBrush = new SolidBrush(Color.FromArgb(10, 0, 0, 0)))
                        g.FillRectangle(shadowBrush, cardRect.X + 2, cardRect.Y + 2, cardRect.Width, cardRect.Height);

                    // Card bg
                    using (var path = CreateRoundedRect(cardRect, 10))
                    using (var bgBrush = new SolidBrush(Color.White))
                        g.FillPath(bgBrush, path);

                    // Left accent stripe
                    var stripe = new Rectangle(cardRect.X, cardRect.Y + 8, 4, cardRect.Height - 16);
                    using (var stripePath = CreateRoundedRect(stripe, 2))
                    using (var stripeB = new SolidBrush(Color.FromArgb(0, 120, 212)))
                        g.FillPath(stripeB, stripePath);

                    // Icon
                    using (var fIcon = new Font("Segoe UI Emoji", 16))
                    using (var bIcon = new SolidBrush(Color.FromArgb(0, 120, 212)))
                        g.DrawString(icons[i], fIcon, bIcon, cardRect.X + 14, cardRect.Y + 12);

                    // Title
                    using (var fT = new Font("Segoe UI", 9, FontStyle.Bold))
                    using (var bT = new SolidBrush(Color.FromArgb(30, 41, 59)))
                        g.DrawString(titles[i], fT, bT, cardRect.X + 14, cardRect.Y + 38);

                    // Body text
                    using (var fB = new Font("Segoe UI", 8))
                    using (var bB = new SolidBrush(Color.FromArgb(100, 116, 139)))
                    {
                        var textRect = new RectangleF(cardRect.X + 14, cardRect.Y + 55, cardRect.Width - 20, cardRect.Height - 58);
                        g.DrawString(texts[i], fB, bB, textRect);
                    }
                }
                cy += rows * cardH + (rows - 1) * gapY + 16;

                // ── SEPARATOR ────────────────────────────────────────────────
                using (var pen = new Pen(Color.FromArgb(226, 232, 240), 1))
                    g.DrawLine(pen, pad, cy, W - pad, cy);
                cy += 10;

                // ── TECH STACK CHIPS ─────────────────────────────────────────
                string[] chips = { "C#", ".NET 4.7.2", "WinForms", "EPPlus", "PdfSharp", "GDI+" };
                int chipX = pad;
                foreach (var chip in chips)
                {
                    using (var fC = new Font("Segoe UI", 8, FontStyle.Bold))
                    {
                        var sz = g.MeasureString(chip, fC);
                        int cw = (int)sz.Width + 16;
                        int ch = 22;
                        var chipRect = new Rectangle(chipX, cy, cw, ch);
                        using (var chipPath = CreateRoundedRect(chipRect, 11))
                        using (var chipBg = new SolidBrush(Color.FromArgb(235, 245, 255)))
                        using (var chipPen = new Pen(Color.FromArgb(190, 220, 255), 1))
                        using (var chipText = new SolidBrush(Color.FromArgb(0, 100, 180)))
                        {
                            g.FillPath(chipBg, chipPath);
                            g.DrawPath(chipPen, chipPath);
                            g.DrawString(chip, fC, chipText, chipRect.X + 8, chipRect.Y + 4);
                        }
                        chipX += cw + 8;
                        if (chipX > W - pad - 60) { chipX = pad; cy += ch + 5; }
                    }
                }
                cy += 32;

                // ── COPYRIGHT ─────────────────────────────────────────────────
                string copy = GetText(
                    "© 2026 FuelCalc Pro  •  Ліцензія MIT  •  Навчальний проект",
                    "© 2026 FuelCalc Pro  •  MIT License  •  Academic Project");
                using (var fCopy = new Font("Segoe UI", 8))
                using (var bCopy = new SolidBrush(Color.FromArgb(160, 174, 192)))
                {
                    var sz = g.MeasureString(copy, fCopy);
                    g.DrawString(copy, fCopy, bCopy, (W - sz.Width) / 2f, cy);
                }
            };

            pnlAboutView.Controls.Add(pnlDraw);
            pnlAboutView.Controls.Add(CreateNavBar());
        }

        private System.Drawing.Drawing2D.GraphicsPath CreateRoundedRect(Rectangle rect, int radius)
        {
            var path = new System.Drawing.Drawing2D.GraphicsPath();
            int d = radius * 2;
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }


        private void BuildStatsView()
        {
            pnlStatsView = new Panel { BackColor = Color.White, Dock = DockStyle.Fill };
            
            pnlChartPanel = new Panel { Dock = DockStyle.Fill };
            var pnlChart = pnlChartPanel;
            pnlChart.Resize += (s, e) => pnlChart.Invalidate();
            pnlChart.Paint += (s, e) => 
            {
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                e.Graphics.Clear(Color.White);
                
                string title = GetText("Графік витрати палива (л)", "Fuel Consumption Chart (L)");
                using (var fontTitle = new Font("Segoe UI", 16, FontStyle.Bold))
                using (var brushTitle = new SolidBrush(Color.FromArgb(45, 55, 72)))
                {
                    e.Graphics.DrawString(title, fontTitle, brushTitle, new Point(20, 20));
                }

                if (_vehicles.Count == 0)
                {
                    using (var fontMsg = new Font("Segoe UI", 12))
                    using (var brushMsg = new SolidBrush(Color.FromArgb(113, 128, 150)))
                    {
                        var size = e.Graphics.MeasureString(GetText("Немає даних для графіка", "No data for chart"), fontMsg);
                        e.Graphics.DrawString(GetText("Немає даних для графіка", "No data for chart"), fontMsg, brushMsg, new Point((pnlChart.Width - (int)size.Width)/2, pnlChart.Height/2));
                    }
                    return;
                }

                int maxBarHeight = pnlChart.Height - 150;
                if (maxBarHeight < 50) maxBarHeight = 50;

                double maxFuel = 0;
                foreach(var v in _vehicles) { if (v.Fuel > maxFuel) maxFuel = v.Fuel; }
                if (maxFuel == 0) maxFuel = 1;

                int gap = 20;
                int totalWidthNeeded = _vehicles.Count * (50 + gap) - gap;
                int barWidth = 50;
                
                if (totalWidthNeeded > pnlChart.Width - 100)
                {
                    barWidth = (pnlChart.Width - 100 - (gap * (_vehicles.Count - 1))) / _vehicles.Count;
                    if (barWidth < 10) barWidth = 10;
                    totalWidthNeeded = _vehicles.Count * (barWidth + gap) - gap;
                }

                int startX = (pnlChart.Width - totalWidthNeeded) / 2;
                if (startX < 20) startX = 20;
                int startY = pnlChart.Height - 60;

                for (int i = 0; i < _vehicles.Count; i++)
                {
                    var v = _vehicles[i];
                    int barHeight = (int)((v.Fuel / maxFuel) * maxBarHeight);
                    var rect = new Rectangle(startX + i * (barWidth + gap), startY - barHeight, barWidth, barHeight);
                    
                    using (var brush = new SolidBrush(Color.FromArgb(0, 120, 212)))
                    {
                        e.Graphics.FillRectangle(brush, rect);
                    }
                    
                    using (var fontLabel = new Font("Segoe UI", 8))
                    using (var brushLabel = new SolidBrush(Color.FromArgb(74, 85, 104)))
                    {
                        string nameLabel = v.Name.Length > 10 ? v.Name.Substring(0, 10) + ".." : v.Name;
                        var lblSize = e.Graphics.MeasureString(nameLabel, fontLabel);
                        e.Graphics.DrawString(nameLabel, fontLabel, brushLabel, new Point(rect.X + (rect.Width - (int)lblSize.Width)/2, startY + 5));
                        
                        string valLabel = v.Fuel.ToString("F1");
                        var valSize = e.Graphics.MeasureString(valLabel, fontLabel);
                        e.Graphics.DrawString(valLabel, fontLabel, brushLabel, new Point(rect.X + (rect.Width - (int)valSize.Width)/2, rect.Y - 20));
                    }
                }
            };

            pnlStatsView.Controls.Add(pnlChart);
            pnlStatsView.Controls.Add(CreateNavBar());
        }

        private void NavigateTo(Control view)
        {
            if (_currentView != view)
            {
                _viewHistory.Push(_currentView);
                if (!pnlViewsContent.Controls.Contains(view))
                {
                    view.Dock = DockStyle.Fill;
                    pnlViewsContent.Controls.Add(view);
                }
                view.BringToFront();
                _currentView = view;
                UpdateNavButtons();
            }
        }

        private void NavigateBack()
        {
            if (_viewHistory.Count > 0)
            {
                var prevView = _viewHistory.Pop();
                prevView.BringToFront();
                _currentView = prevView;
                UpdateNavButtons();
            }
        }

        private void NavigateHome()
        {
            if (_currentView != pnlWorkspace)
            {
                _viewHistory.Clear();
                pnlWorkspace.BringToFront();
                _currentView = pnlWorkspace;
                UpdateNavButtons();
            }
        }

        private void UpdateNavButtons()
        {
            string homeTxt = GetText("Головна", "Home");
            string backTxt = GetText("Назад", "Back");
            
            // Apply text to any buttons in About and Stats views dynamically
            if (pnlAboutView != null)
            {
                foreach(Control c in pnlAboutView.Controls) {
                    if (c is Panel p) {
                        foreach(Control bc in p.Controls) {
                            if (bc is Button b) {
                                if (b.Text.Contains("Головна") || b.Text.Contains("Home")) b.Text = homeTxt;
                                if (b.Text.Contains("Назад") || b.Text.Contains("Back")) b.Text = backTxt;
                            }
                        }
                    }
                }
            }
            if (pnlStatsView != null)
            {
                foreach(Control c in pnlStatsView.Controls) {
                    if (c is Panel p) {
                        foreach(Control bc in p.Controls) {
                            if (bc is Button b) {
                                if (b.Text.Contains("Головна") || b.Text.Contains("Home")) b.Text = homeTxt;
                                if (b.Text.Contains("Назад") || b.Text.Contains("Back")) b.Text = backTxt;
                            }
                        }
                    }
                }
            }
        }

        private void ArrangeResponsiveLayout()
        {
            if (pnlWorkspace == null) return;

            int margin = 20;

            // Stats cards bounding box
            int totalStatsWidth = pnlWorkspace.Width - margin * 2;
            int cardWidth = (totalStatsWidth - margin * 2) / 3;
            card1.SetBounds(margin, margin, cardWidth, 75);
            card2.SetBounds(margin + cardWidth + margin, margin, cardWidth, 75);
            card3.SetBounds(margin + (cardWidth + margin) * 2, margin, cardWidth, 75);

            // Inputs Card positioning at the bottom
            int inputsHeight = 80;
            pnlInputs.SetBounds(margin, pnlWorkspace.Height - inputsHeight - margin, pnlWorkspace.Width - margin * 2, inputsHeight);

            // Arrange controls inside Inputs Card dynamically
            int btnAddWidth = 140;
            int totalInputsWidth = pnlInputs.Width - 40; // Subtract padding
            int remainingWidth = totalInputsWidth - btnAddWidth - 15 * 4; // 4 gaps between 5 elements
            
            // We have 4 inputs: Name, Fuel, Distance, Price.
            // Let Name be 2 parts, others 1 part. Total = 5 parts.
            int partWidth = remainingWidth / 5;
            int nameWidth = partWidth * 2;
            int fuelWidth = partWidth;
            int distWidth = partWidth;
            int priceWidth = remainingWidth - nameWidth - fuelWidth - distWidth; // to avoid rounding error
            
            int currentX = 20;

            // Name
            lblInputNameHeader.Location = new Point(currentX, 10);
            pnlInputName.SetBounds(currentX, 32, nameWidth, 36);
            currentX += nameWidth + 15;

            // Fuel
            lblInputFuelHeader.Location = new Point(currentX, 10);
            pnlInputFuel.SetBounds(currentX, 32, fuelWidth, 36);
            currentX += fuelWidth + 15;

            // Distance
            lblInputDistanceHeader.Location = new Point(currentX, 10);
            pnlInputDistance.SetBounds(currentX, 32, distWidth, 36);
            currentX += distWidth + 15;

            // Price
            lblInputPriceHeader.Location = new Point(currentX, 10);
            pnlInputPrice.SetBounds(currentX, 32, priceWidth, 36);
            currentX += priceWidth + 15;

            // Button
            btnAddVehicle.SetBounds(currentX, 32, btnAddWidth, 36);

            // DataGrid Card positioning in the middle
            int dgY = card1.Bottom + margin;
            int dgHeight = pnlInputs.Top - dgY - margin;
            pnlDataGridContainer.SetBounds(margin, dgY, pnlWorkspace.Width - margin * 2, dgHeight);

            // Position headers inside Grid card
            lblVehicleListHeader.Location = new Point(20, 18);
            
            // Align action buttons on the right side of header with optimized widths
            int btnDeleteWidth = 135;
            int btnEditWidth = 115;
            int btnClearWidth = 115;
            int btnGap = 8;
            btnDeleteVehicle.SetBounds(pnlDataGridContainer.Width - btnDeleteWidth - 20, 12, btnDeleteWidth, 32);
            btnEditVehicle.SetBounds(btnDeleteVehicle.Left - btnGap - btnEditWidth, 12, btnEditWidth, 32);
            btnClearAll.SetBounds(btnEditVehicle.Left - btnGap - btnClearWidth, 12, btnClearWidth, 32);

            // Responsive Header Text to prevent overlap on small screens
            string defaultHeader = GetText("Список транспортних засобів", "Vehicle Registry");
            string shortHeader = GetText("Транспортні засоби", "Vehicle Registry");
            lblVehicleListHeader.Text = defaultHeader;
            
            if (20 + lblVehicleListHeader.PreferredWidth + 15 > btnClearAll.Left)
            {
                lblVehicleListHeader.Text = shortHeader;
            }

            // DataGridView layout
            dgvVehicles.SetBounds(20, 52, pnlDataGridContainer.Width - 40, pnlDataGridContainer.Height - 72);
        }

        private Button CreateTitleBarButton(string text, Color bg, Color hoverBg, Color hoverFg)
        {
            var btn = new Button
            {
                Text = text,
                Size = new Size(45, 30),
                FlatStyle = FlatStyle.Flat,
                BackColor = bg,
                ForeColor = Color.FromArgb(74, 85, 104),
                Font = new Font("Segoe UI", 9, FontStyle.Regular),
                Margin = new Padding(0),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = hoverBg;
            btn.MouseEnter += (s, e) => btn.ForeColor = hoverFg;
            btn.MouseLeave += (s, e) => btn.ForeColor = Color.FromArgb(74, 85, 104);
            return btn;
        }

        private Button CreateSidebarButton(string text)
        {
            var btn = new Button
            {
                Text = "  " + text,
                Size = new Size(200, 42),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.Transparent,
                ForeColor = Color.FromArgb(74, 85, 104),
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, 0, 8)
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(237, 242, 247);
            btn.FlatAppearance.MouseDownBackColor = Color.FromArgb(226, 232, 240);
            
            btn.MouseEnter += (s, e) => btn.ForeColor = Color.FromArgb(0, 120, 212);
            btn.MouseLeave += (s, e) => btn.ForeColor = Color.FromArgb(74, 85, 104);
            return btn;
        }

        private Button CreateStyledButton(string text, string style)
        {
            var btn = new Button
            {
                Text = text,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Size = new Size(110, 32),
                Margin = new Padding(0)
            };
            btn.FlatAppearance.BorderSize = 0;

            if (style == "Primary")
            {
                btn.BackColor = Color.FromArgb(0, 120, 212);
                btn.ForeColor = Color.White;
                btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(16, 110, 190);
                btn.FlatAppearance.MouseDownBackColor = Color.FromArgb(10, 95, 168);
            }
            else if (style == "Danger")
            {
                btn.BackColor = Color.FromArgb(229, 62, 62);
                btn.ForeColor = Color.White;
                btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(197, 48, 48);
                btn.FlatAppearance.MouseDownBackColor = Color.FromArgb(155, 44, 44);
            }
            else if (style == "Secondary")
            {
                btn.BackColor = Color.FromArgb(237, 242, 247);
                btn.ForeColor = Color.FromArgb(74, 85, 104);
                btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(226, 232, 240);
                btn.FlatAppearance.MouseDownBackColor = Color.FromArgb(203, 213, 223);
            }
            else if (style == "OutlineDanger")
            {
                btn.BackColor = Color.Transparent;
                btn.ForeColor = Color.FromArgb(229, 62, 62);
                btn.FlatAppearance.BorderSize = 1;
                btn.FlatAppearance.BorderColor = Color.FromArgb(229, 62, 62);
                btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(254, 242, 242);
                btn.FlatAppearance.MouseDownBackColor = Color.FromArgb(254, 226, 226);
            }
            else
            {
                btn.BackColor = Color.FromArgb(226, 232, 240);
                btn.ForeColor = Color.FromArgb(45, 55, 72);
                btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(203, 213, 223);
            }

            return btn;
        }

        private Panel CreateModernTextBox(out TextBox textBox, string defaultText = "")
        {
            var pnl = new Panel
            {
                Size = new Size(180, 36),
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(8, 10, 8, 10)
            };
            
            var tb = new TextBox
            {
                Text = defaultText,
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = Color.FromArgb(45, 55, 72),
                Font = new Font("Segoe UI", 10, FontStyle.Regular)
            };

            pnl.Paint += (s, e) =>
            {
                var rect = new Rectangle(0, 0, pnl.Width - 1, pnl.Height - 1);
                Color border = tb.Focused ? Color.FromArgb(0, 120, 212) : Color.FromArgb(226, 232, 240);
                using (var pen = new Pen(border, 1))
                {
                    e.Graphics.DrawRectangle(pen, rect);
                }
            };

            tb.GotFocus += (s, e) => { pnl.BackColor = Color.White; tb.BackColor = Color.White; pnl.Invalidate(); };
            tb.LostFocus += (s, e) => { pnl.BackColor = Color.FromArgb(248, 250, 252); tb.BackColor = Color.FromArgb(248, 250, 252); pnl.Invalidate(); };

            pnl.Controls.Add(tb);
            textBox = tb;
            return pnl;
        }

        private System.Drawing.Drawing2D.GraphicsPath GetRoundedRectPath(RectangleF rect, float radius)
        {
            var path = new System.Drawing.Drawing2D.GraphicsPath();
            float diameter = radius * 2;
            path.AddArc(rect.X, rect.Y, diameter, diameter, 180, 90);
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270, 90);
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }

        #endregion

        #region Custom GDI+ Painting

        private void PnlSidebar_Paint(object sender, PaintEventArgs e)
        {
            using (var pen = new Pen(Color.FromArgb(226, 232, 240), 1))
            {
                e.Graphics.DrawLine(pen, pnlSidebar.Width - 1, 0, pnlSidebar.Width - 1, pnlSidebar.Height);
            }
        }

        private void PnlLogo_Paint(object sender, PaintEventArgs e)
        {
            DrawDropletIcon(e.Graphics, new Rectangle(18, 14, 28, 28), Color.FromArgb(0, 120, 212));
            
            using (var font1 = new Font("Segoe UI Variable Display", 18, FontStyle.Bold))
            using (var font2 = new Font("Segoe UI Variable Display", 18, FontStyle.Regular))
            using (var b1 = new SolidBrush(Color.FromArgb(30, 41, 59)))
            using (var b2 = new SolidBrush(Color.FromArgb(0, 120, 212)))
            {
                e.Graphics.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
                e.Graphics.DrawString("Fuel", font1, b1, 55, 12);
                float fuelWidth = e.Graphics.MeasureString("Fuel", font1).Width;
                e.Graphics.DrawString("Calc", font2, b2, 55 + fuelWidth - 8, 12);
            }
        }

        private void DrawDropletIcon(Graphics g, Rectangle rect, Color color)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = new GraphicsPath())
            {
                float scaleX = rect.Width / 24f;
                float scaleY = rect.Height / 24f;
                float dx = rect.X;
                float dy = rect.Y;
                
                Func<float, float, PointF> p = (x, y) => new PointF(dx + x * scaleX, dy + y * scaleY);
                
                path.StartFigure();
                PointF p0 = p(12, 2);
                path.AddBezier(p0, p(12, 2), p(5, 10), p(5, 15));
                path.AddBezier(p(5, 15), p(5, 18.86f), p(8.13f, 22), p(12, 22));
                path.AddBezier(p(12, 22), p(15.87f, 22), p(19, 18.86f), p(19, 15));
                path.AddBezier(p(19, 15), p(19, 10), p(12, 2), p(12, 2));
                path.CloseFigure();
                
                using (var brush = new SolidBrush(color))
                {
                    g.FillPath(brush, path);
                }
            }
        }

        #endregion

        #region Drag and Resize Window Logic

        private void TitleBar_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                if (e.Clicks == 2)
                {
                    ToggleMaximize();
                }
                else
                {
                    _isDragging = true;
                    _dragStartPoint = new Point(e.X, e.Y);
                }
            }
        }

        private void TitleBar_MouseMove(object sender, MouseEventArgs e)
        {
            if (_isDragging)
            {
                Point p = PointToScreen(e.Location);
                this.Location = new Point(p.X - _dragStartPoint.X, p.Y - _dragStartPoint.Y);
            }
        }

        private void TitleBar_MouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                _isDragging = false;
            }
        }

        private void ToggleMaximize()
        {
            if (this.WindowState == FormWindowState.Maximized)
            {
                this.WindowState = FormWindowState.Normal;
                if (btnMaximize != null) btnMaximize.Text = "☐";
            }
            else
            {
                this.WindowState = FormWindowState.Maximized;
                if (btnMaximize != null) btnMaximize.Text = "❐";
            }
        }

        #endregion

        #region Translation & Localization

        private string GetText(string ua, string en)
        {
            return _isEnglish ? en : ua;
        }

        private void LoadSettings()
        {
            try
            {
                if (File.Exists(SettingsFileName))
                {
                    string json = File.ReadAllText(SettingsFileName);
                    var settings = JsonSerializer.Deserialize<AppSettings>(json);
                    if (settings != null)
                    {
                        _isEnglish = settings.Language == "EN";
                    }
                }
            }
            catch { }
        }

        private void SaveSettings()
        {
            try
            {
                var settings = new AppSettings { Language = _isEnglish ? "EN" : "UA" };
                string json = JsonSerializer.Serialize(settings);
                File.WriteAllText(SettingsFileName, json);
            }
            catch { }
        }

        private void LangToggle_CheckedChanged(object sender, EventArgs e)
        {
            _isEnglish = langToggle.IsChecked;
            SaveSettings();
            UpdateUIStrings();
            UpdateStatistics();
        }

        private void UpdateUIStrings()
        {
            if (btnNewCalc == null) return;

            // Navigation
            btnNewCalc.Text = GetText("Новий розрахунок", "New Calculation");
            btnImport.Text = GetText("Імпорт даних", "Import Data");
            btnExport.Text = GetText("Експорт", "Export");
            btnAbout.Text = GetText("Про програму", "About App");
            if (btnStats != null) btnStats.Text = GetText("Статистика", "Statistics");

            lblTotalCarsHeader.Text = GetText("Всього авто", "Total Vehicles");
            lblAvgFuelHeader.Text = GetText("Середня витрата", "Average Fuel");
            lblBestResultHeader.Text = GetText("Найкращий результат", "Best Result");

            // DataGrid Card
            lblVehicleListHeader.Text = GetText("Список транспортних засобів", "Vehicle Registry");
            btnClearAll.Text = GetText("Очистити все", "Clear All");
            btnEditVehicle.Text = GetText("Змінити дані", "Edit Data");
            btnDeleteVehicle.Text = GetText("Видалити вибране", "Delete Selected");

            // Context Menu
            menuDelete.Text = GetText("Видалити", "Delete");

            // DataGrid Columns
            dgvVehicles.Columns[0].HeaderText = GetText("Назва", "Name");
            dgvVehicles.Columns[1].HeaderText = GetText("Витрата", "Fuel");
            dgvVehicles.Columns[2].HeaderText = GetText("Відстань", "Distance");
            dgvVehicles.Columns[3].HeaderText = GetText("Результат", "Result");
            dgvVehicles.Columns[4].HeaderText = GetText("Вартість/100км", "Cost/100km");

            // Inputs Card
            lblInputNameHeader.Text = GetText("Назва авто", "Vehicle Name");
            lblInputFuelHeader.Text = GetText("Витрата (л)", "Fuel (L)");
            lblInputDistanceHeader.Text = GetText("Відстань (км)", "Distance (km)");
            lblInputPriceHeader.Text = GetText("Ціна (грн/л)", "Price (UAH/L)");

            btnAddVehicle.Text = GetText("Додати авто", "Add Vehicle");

            lblLangHeader.Text = GetText("Мова / Language", "Language / Мова");

            if (_toolTip != null)
            {
                _toolTip.SetToolTip(btnClearAll, GetText("Видалити всі записи з таблиці", "Delete all records from table"));
                _toolTip.SetToolTip(btnEditVehicle, GetText("Редагувати поточний вибраний запис", "Edit the currently selected record"));
                _toolTip.SetToolTip(btnDeleteVehicle, GetText("Видалити поточний вибраний запис", "Delete the currently selected record"));
                _toolTip.SetToolTip(txtInputName, GetText("Введіть назву транспортного засобу", "Enter vehicle name"));
                _toolTip.SetToolTip(txtInputFuel, GetText("Введіть витрату пального", "Enter fuel consumption"));
                _toolTip.SetToolTip(txtInputDistance, GetText("Введіть подолану відстань", "Enter traveled distance"));
                _toolTip.SetToolTip(txtInputPrice, GetText("Введіть вартість за літр", "Enter price per liter"));
            }

            UpdateNavButtons();
            
            if (pnlAboutView != null && pnlAboutView.Controls.Count > 0 && pnlAboutView.Controls[0] is Label aboutLbl)
            {
                aboutLbl.Text = GetText(
                    "FuelCalc Pro — сучасний калькулятор витрати палива.\n\nЦя програма допомагає швидко розраховувати та порівнювати витрати пального для різних транспортних засобів, вести історію розрахунків та експортувати звіти у формати Excel та PDF.",
                    "FuelCalc Pro — a modern fuel consumption calculator.\n\nThis application helps to quickly calculate and compare fuel consumption for different vehicles, maintain calculation history, and export reports to Excel and PDF formats."
                );
            }

            if (pnlChartPanel != null) pnlChartPanel.Invalidate();

            ArrangeResponsiveLayout();
            dgvVehicles.Invalidate();
        }

        private void DgvVehicles_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex >= 0 && e.Value != null)
            {
                if (e.ColumnIndex == 1) // Fuel
                {
                    e.Value = $"{Convert.ToDouble(e.Value):G} " + GetText("л", "L");
                    e.FormattingApplied = true;
                }
                else if (e.ColumnIndex == 2) // Distance
                {
                    e.Value = $"{Convert.ToDouble(e.Value):G} " + GetText("км", "km");
                    e.FormattingApplied = true;
                }
                else if (e.ColumnIndex == 3) // Result (consumption)
                {
                    e.Value = $"{Convert.ToDouble(e.Value):F2} " + GetText("л/100км", "L/100km");
                    e.FormattingApplied = true;
                }
                else if (e.ColumnIndex == 4) // CostPer100Km
                {
                    e.Value = $"{Convert.ToDouble(e.Value):F2} " + GetText("грн", "UAH");
                    e.FormattingApplied = true;
                }
            }
        }

        private void DgvVehicles_MouseDown(object sender, MouseEventArgs e)
        {
            var hit = dgvVehicles.HitTest(e.X, e.Y);
            if (hit.Type == DataGridViewHitTestType.None || (hit.Type == DataGridViewHitTestType.Cell && hit.RowIndex < 0))
            {
                dgvVehicles.ClearSelection();
            }
            else if (e.Button == MouseButtons.Right && hit.RowIndex >= 0)
            {
                dgvVehicles.ClearSelection();
                dgvVehicles.Rows[hit.RowIndex].Selected = true;
            }
        }

        #endregion

        #region Custom Dialog Overlay Helper

        private void ShowAlert(string title, string message)
        {
            var okButton = CreateStyledButton(GetText("ОК", "OK"), "Primary");
            okButton.Width = 80;
            okButton.Click += (s, e) => CloseCustomDialog();

            ShowCustomDialog(title, message, null, new Control[] { okButton });
        }

        private void ShowConfirmation(string title, string message, Action onConfirm)
        {
            var noButton = CreateStyledButton(GetText("Ні", "No"), "OutlineDanger");
            noButton.Width = 80;
            noButton.Click += (s, e) => CloseCustomDialog();

            var yesButton = CreateStyledButton(GetText("Так", "Yes"), "Primary");
            yesButton.Width = 80;
            yesButton.Click += (s, e) =>
            {
                CloseCustomDialog();
                onConfirm?.Invoke();
            };

            ShowCustomDialog(title, message, null, new Control[] { noButton, yesButton });
        }

        private void ShowCustomDialog(object title, string message, Control body, Control[] buttons)
        {
            CloseCustomDialog();

            _activeOverlay = new OverlayForm(this);
            _activeOverlay.Show();

            using (_activeDialog = new CustomDialogForm(title, message, body, buttons))
            {
                _activeDialog.ShowDialog(this);
            }
            _activeDialog = null;

            if (_activeOverlay != null)
            {
                _activeOverlay.Close();
                _activeOverlay.Dispose();
                _activeOverlay = null;
            }
            this.Activate();
        }

        private void CloseCustomDialog()
        {
            if (_activeDialog != null)
            {
                _activeDialog.Close();
            }
            if (_activeOverlay != null)
            {
                _activeOverlay.Close();
                _activeOverlay.Dispose();
                _activeOverlay = null;
            }
        }

        #endregion

        #region Core Calculations Logic

        private void UpdateStatistics()
        {
            int count = _vehicles.Count;
            lblTotalCarsVal.Text = count.ToString();

            if (count > 0)
            {
                double avgFuel = _vehicles.Average(v => v.Result);
                double bestResult = _vehicles.Min(v => v.Result);

                lblAvgFuelVal.Text = $"{avgFuel:F2} " + GetText("л/100км", "L/100km");
                lblBestResultVal.Text = $"{bestResult:F2} " + GetText("л/100км", "L/100km");
            }
            else
            {
                lblAvgFuelVal.Text = "—";
                lblBestResultVal.Text = "—";
            }
        }

        private void SaveStateForUndo()
        {
            try
            {
                string json = JsonSerializer.Serialize(_vehicles);
                _undoStack.Push(json);
            }
            catch { }
        }

        private void SaveData()
        {
            try
            {
                var options = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(_vehicles, options);
                File.WriteAllText(HistoryFileName, json);
            }
            catch (Exception ex)
            {
                ShowAlert(GetText("Помилка", "Error"), GetText("Помилка збереження історії: ", "Error saving history: ") + ex.Message);
            }
        }

        private void LoadData()
        {
            if (File.Exists(HistoryFileName))
            {
                try
                {
                    string json = File.ReadAllText(HistoryFileName);
                    var list = JsonSerializer.Deserialize<List<VehicleModel>>(json);
                    if (list != null)
                    {
                        _vehicles.Clear();
                        foreach (var item in list)
                        {
                            _vehicles.Add(item);
                        }
                    }
                }
                catch (Exception ex)
                {
                    ShowAlert(GetText("Помилка", "Error"), GetText("Помилка завантаження історії: ", "Error loading history: ") + ex.Message);
                }
            }
        }

        private bool TryParseDouble(string text, out double value)
        {
            if (string.IsNullOrEmpty(text))
            {
                value = 0;
                return false;
            }
            text = text.Replace(',', '.');
            return double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out value);
        }

        #endregion

        #region UI Event Handlers

        private void BtnAddVehicle_Click(object sender, EventArgs e)
        {
            string name = txtInputName.Text?.Trim();
            string fuelText = txtInputFuel.Text?.Trim();
            string distanceText = txtInputDistance.Text?.Trim();
            string priceText = txtInputPrice.Text?.Trim();

            if (string.IsNullOrEmpty(name))
            {
                ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть назву авто.", "Please enter the vehicle name."));
                return;
            }

            if (!TryParseDouble(fuelText, out double fuel) || fuel <= 0)
            {
                ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть коректне значення витрати палива (число > 0).", "Please enter a valid fuel consumption value (number > 0)."));
                return;
            }

            if (!TryParseDouble(distanceText, out double distance) || distance <= 0)
            {
                ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть коректне значення відстані (число > 0).", "Please enter a valid distance value (number > 0)."));
                return;
            }

            if (string.IsNullOrEmpty(priceText))
            {
                priceText = "0";
            }

            if (!TryParseDouble(priceText, out double price) || price < 0)
            {
                ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть коректну ціну палива за літр (число >= 0).", "Please enter a valid fuel price per liter (number >= 0)."));
                return;
            }

            var vehicle = new VehicleModel
            {
                Name = name,
                Fuel = fuel,
                Distance = distance,
                PricePerLiter = price
            };

            SaveStateForUndo();
            _vehicles.Add(vehicle);

            txtInputName.Text = string.Empty;
            txtInputFuel.Text = string.Empty;
            txtInputDistance.Text = string.Empty;
            txtInputPrice.Text = string.Empty;

            UpdateStatistics();
            SaveData();
        }

        private void BtnDeleteVehicle_Click(object sender, EventArgs e)
        {
            DeleteSelectedVehicle();
        }

        private void MenuItemDelete_Click(object sender, EventArgs e)
        {
            DeleteSelectedVehicle();
        }

        private void DeleteSelectedVehicle()
        {
            if (dgvVehicles.SelectedRows.Count > 0)
            {
                var selected = dgvVehicles.SelectedRows[0].DataBoundItem as VehicleModel;
                if (selected != null)
                {
                    ShowConfirmation(
                        GetText("Підтвердження видалення", "Confirm Deletion"),
                        string.Format(GetText("Ви впевнені, що хочете видалити авто '{0}' зі списку?", "Are you sure you want to delete vehicle '{0}' from the list?"), selected.Name),
                        () =>
                        {
                            SaveStateForUndo();
                            _vehicles.Remove(selected);
                            UpdateStatistics();
                            SaveData();
                        }
                    );
                }
            }
            else
            {
                ShowAlert(GetText("Повідомлення", "Message"), GetText("Будь ласка, виберіть авто зі списку для видалення.", "Please select a vehicle from the list to delete."));
            }
        }

        private void BtnEditVehicle_Click(object sender, EventArgs e)
        {
            if (dgvVehicles.SelectedRows.Count == 0)
            {
                ShowAlert(GetText("Повідомлення", "Message"), GetText("Будь ласка, виберіть запис зі списку для редагування.", "Please select a record from the list to edit."));
                return;
            }

            var selected = dgvVehicles.SelectedRows[0].DataBoundItem as VehicleModel;
            if (selected == null) return;

            // Form inputs setup programmatically
            var editPanel = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                Size = new Size(350, 240)
            };

            var nameLabel = new Label { Text = GetText("Назва авто", "Vehicle Name"), ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
            var nameInputPanel = CreateModernTextBox(out TextBox nameInput, selected.Name);
            nameInputPanel.Width = 320;
            nameInputPanel.Margin = new Padding(0, 0, 0, 8);

            var fuelLabel = new Label { Text = GetText("Витрата палива (л)", "Fuel Consumption (L)"), ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
            var fuelInputPanel = CreateModernTextBox(out TextBox fuelInput, selected.Fuel.ToString("G", CultureInfo.InvariantCulture));
            fuelInputPanel.Width = 320;
            fuelInputPanel.Margin = new Padding(0, 0, 0, 8);

            var distLabel = new Label { Text = GetText("Відстань (км)", "Distance (km)"), ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
            var distInputPanel = CreateModernTextBox(out TextBox distInput, selected.Distance.ToString("G", CultureInfo.InvariantCulture));
            distInputPanel.Width = 320;
            distInputPanel.Margin = new Padding(0, 0, 0, 8);

            var priceLabel = new Label { Text = GetText("Ціна палива (грн/л)", "Fuel Price (UAH/L)"), ForeColor = Color.FromArgb(113, 128, 150), Font = new Font("Segoe UI", 8, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
            var priceInputPanel = CreateModernTextBox(out TextBox priceInput, selected.PricePerLiter.ToString("G", CultureInfo.InvariantCulture));
            priceInputPanel.Width = 320;
            priceInputPanel.Margin = new Padding(0, 0, 0, 8);

            editPanel.Controls.Add(nameLabel);
            editPanel.Controls.Add(nameInputPanel);
            editPanel.Controls.Add(fuelLabel);
            editPanel.Controls.Add(fuelInputPanel);
            editPanel.Controls.Add(distLabel);
            editPanel.Controls.Add(distInputPanel);
            editPanel.Controls.Add(priceLabel);
            editPanel.Controls.Add(priceInputPanel);

            var cancelButton = CreateStyledButton(GetText("Скасувати", "Cancel"), "OutlineDanger");
            cancelButton.Width = 90;
            cancelButton.Click += (s, ev) => CloseCustomDialog();

            var saveButton = CreateStyledButton(GetText("Зберегти", "Save"), "Primary");
            saveButton.Width = 90;
            saveButton.Click += (s, ev) =>
            {
                string name = nameInput.Text?.Trim();
                string fuelText = fuelInput.Text?.Trim();
                string distanceText = distInput.Text?.Trim();
                string priceText = priceInput.Text?.Trim();

                if (string.IsNullOrEmpty(name))
                {
                    ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть назву авто.", "Please enter the vehicle name."));
                    return;
                }

                if (!TryParseDouble(fuelText, out double fuel) || fuel <= 0)
                {
                    ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть коректне значення витрати палива (число > 0).", "Please enter a valid fuel consumption value (number > 0)."));
                    return;
                }

                if (!TryParseDouble(distanceText, out double distance) || distance <= 0)
                {
                    ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть коректне значення відстані (число > 0).", "Please enter a valid distance value (number > 0)."));
                    return;
                }

                if (string.IsNullOrEmpty(priceText))
                {
                    priceText = "0";
                }

                if (!TryParseDouble(priceText, out double price) || price < 0)
                {
                    ShowAlert(GetText("Помилка введення", "Input Error"), GetText("Будь ласка, введіть коректну ціну палива (число >= 0).", "Please enter a valid fuel price (number >= 0)."));
                    return;
                }

                SaveStateForUndo();
                selected.Name = name;
                selected.Fuel = fuel;
                selected.Distance = distance;
                selected.PricePerLiter = price;

                CloseCustomDialog();
                UpdateStatistics();
                SaveData();

                dgvVehicles.Invalidate();
            };

            ShowCustomDialog(GetText("Редагування автомобіля", "Edit Vehicle Details"), string.Empty, editPanel, new Control[] { cancelButton, saveButton });
        }

        private void BtnClearAll_Click(object sender, EventArgs e)
        {
            ShowConfirmation(
                GetText("Підтвердження", "Confirmation"),
                GetText("Ви впевнені, що хочете очистити всю історію авто?", "Are you sure you want to clear the entire vehicle history?"),
                () =>
                {
                    SaveStateForUndo();
                    _vehicles.Clear();
                    UpdateStatistics();
                    SaveData();
                }
            );
        }

        private void BtnNewCalculation_Click(object sender, EventArgs e)
        {
            ShowConfirmation(
                GetText("Підтвердження", "Confirmation"),
                GetText("Почати новий розрахунок? Поточні дані будуть стерті.", "Start new calculation? Current data will be erased."),
                () =>
                {
                    SaveStateForUndo();
                    _vehicles.Clear();
                    UpdateStatistics();
                    SaveData();
                }
            );
        }

        
        protected override void WndProc(ref Message m)
        {
            const int WM_NCHITTEST = 0x0084;
            if (m.Msg == WM_NCHITTEST)
            {
                int x = (int)(m.LParam.ToInt64() & 0xFFFF);
                int y = (int)((m.LParam.ToInt64() >> 16) & 0xFFFF);
                System.Drawing.Point pt = PointToClient(new System.Drawing.Point(x, y));
                System.Drawing.Size clientSize = ClientSize;
                
                if (pt.X >= clientSize.Width - 16 && pt.Y >= clientSize.Height - 16) { m.Result = (IntPtr)17; return; } // HTBOTTOMRIGHT
                if (pt.X <= 16 && pt.Y >= clientSize.Height - 16) { m.Result = (IntPtr)16; return; } // HTBOTTOMLEFT
                if (pt.X <= 16 && pt.Y <= 16) { m.Result = (IntPtr)13; return; } // HTTOPLEFT
                if (pt.X >= clientSize.Width - 16 && pt.Y <= 16) { m.Result = (IntPtr)14; return; } // HTTOPRIGHT
                if (pt.Y <= 10) { m.Result = (IntPtr)12; return; } // HTTOP
                if (pt.Y >= clientSize.Height - 10) { m.Result = (IntPtr)15; return; } // HTBOTTOM
                if (pt.X <= 10) { m.Result = (IntPtr)10; return; } // HTLEFT
                if (pt.X >= clientSize.Width - 10) { m.Result = (IntPtr)11; return; } // HTRIGHT
            }
            base.WndProc(ref m);
        }

        private void BtnAbout_Click(object sender, EventArgs e)
        {
            NavigateTo(pnlAboutView);
        }

        #endregion

        #region Exporter Triggers & Core Logic

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (_vehicles.Count == 0)
            {
                ShowAlert(GetText("Попередження", "Warning"), GetText("Немає даних для експорту.", "No data available for export."));
                return;
            }

            var excelButton = CreateStyledButton("Excel (XLSX)", "Primary");
            excelButton.BackColor = Color.FromArgb(16, 124, 65);
            excelButton.Width = 120;
            excelButton.Click += (s, ev) =>
            {
                CloseCustomDialog();
                TriggerExcelExport();
            };

            var pdfButton = CreateStyledButton(GetText("PDF-документ", "PDF Document"), "Primary");
            pdfButton.BackColor = Color.FromArgb(218, 10, 0);
            pdfButton.Width = 120;
            pdfButton.Click += (s, ev) =>
            {
                CloseCustomDialog();
                TriggerPdfExport();
            };

            var cancelButton = CreateStyledButton(GetText("Скасувати", "Cancel"), "OutlineDanger");
            cancelButton.Width = 90;
            cancelButton.Click += (s, ev) => CloseCustomDialog();

            ShowCustomDialog(
                GetText("Експорт звіту", "Export Report"),
                GetText("Оберіть бажаний формат для збереження звіту:", "Select the desired format to save the report:"),
                null,
                new Control[] { excelButton, pdfButton, cancelButton }
            );
        }

        private async void TriggerExcelExport()
        {
            using (var saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter = GetText("Excel файли (*.xlsx)|*.xlsx", "Excel Files (*.xlsx)|*.xlsx");
                saveFileDialog.FileName = GetText("FuelCalculatorExport.xlsx", "FuelCalculatorExport.xlsx");

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = saveFileDialog.FileName;
                    try
                    {
                        await Task.Run(() => ExportToExcel(filePath, _vehicles.ToList()));
                        ShowAlert(GetText("Експорт завершено", "Export Completed"), GetText("Дані успішно експортовано в Excel!", "Data successfully exported to Excel!"));
                    }
                    catch (Exception ex)
                    {
                        ShowAlert(GetText("Помилка", "Error"), GetText($"Помилка при експорті в Excel: {ex.Message}", $"Error exporting to Excel: {ex.Message}"));
                    }
                }
            }
        }

        private async void TriggerPdfExport()
        {
            using (var saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter = GetText("PDF файли (*.pdf)|*.pdf", "PDF Files (*.pdf)|*.pdf");
                saveFileDialog.FileName = GetText("FuelCalculatorExport.pdf", "FuelCalculatorExport.pdf");

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = saveFileDialog.FileName;
                    try
                    {
                        await Task.Run(() => ExportToPdf(filePath, _vehicles.ToList()));
                        ShowAlert(GetText("Експорт завершено", "Export Completed"), GetText("Дані успішно експортовано в PDF!", "Data successfully exported to PDF!"));
                    }
                    catch (Exception ex)
                    {
                        ShowAlert(GetText("Помилка", "Error"), GetText($"Помилка при експорті в PDF: {ex.Message}", $"Error exporting to PDF: {ex.Message}"));
                    }
                }
            }
        }

        private void ExportToExcel(string filePath, List<VehicleModel> list)
        {
            ExcelPackage.License.SetNonCommercialPersonal("FuelCalculator");
            using (var package = new ExcelPackage(new FileInfo(filePath)))
            {
                var worksheet = package.Workbook.Worksheets.Add(GetText("Звіт", "Report"));

                worksheet.Cells[1, 1].Value = GetText("Назва", "Name");
                worksheet.Cells[1, 2].Value = GetText("Витрата (л)", "Fuel (L)");
                worksheet.Cells[1, 3].Value = GetText("Відстань (км)", "Distance (km)");
                worksheet.Cells[1, 4].Value = GetText("Результат (л/100км)", "Consumption (L/100km)");
                worksheet.Cells[1, 5].Value = GetText("Вартість на 100 км (грн)", "Cost per 100 km (UAH)");

                int row = 2;
                foreach (var item in list)
                {
                    worksheet.Cells[row, 1].Value = item.Name;
                    worksheet.Cells[row, 2].Value = item.Fuel;
                    worksheet.Cells[row, 3].Value = item.Distance;
                    worksheet.Cells[row, 4].Value = item.Result;
                    worksheet.Cells[row, 5].Value = item.CostPer100Km;
                    row++;
                }

                worksheet.Cells[row, 1].Value = GetText("Разом", "Total");
                worksheet.Cells[row, 2].Value = list.Sum(v => v.Fuel);
                worksheet.Cells[row, 3].Value = list.Sum(v => v.Distance);
                
                double totalFuel = list.Sum(v => v.Fuel);
                double totalDistance = list.Sum(v => v.Distance);
                if (totalDistance > 0)
                {
                    worksheet.Cells[row, 4].Value = (totalFuel / totalDistance) * 100;
                }
                
                double totalCost = list.Sum(v => v.Fuel * v.PricePerLiter);
                worksheet.Cells[row, 5].Value = totalCost;

                worksheet.Column(2).Style.Numberformat.Format = "#,##0.00";
                worksheet.Column(3).Style.Numberformat.Format = "#,##0.00";
                worksheet.Column(4).Style.Numberformat.Format = "#,##0.00";
                worksheet.Column(5).Style.Numberformat.Format = "#,##0.00";

                using (var range = worksheet.Cells[1, 1, row, 5])
                {
                    range.Style.Border.Top.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Left.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Right.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
                    range.Style.VerticalAlignment = OfficeOpenXml.Style.ExcelVerticalAlignment.Center;
                }

                using (var range = worksheet.Cells[1, 1, 1, 5])
                {
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightGray);
                }

                using (var range = worksheet.Cells[row, 1, row, 5])
                {
                    range.Style.Font.Bold = true;
                    range.Style.Border.Top.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                    range.Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Double;
                }

                worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();

                var chartSheet = package.Workbook.Worksheets.Add(GetText("Графік", "Chart"));
                var chart = chartSheet.Drawings.AddChart("ColumnChart", OfficeOpenXml.Drawing.Chart.eChartType.ColumnClustered);
                chart.SetPosition(1, 0, 1, 0);
                chart.SetSize(650, 450);
                chart.Title.Text = GetText("Витрата пального авто", "Fuel Consumption by Vehicle");

                int lastDataRow = row - 1;
                if (lastDataRow >= 2)
                {
                    var resultRange = worksheet.Cells[2, 4, lastDataRow, 4];
                    var nameRange = worksheet.Cells[2, 1, lastDataRow, 1];
                    var chartSeries = chart.Series.Add(resultRange, nameRange);
                    chartSeries.Header = GetText("Витрата (л/100км)", "Consumption (L/100km)");

                    if (chart.Series.Count > 0)
                    {
                        chart.Series[0].Fill.Style = OfficeOpenXml.Drawing.eFillStyle.SolidFill;
                        chart.Series[0].Fill.SolidFill.Color.SetRgbColor(System.Drawing.Color.FromArgb(0, 120, 212));
                    }
                }

                package.Save();
            }
        }

        private void ExportToPdf(string filePath, List<VehicleModel> list)
        {
            PdfDocument document = new PdfDocument();
            document.Info.Title = GetText("Звіт про витрати пального", "Fuel Consumption Report");

            PdfPage page = document.AddPage();
            page.Size = PdfSharp.PageSize.A4;
            XGraphics gfx = XGraphics.FromPdfPage(page);

            XFont titleFont = new XFont("Segoe UI", 18, XFontStyle.Bold);
            XFont headerFont = new XFont("Segoe UI", 10, XFontStyle.Bold);
            XFont bodyFont = new XFont("Segoe UI", 10, XFontStyle.Regular);
            XFont summaryFont = new XFont("Segoe UI", 10, XFontStyle.Bold);

            gfx.DrawString(GetText("ЗВІТ ПРО ВИТРАТИ ПАЛЬНОГО", "FUEL CONSUMPTION REPORT"), titleFont, XBrushes.Navy, 40, 60);
            
            string dateStr = GetText("Створено: ", "Created: ") + $"{DateTime.Now:dd.MM.yyyy HH:mm}";
            gfx.DrawString(dateStr, bodyFont, XBrushes.Gray, 40, 80);

            gfx.DrawLine(new XPen(XColor.FromArgb(200, 200, 200), 1), 40, 95, 555, 95);

            double startX = 40;
            double startY = 115;
            double rowHeight = 22;

            XRect headerRect = new XRect(startX, startY, 515, rowHeight);
            gfx.DrawRectangle(new XSolidBrush(XColor.FromArgb(211, 211, 211)), headerRect);

            gfx.DrawString(GetText("Назва авто", "Vehicle Name"), headerFont, XBrushes.Black, startX + 5, startY + 15);
            DrawStringRightAligned(gfx, GetText("Витрата (л)", "Fuel (L)"), headerFont, XBrushes.Black, 280, startY + 15);
            DrawStringRightAligned(gfx, GetText("Відстань (км)", "Distance (km)"), headerFont, XBrushes.Black, 360, startY + 15);
            DrawStringRightAligned(gfx, GetText("Результат (л/100км)", "Consumption (L/100km)"), headerFont, XBrushes.Black, 450, startY + 15);
            DrawStringRightAligned(gfx, GetText("Вартість (грн/100км)", "Cost (UAH/100km)"), headerFont, XBrushes.Black, 550, startY + 15);

            double currentY = startY + rowHeight;
            int rowIndex = 0;

            foreach (var item in list)
            {
                if (currentY + rowHeight > 800)
                {
                    page = document.AddPage();
                    page.Size = PdfSharp.PageSize.A4;
                    gfx = XGraphics.FromPdfPage(page);
                    
                    currentY = 40;
                    headerRect = new XRect(startX, currentY, 515, rowHeight);
                    gfx.DrawRectangle(new XSolidBrush(XColor.FromArgb(211, 211, 211)), headerRect);

                    gfx.DrawString(GetText("Назва авто", "Vehicle Name"), headerFont, XBrushes.Black, startX + 5, currentY + 15);
                    DrawStringRightAligned(gfx, GetText("Витрата (л)", "Fuel (L)"), headerFont, XBrushes.Black, 280, currentY + 15);
                    DrawStringRightAligned(gfx, GetText("Відстань (км)", "Distance (km)"), headerFont, XBrushes.Black, 360, currentY + 15);
                    DrawStringRightAligned(gfx, GetText("Результат (л/100км)", "Consumption (L/100km)"), headerFont, XBrushes.Black, 450, currentY + 15);
                    DrawStringRightAligned(gfx, GetText("Вартість (грн/100км)", "Cost (UAH/100km)"), headerFont, XBrushes.Black, 550, currentY + 15);

                    currentY += rowHeight;
                }

                if (rowIndex % 2 == 1)
                {
                    XRect rowRect = new XRect(startX, currentY, 515, rowHeight);
                    gfx.DrawRectangle(new XSolidBrush(XColor.FromArgb(249, 250, 251)), rowRect);
                }

                gfx.DrawLine(new XPen(XColor.FromArgb(226, 232, 240), 1), startX, currentY + rowHeight, 555, currentY + rowHeight);

                gfx.DrawString(item.Name ?? "", bodyFont, XBrushes.Black, startX + 5, currentY + 15);
                DrawStringRightAligned(gfx, item.Fuel.ToString("F2"), bodyFont, XBrushes.Black, 280, currentY + 15);
                DrawStringRightAligned(gfx, item.Distance.ToString("F2"), bodyFont, XBrushes.Black, 360, currentY + 15);
                DrawStringRightAligned(gfx, item.Result.ToString("F2"), bodyFont, XBrushes.Black, 450, currentY + 15);
                DrawStringRightAligned(gfx, item.CostPer100Km.ToString("F2"), bodyFont, XBrushes.Black, 550, currentY + 15);

                currentY += rowHeight;
                rowIndex++;
            }

            if (currentY + 50 > 800)
            {
                page = document.AddPage();
                page.Size = PdfSharp.PageSize.A4;
                gfx = XGraphics.FromPdfPage(page);
                currentY = 40;
            }

            gfx.DrawLine(new XPen(XColor.FromArgb(100, 100, 100), 1.5), startX, currentY + 3, 555, currentY + 3);
            gfx.DrawLine(new XPen(XColor.FromArgb(100, 100, 100), 0.5), startX, currentY + 6, 555, currentY + 6);

            currentY += 12;

            double totalFuel = list.Sum(v => v.Fuel);
            double totalDistance = list.Sum(v => v.Distance);
            double avgConsumption = totalDistance > 0 ? (totalFuel / totalDistance) * 100 : 0;
            double totalCost = list.Sum(v => v.Fuel * v.PricePerLiter);

            gfx.DrawString(GetText("Разом:", "Total:"), summaryFont, XBrushes.Black, startX + 5, currentY + 12);
            DrawStringRightAligned(gfx, totalFuel.ToString("F2"), summaryFont, XBrushes.Black, 280, currentY + 12);
            DrawStringRightAligned(gfx, totalDistance.ToString("F2"), summaryFont, XBrushes.Black, 360, currentY + 12);
            DrawStringRightAligned(gfx, avgConsumption.ToString("F2"), summaryFont, XBrushes.Black, 450, currentY + 12);
            DrawStringRightAligned(gfx, totalCost.ToString("F2"), summaryFont, XBrushes.Black, 550, currentY + 12);

            currentY += 30;
            gfx.DrawString(string.Format(GetText("Загальна вартість витраченого пального: {0:F2} грн", "Total cost of fuel consumed: {0:F2} UAH"), totalCost), summaryFont, XBrushes.Navy, startX + 5, currentY);

            document.Save(filePath);
        }

        private void DrawStringRightAligned(XGraphics gfx, string text, XFont font, XBrush brush, double rightX, double y)
        {
            XSize size = gfx.MeasureString(text, font);
            gfx.DrawString(text, font, brush, rightX - size.Width, y);
        }

        #endregion

        #region Data Import Capabilities

        private void BtnImport_Click(object sender, EventArgs e)
        {
            using (var openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Title = GetText("Оберіть файл для імпорту", "Select file to import");
                openFileDialog.Filter = GetText("Усі підтримувані файли (*.json;*.xlsx;*.csv)|*.json;*.xlsx;*.csv|JSON файли (*.json)|*.json|Excel файли (*.xlsx)|*.xlsx|CSV файли (*.csv)|*.csv",
                                                 "All supported files (*.json;*.xlsx;*.csv)|*.json;*.xlsx;*.csv|JSON files (*.json)|*.json|Excel files (*.xlsx)|*.xlsx|CSV files (*.csv)|*.csv");

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = openFileDialog.FileName;
                    string extension = Path.GetExtension(filePath)?.ToLower();

                    List<VehicleModel> importedList = null;
                    try
                    {
                        if (extension == ".json")
                        {
                            importedList = ParseJsonImport(filePath);
                        }
                        else if (extension == ".xlsx")
                        {
                            importedList = ParseExcelImport(filePath);
                        }
                        else if (extension == ".csv")
                        {
                            importedList = ParseCsvImport(filePath);
                        }
                    }
                    catch (Exception ex)
                    {
                        ShowAlert(GetText("Помилка імпорту", "Import Error"), GetText($"Не вдалося зчитати файл: {ex.Message}", $"Failed to read file: {ex.Message}"));
                        return;
                    }

                    if (importedList == null || importedList.Count == 0)
                    {
                        ShowAlert(GetText("Увага", "Warning"), GetText("Файл не містить жодного коректного запису для імпорту.", "The file does not contain any valid entries for import."));
                        return;
                    }

                    PromptImportAction(importedList);
                }
            }
        }

        private List<VehicleModel> ParseJsonImport(string filePath)
        {
            string json = File.ReadAllText(filePath);
            var list = JsonSerializer.Deserialize<List<VehicleModel>>(json);
            var validatedList = new List<VehicleModel>();
            if (list != null)
            {
                foreach (var item in list)
                {
                    if (!string.IsNullOrEmpty(item.Name) && item.Fuel >= 0 && item.Distance >= 0)
                    {
                        validatedList.Add(item);
                    }
                }
            }
            return validatedList;
        }

        private List<VehicleModel> ParseExcelImport(string filePath)
        {
            var validatedList = new List<VehicleModel>();
            ExcelPackage.License.SetNonCommercialPersonal("FuelCalculator");
            using (var package = new ExcelPackage(new FileInfo(filePath)))
            {
                if (package.Workbook.Worksheets.Count == 0)
                    throw new Exception("Файл Excel не містить робочих аркушів.");

                var ws = package.Workbook.Worksheets[0];
                int rowCount = ws.Dimension?.Rows ?? 0;

                for (int row = 2; row <= rowCount; row++)
                {
                    var nameVal = ws.Cells[row, 1].Value?.ToString();
                    var fuelVal = ws.Cells[row, 2].Value?.ToString();
                    var distVal = ws.Cells[row, 3].Value?.ToString();
                    var priceVal = ws.Cells[row, 4].Value?.ToString();

                    if (string.IsNullOrEmpty(nameVal) && string.IsNullOrEmpty(fuelVal) && string.IsNullOrEmpty(distVal))
                        continue;

                    if (!string.IsNullOrEmpty(nameVal) &&
                        TryParseDouble(fuelVal, out double fuel) && fuel >= 0 &&
                        TryParseDouble(distVal, out double distance) && distance >= 0)
                    {
                        double price = 0;
                        if (!string.IsNullOrEmpty(priceVal))
                        {
                            TryParseDouble(priceVal, out price);
                        }

                        validatedList.Add(new VehicleModel
                        {
                            Name = nameVal,
                            Fuel = fuel,
                            Distance = distance,
                            PricePerLiter = price >= 0 ? price : 0
                        });
                    }
                }
            }
            return validatedList;
        }

        private List<VehicleModel> ParseCsvImport(string filePath)
        {
            var validatedList = new List<VehicleModel>();
            var lines = File.ReadAllLines(filePath, Encoding.UTF8);

            for (int i = 1; i < lines.Length; i++)
            {
                var line = lines[i];
                if (string.IsNullOrWhiteSpace(line)) continue;

                string[] parts = line.Split(';');
                if (parts.Length < 3)
                {
                    parts = line.Split(',');
                }

                if (parts.Length >= 3)
                {
                    string nameVal = parts[0]?.Trim();
                    string fuelVal = parts[1]?.Trim();
                    string distVal = parts[2]?.Trim();
                    string priceVal = parts.Length > 3 ? parts[3]?.Trim() : "0";

                    if (!string.IsNullOrEmpty(nameVal) &&
                        TryParseDouble(fuelVal, out double fuel) && fuel >= 0 &&
                        TryParseDouble(distVal, out double distance) && distance >= 0)
                    {
                        double price = 0;
                        if (!string.IsNullOrEmpty(priceVal))
                        {
                            TryParseDouble(priceVal, out price);
                        }

                        validatedList.Add(new VehicleModel
                        {
                            Name = nameVal,
                            Fuel = fuel,
                            Distance = distance,
                            PricePerLiter = price >= 0 ? price : 0
                        });
                    }
                }
            }
            return validatedList;
        }

        private void PromptImportAction(List<VehicleModel> importedList)
        {
            var mergeButton = CreateStyledButton(GetText("Об'єднати", "Merge"), "Primary");
            mergeButton.Width = 100;
            mergeButton.Click += (s, ev) =>
            {
                CloseCustomDialog();
                SaveStateForUndo();
                foreach (var item in importedList)
                {
                    _vehicles.Add(item);
                }
                UpdateStatistics();
                SaveData();
                ShowAlert(GetText("Імпорт завершено", "Import Completed"), string.Format(GetText("Успішно імпортовано та додано {0} записів.", "Successfully imported and added {0} entries."), importedList.Count));
            };

            var replaceButton = CreateStyledButton(GetText("Замінити", "Replace"), "Secondary");
            replaceButton.Width = 100;
            replaceButton.Click += (s, ev) =>
            {
                CloseCustomDialog();
                SaveStateForUndo();
                _vehicles.Clear();
                foreach (var item in importedList)
                {
                    _vehicles.Add(item);
                }
                UpdateStatistics();
                SaveData();
                ShowAlert(GetText("Імпорт завершено", "Import Completed"), string.Format(GetText("Поточний список очищено, імпортовано {0} нових записів.", "Current list cleared, imported {0} new entries."), importedList.Count));
            };

            var cancelButton = CreateStyledButton(GetText("Скасувати", "Cancel"), "OutlineDanger");
            cancelButton.Width = 90;
            cancelButton.Click += (s, ev) => CloseCustomDialog();

            ShowCustomDialog(
                GetText("Імпорт даних", "Import Data"),
                string.Format(GetText("Знайдено {0} записів у файлі. Бажаєте об'єднати їх з поточними даними чи повністю замінити існуючий список?", "Found {0} entries in the file. Do you want to merge them with the current data or completely replace the existing list?"), importedList.Count),
                null,
                new Control[] { mergeButton, replaceButton, cancelButton }
            );
        }

        private void GenerateSampleFiles()
        {
            try
            {
                // 1. Excel Sample
                string excelSamplePath = "import_sample.xlsx";
                if (!File.Exists(excelSamplePath))
                {
                    ExcelPackage.License.SetNonCommercialPersonal("FuelCalculator");
                    using (var package = new ExcelPackage())
                    {
                        var ws = package.Workbook.Worksheets.Add(GetText("Звіт", "Report"));
                        ws.Cells[1, 1].Value = GetText("Назва авто", "Vehicle Name");
                        ws.Cells[1, 2].Value = GetText("Витрата (л)", "Fuel (L)");
                        ws.Cells[1, 3].Value = GetText("Відстань (км)", "Distance (km)");
                        ws.Cells[1, 4].Value = GetText("Ціна (грн/л)", "Price (UAH/L)");

                        var samples = new[]
                        {
                            new { Name = "Skoda Octavia 1.6 TDI", Fuel = 32.5, Dist = 500.0, Price = 53.80 },
                            new { Name = "Toyota RAV4 Hybrid", Fuel = 48.0, Dist = 640.0, Price = 56.50 },
                            new { Name = "Volkswagen Golf VII", Fuel = 28.2, Dist = 480.0, Price = 54.00 },
                            new { Name = "BMW 530d xDrive", Fuel = 55.0, Dist = 850.0, Price = 57.20 },
                            new { Name = "Renault Megane 1.5 dCi", Fuel = 22.5, Dist = 450.0, Price = 52.90 }
                        };

                        for (int i = 0; i < samples.Length; i++)
                        {
                            ws.Cells[i + 2, 1].Value = samples[i].Name;
                            ws.Cells[i + 2, 2].Value = samples[i].Fuel;
                            ws.Cells[i + 2, 3].Value = samples[i].Dist;
                            ws.Cells[i + 2, 4].Value = samples[i].Price;
                        }

                        using (var range = ws.Cells["A1:D1"])
                        {
                            range.Style.Font.Bold = true;
                            range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                            range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(240, 244, 248));
                        }
                        ws.Cells[ws.Dimension.Address].AutoFitColumns();

                        package.SaveAs(new FileInfo(excelSamplePath));
                    }
                }

                // 2. JSON Sample
                string jsonSamplePath = "import_sample.json";
                if (!File.Exists(jsonSamplePath))
                {
                    string jsonContent = @"[
  {
    ""Name"": ""Skoda Octavia 1.6 TDI"",
    ""Fuel"": 32.5,
    ""Distance"": 500.0,
    ""PricePerLiter"": 53.80
  },
  {
    ""Name"": ""Toyota RAV4 Hybrid"",
    ""Fuel"": 48.0,
    ""Distance"": 640.0,
    ""PricePerLiter"": 56.50
  },
  {
    ""Name"": ""Volkswagen Golf VII"",
    ""Fuel"": 28.2,
    ""Distance"": 480.0,
    ""PricePerLiter"": 54.00
  },
  {
    ""Name"": ""BMW 530d xDrive"",
    ""Fuel"": 55.0,
    ""Distance"": 850.0,
    ""PricePerLiter"": 57.20
  },
  {
    ""Name"": ""Renault Megane 1.5 dCi"",
    ""Fuel"": 22.5,
    ""Distance"": 450.0,
    ""PricePerLiter"": 52.90
  }
]";
                    File.WriteAllText(jsonSamplePath, jsonContent, Encoding.UTF8);
                }

                // 3. CSV Sample
                string csvSamplePath = "import_sample.csv";
                if (!File.Exists(csvSamplePath))
                {
                    string csvContent = "Назва авто;Витрата (л);Відстань (км);Ціна (грн/л)\r\n" +
                                        "Skoda Octavia 1.6 TDI;32,5;500;53,80\r\n" +
                                        "Toyota RAV4 Hybrid;48;640;56,50\r\n" +
                                        "Volkswagen Golf VII;28,2;480;54\r\n" +
                                        "BMW 530d xDrive;55;850;57,20\r\n" +
                                        "Renault Megane 1.5 dCi;22,5;450;52,90\r\n";
                    File.WriteAllText(csvSamplePath, csvContent, Encoding.UTF8);
                }
            }
            catch { }
        }

        #endregion
    }

    #region Custom WinForms Subcomponents

    public class RoundedPanel : Panel
    {
        public int CornerRadius { get; set; } = 8;
        public Color BorderColor { get; set; } = Color.Transparent;
        public int BorderWidth { get; set; } = 0;

        public RoundedPanel()
        {
            this.DoubleBuffered = true;
            this.BackColor = Color.White;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            using (var path = GetRoundedRectPath(new RectangleF(0, 0, Width - 1, Height - 1), CornerRadius))
            {
                using (var brush = new SolidBrush(BackColor))
                {
                    g.FillPath(brush, path);
                }

                if (BorderWidth > 0 && BorderColor != Color.Transparent)
                {
                    using (var pen = new Pen(BorderColor, BorderWidth))
                    {
                        g.DrawPath(pen, path);
                    }
                }
            }
        }

        private GraphicsPath GetRoundedRectPath(RectangleF rect, float radius)
        {
            var path = new GraphicsPath();
            float diameter = radius * 2;
            path.AddArc(rect.X, rect.Y, diameter, diameter, 180, 90);
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270, 90);
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    public class OverlayForm : Form
    {
        protected override bool ShowWithoutActivation => true;

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                return cp;
            }
        }

        public OverlayForm(Form owner)
        {
            this.Owner = owner;
            this.FormBorderStyle = FormBorderStyle.None;
            this.StartPosition = FormStartPosition.Manual;
            this.BackColor = Color.Black;
            this.Opacity = 0.4;
            this.ShowInTaskbar = false;
            this.Location = owner.PointToScreen(Point.Empty);
            this.Size = owner.ClientSize;

            owner.LocationChanged += (s, e) => this.Location = owner.PointToScreen(Point.Empty);
            owner.SizeChanged += (s, e) => {
                this.Location = owner.PointToScreen(Point.Empty);
                this.Size = owner.ClientSize;
            };
        }
    }

    public class CustomDialogForm : Form
    {
        private Label lblTitle;
        private Label lblMessage;
        private Panel pnlTitleCustom;
        private Panel pnlBody;
        private FlowLayoutPanel pnlButtons;
        private int _borderRadius = 12;

        [System.Runtime.InteropServices.DllImport("Gdi32.dll", EntryPoint = "CreateRoundRectRgn")]
        private static extern IntPtr CreateRoundRectRgn(int nLeftRect, int nTopRect, int nRightRect, int nBottomRect, int nWidthEllipse, int nHeightEllipse);

        public CustomDialogForm(object title, string message, Control body, Control[] buttons)
        {
            this.FormBorderStyle = FormBorderStyle.None;
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = Color.White;
            this.ShowInTaskbar = false;

            int dialogWidth = 440;
            int contentWidth = dialogWidth - 48; // 24px margins on left and right

            lblTitle = new Label { ForeColor = Color.FromArgb(30, 41, 59), Font = new Font("Segoe UI", 12, FontStyle.Bold), Width = contentWidth, Height = 25, Location = new Point(24, 20), Visible = false };
            pnlTitleCustom = new Panel { Size = new Size(contentWidth, 36), Location = new Point(24, 15), Visible = false };
            
            if (title is string titleText)
            {
                lblTitle.Text = titleText;
                lblTitle.Visible = true;
            }
            else if (title is Control customTitle)
            {
                customTitle.Dock = DockStyle.Fill;
                pnlTitleCustom.Controls.Add(customTitle);
                pnlTitleCustom.Visible = true;
            }

            lblMessage = new Label { 
                ForeColor = Color.FromArgb(74, 85, 104), 
                Font = new Font("Segoe UI", 9, FontStyle.Regular), 
                Width = contentWidth, 
                AutoSize = false, 
                Location = new Point(24, 55),
                Visible = false
            };
            
            int currentY = 55;
            if (!string.IsNullOrEmpty(message))
            {
                lblMessage.Text = message;
                lblMessage.Visible = true;
                
                // Measure the exact height needed for the text at contentWidth
                Size measuredSize = TextRenderer.MeasureText(message, lblMessage.Font, new Size(contentWidth, 0), TextFormatFlags.WordBreak);
                lblMessage.Height = measuredSize.Height;
                currentY += lblMessage.Height + 15;
            }

            pnlBody = new Panel { Size = new Size(contentWidth, body != null ? body.Height : 0) };
            if (body != null)
            {
                lblMessage.Visible = false;
                body.Dock = DockStyle.Fill;
                pnlBody.Controls.Add(body);
                pnlBody.Location = new Point(24, 55);
                currentY = 55 + body.Height + 15;
            }
            else
            {
                pnlBody.Location = new Point(24, currentY);
            }

            this.Height = currentY + 60; // Content height + 60px padding/buttons
            this.Width = dialogWidth;

            pnlButtons = new FlowLayoutPanel { 
                FlowDirection = FlowDirection.RightToLeft, 
                WrapContents = false, 
                Width = contentWidth, 
                Height = 35, 
                Location = new Point(24, this.Height - 45) 
            };
            
            if (buttons != null)
            {
                foreach (var btn in buttons)
                {
                    btn.Margin = new Padding(6, 2, 6, 0); // Symmetric 6px left/right margins to guarantee a 12px gap
                    btn.Height = 30; // Make standard height for dialog buttons
                    pnlButtons.Controls.Add(btn);
                }
            }

            this.Controls.Add(lblTitle);
            this.Controls.Add(pnlTitleCustom);
            this.Controls.Add(lblMessage);
            this.Controls.Add(pnlBody);
            this.Controls.Add(pnlButtons);

            this.Load += (s, e) => UpdateRegion();
            this.Paint += CustomDialogForm_Paint;
        }

        private void UpdateRegion()
        {
            IntPtr ptr = CreateRoundRectRgn(0, 0, this.Width, this.Height, _borderRadius, _borderRadius);
            this.Region = System.Drawing.Region.FromHrgn(ptr);
        }

        private void CustomDialogForm_Paint(object sender, PaintEventArgs e)
        {
            using (var pen = new Pen(Color.FromArgb(226, 232, 240), 1))
            {
                using (var path = GetRoundedRectPath(new RectangleF(0, 0, this.Width - 1, this.Height - 1), _borderRadius))
                {
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    e.Graphics.DrawPath(pen, path);
                }
            }
        }

        private System.Drawing.Drawing2D.GraphicsPath GetRoundedRectPath(RectangleF rect, float radius)
        {
            var path = new System.Drawing.Drawing2D.GraphicsPath();
            float diameter = radius * 2;
            path.AddArc(rect.X, rect.Y, diameter, diameter, 180, 90);
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270, 90);
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    public class LanguageToggle : Control
    {
        private bool _isChecked = false;
        private float _thumbX = 3f;
        private Timer _timer;

        public event EventHandler CheckedChanged;

        public bool IsChecked
        {
            get => _isChecked;
            set
            {
                if (_isChecked != value)
                {
                    _isChecked = value;
                    StartAnimation();
                    CheckedChanged?.Invoke(this, EventArgs.Empty);
                }
            }
        }

        public LanguageToggle()
        {
            this.Size = new Size(80, 32);
            this.DoubleBuffered = true;
            this.Cursor = Cursors.Hand;
            
            _timer = new Timer { Interval = 15 };
            _timer.Tick += Timer_Tick;
        }

        private void StartAnimation()
        {
            _timer.Stop();
            _timer.Start();
        }

        private void Timer_Tick(object sender, EventArgs e)
        {
            float target = _isChecked ? 39f : 3f;
            float speed = 6f;
            if (Math.Abs(_thumbX - target) <= speed)
            {
                _thumbX = target;
                _timer.Stop();
            }
            else
            {
                _thumbX += _isChecked ? speed : -speed;
            }
            this.Invalidate();
        }

        protected override void OnClick(EventArgs e)
        {
            base.OnClick(e);
            IsChecked = !IsChecked;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color trackBg = _isChecked ? Color.FromArgb(235, 248, 255) : Color.FromArgb(237, 242, 247);
            Color trackBorder = _isChecked ? Color.FromArgb(190, 227, 248) : Color.FromArgb(226, 232, 240);
            
            using (var brush = new SolidBrush(trackBg))
            using (var pen = new Pen(trackBorder, 1))
            {
                var trackPath = GetRoundedRectPath(new Rectangle(0, 0, Width - 1, Height - 1), 15);
                g.FillPath(brush, trackPath);
                g.DrawPath(pen, trackPath);
            }

            using (var font = new Font("Segoe UI", 8, FontStyle.Bold))
            using (var brush = new SolidBrush(Color.FromArgb(113, 128, 150)))
            {
                g.DrawString("UA", font, brush, new PointF(10, 8));
                g.DrawString("EN", font, brush, new PointF(Width - 30, 8));
            }

            RectangleF thumbRect = new RectangleF(_thumbX, 3, 38, 26);
            using (var thumbBrush = new SolidBrush(Color.White))
            {
                using (var shadowBrush = new SolidBrush(Color.FromArgb(20, 0, 0, 0)))
                {
                    g.FillPath(shadowBrush, GetRoundedRectPath(new RectangleF(_thumbX, 4, 38, 26), 13));
                }
                var thumbPath = GetRoundedRectPath(thumbRect, 13);
                g.FillPath(thumbBrush, thumbPath);

                string thumbText = _isChecked ? "EN" : "UA";
                using (var textBrush = new SolidBrush(Color.FromArgb(0, 120, 212)))
                using (var font = new Font("Segoe UI", 8, FontStyle.Bold))
                {
                    var size = g.MeasureString(thumbText, font);
                    g.DrawString(thumbText, font, textBrush, _thumbX + (38 - size.Width) / 2f, 3 + (26 - size.Height) / 2f);
                }
            }
        }

        private GraphicsPath GetRoundedRectPath(RectangleF rect, float radius)
        {
            var path = new GraphicsPath();
            float diameter = radius * 2;
            path.AddArc(rect.X, rect.Y, diameter, diameter, 180, 90);
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270, 90);
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    #endregion
}
