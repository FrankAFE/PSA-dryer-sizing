namespace DryerSizingApp;

partial class MainForm
{
    private System.ComponentModel.IContainer components = null;
    private Label lblTitle;
    private Label lblLanguage;
    private ComboBox cboLanguage;
    private Label lblFlow;
    private TextBox txtFlow;
    private Label lblPressure;
    private TextBox txtPressure;
    private Label lblInletTemp;
    private TextBox txtInletTemp;
    private Label lblDewpoint;
    private TextBox txtDewpoint;
    private Label lblDryerType;
    private ComboBox cboDryerType;
    private CheckBox chkFridgeUpstream;
    private Label lblFridgeDewpoint;
    private TextBox txtFridgeDewpoint;
    private Label lblElectricityCost;
    private TextBox txtElectricityCost;
    private Label lblOperatingHours;
    private TextBox txtOperatingHours;
    private Label lblCurrency;
    private ComboBox cboCurrency;
    private Button btnCalculate;
    private Button btnCompare;
    private Button btnSavePdf;
    private Button btnPrint;
    private GroupBox grpResult;
    private TextBox txtResult;

    protected override void Dispose(bool disposing)
    {
        if (disposing && (components != null))
            components.Dispose();
        base.Dispose(disposing);
    }

    private void InitializeComponent()
    {
        BackColor = Color.FromArgb(240, 240, 240);
        int labelX = 24;
        int boxX = 260;
        int boxW = 140;
        int rowH = 28;
        int y = 48;

        lblTitle = new Label
        {
            Text = "Adsorption Dryer Sizing Tool v1.0.0",
            Font = new Font("Segoe UI", 14F, FontStyle.Bold),
            ForeColor = Color.FromArgb(0, 102, 204),
            AutoSize = true,
            Location = new Point(24, 16)
        };

        lblLanguage = new Label { Text = "Language:", Location = new Point(labelX, y), AutoSize = true };
        cboLanguage = new ComboBox
        {
            Location = new Point(boxX, y - 2),
            Width = boxW,
            DropDownStyle = ComboBoxStyle.DropDownList
        };
        cboLanguage.Items.AddRange(new object[] { "English" });
        cboLanguage.SelectedIndex = 0;
        y += rowH;

        lblFlow = new Label { Text = "Volume flow rate (m³/h):", Location = new Point(labelX, y), AutoSize = true };
        txtFlow = new TextBox { Location = new Point(boxX, y - 2), Width = boxW, Text = "1200" };
        y += rowH;

        lblPressure = new Label { Text = "Operating pressure (bar a):", Location = new Point(labelX, y), AutoSize = true };
        txtPressure = new TextBox { Location = new Point(boxX, y - 2), Width = boxW, Text = "8.0" };
        y += rowH;

        lblInletTemp = new Label { Text = "Inlet temperature (°C):", Location = new Point(labelX, y), AutoSize = true };
        txtInletTemp = new TextBox { Location = new Point(boxX, y - 2), Width = boxW, Text = "35" };
        y += rowH;

        lblDewpoint = new Label { Text = "Pressure dew point (°C):", Location = new Point(labelX, y), AutoSize = true };
        txtDewpoint = new TextBox { Location = new Point(boxX, y - 2), Width = boxW, Text = "-40" };
        y += rowH;

        lblDryerType = new Label { Text = "Dryer type:", Location = new Point(labelX, y), AutoSize = true };
        cboDryerType = new ComboBox
        {
            Location = new Point(boxX, y - 2),
            Width = boxW,
            DropDownStyle = ComboBoxStyle.DropDownList
        };
        cboDryerType.Items.AddRange(new object[] { "VEHDD", "HDD", "C-HDD-N" });
        cboDryerType.SelectedIndex = 0;
        y += rowH;

        chkFridgeUpstream = new CheckBox
        {
            Text = "Refrigeration dryer installed upstream",
            Location = new Point(labelX, y),
            AutoSize = true,
            Checked = false
        };
        chkFridgeUpstream.CheckedChanged += (s, e) =>
        {
            bool enabled = chkFridgeUpstream.Checked;
            txtFridgeDewpoint.Enabled = enabled;
            txtFridgeDewpoint.BackColor = enabled ? SystemColors.Window : SystemColors.Control;
            lblFridgeDewpoint.ForeColor = enabled ? SystemColors.ControlText : Color.Gray;
        };
        y += rowH;

        lblFridgeDewpoint = new Label
        {
            Text = "Fridge outlet dew point (°C):",
            Location = new Point(labelX, y),
            AutoSize = true,
            ForeColor = Color.Gray
        };
        txtFridgeDewpoint = new TextBox
        {
            Location = new Point(boxX, y - 2),
            Width = boxW,
            Text = "3",
            Enabled = false,
            BackColor = SystemColors.Control
        };
        y += rowH + 8;

        lblElectricityCost = new Label { Text = "Electricity cost ($/kWh):", Location = new Point(labelX, y), AutoSize = true };
        txtElectricityCost = new TextBox { Location = new Point(boxX, y - 2), Width = boxW, Text = "0.12" };
        y += rowH;

        lblOperatingHours = new Label { Text = "Operating hours/year:", Location = new Point(labelX, y), AutoSize = true };
        txtOperatingHours = new TextBox { Location = new Point(boxX, y - 2), Width = boxW, Text = "8000" };
        y += rowH;

        lblCurrency = new Label { Text = "Display currency:", Location = new Point(labelX, y), AutoSize = true };
        cboCurrency = new ComboBox
        {
            Location = new Point(boxX, y - 2),
            Width = boxW,
            DropDownStyle = ComboBoxStyle.DropDownList
        };
        cboCurrency.Items.AddRange(new object[] { "USD - US Dollar" });
        cboCurrency.SelectedIndex = 0;
        y += rowH + 16;

        int btnY = y;
        int btnW = 90;
        int btnH = 32;
        int btnGap = 8;

        btnCalculate = new Button
        {
            Text = "Calculate",
            Location = new Point(labelX, btnY),
            Size = new Size(btnW, btnH),
            BackColor = Color.FromArgb(0, 122, 204),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        btnCalculate.FlatAppearance.BorderSize = 0;
        btnCalculate.Click += OnCalculate;

        btnCompare = new Button
        {
            Text = "Compare",
            Location = new Point(labelX + btnW + btnGap, btnY),
            Size = new Size(btnW, btnH),
            BackColor = Color.FromArgb(76, 175, 80),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        btnCompare.FlatAppearance.BorderSize = 0;
        btnCompare.Click += OnCompare;

        btnSavePdf = new Button
        {
            Text = "Save PDF",
            Location = new Point(labelX + (btnW + btnGap) * 2, btnY),
            Size = new Size(btnW, btnH),
            BackColor = Color.FromArgb(255, 152, 0),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        btnSavePdf.FlatAppearance.BorderSize = 0;
        btnSavePdf.Click += OnSavePdf;

        btnPrint = new Button
        {
            Text = "Print",
            Location = new Point(labelX + (btnW + btnGap) * 3, btnY),
            Size = new Size(btnW, btnH),
            BackColor = Color.FromArgb(183, 28, 28),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        btnPrint.FlatAppearance.BorderSize = 0;
        btnPrint.Click += OnPrint;

        y += btnH + 16;

        grpResult = new GroupBox
        {
            Text = "Results",
            Location = new Point(24, y),
            Size = new Size(520, 280),
            TabIndex = 0,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom
        };
        txtResult = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            Font = new Font("Consolas", 9F),
            BackColor = Color.White
        };
        grpResult.Controls.Add(txtResult);

        SuspendLayout();
        ClientSize = new Size(580, 620);
        MinimumSize = new Size(560, 580);
        StartPosition = FormStartPosition.CenterScreen;
        Text = "Adsorption Dryer Sizing Tool v1.0.0";

        Controls.Add(lblTitle);
        Controls.Add(lblLanguage);
        Controls.Add(cboLanguage);
        Controls.Add(lblFlow);
        Controls.Add(txtFlow);
        Controls.Add(lblPressure);
        Controls.Add(txtPressure);
        Controls.Add(lblInletTemp);
        Controls.Add(txtInletTemp);
        Controls.Add(lblDewpoint);
        Controls.Add(txtDewpoint);
        Controls.Add(lblDryerType);
        Controls.Add(cboDryerType);
        Controls.Add(chkFridgeUpstream);
        Controls.Add(lblFridgeDewpoint);
        Controls.Add(txtFridgeDewpoint);
        Controls.Add(lblElectricityCost);
        Controls.Add(txtElectricityCost);
        Controls.Add(lblOperatingHours);
        Controls.Add(txtOperatingHours);
        Controls.Add(lblCurrency);
        Controls.Add(cboCurrency);
        Controls.Add(btnCalculate);
        Controls.Add(btnCompare);
        Controls.Add(btnSavePdf);
        Controls.Add(btnPrint);
        Controls.Add(grpResult);
        ResumeLayout(false);
        PerformLayout();
    }
}
