namespace DryerSizingApp;

public partial class MainForm : Form
{
    public MainForm()
    {
        InitializeComponent();
    }

    private void OnCalculate(object? sender, EventArgs e)
    {
        if (!double.TryParse(txtFlow.Text, out double flow) ||
            !double.TryParse(txtPressure.Text, out double pressure) ||
            !double.TryParse(txtInletTemp.Text, out double inletTemp) ||
            !double.TryParse(txtDewpoint.Text, out double dewpoint))
        {
            txtResult.Text = "Please enter valid numbers in all four fields.";
            return;
        }

        int dryerType = cboDryerType.SelectedIndex; // 0=VEHDD, 1=HDD, 2=C-HDD-N
        bool isHeatless = dryerType == 1 || dryerType == 2;
        if (isHeatless)
        {
            bool fridgeUpstream = chkFridgeUpstream.Checked;
            if (dryerType == 2)
            {
                // C-HDD-N (heatless) — implementation mirrors the dedicated workbook
                var cResult = CHddnEngine.Calculate(flow, pressure, inletTemp, dewpoint);
                txtResult.Text = cResult.Report;
                return;
            }
            if (fridgeUpstream)
            {
                double? fridgeDew = null;
                if (double.TryParse(txtFridgeDewpoint.Text, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double fd))
                    fridgeDew = fd;
                var hResult = HeatlessEngineFridgeUpfront.Calculate(flow, pressure, inletTemp, dewpoint, fridgeOutletDewpointC: fridgeDew);
                txtResult.Text = hResult.Report;
            }
            else
            {
                var hResult = HeatlessEngine.Calculate(flow, pressure, inletTemp, dewpoint);
                txtResult.Text = hResult.Report;
            }
            return;
        }

        // Standard range limits: do not calculate if out of range (heated only)
        if (inletTemp - dewpoint >= 105 || pressure > 11 || inletTemp > 49)
        {
            txtResult.Text = "Input parameters out of standard range.";
            return;
        }

        var result = SizingEngine.Calculate(flow, pressure, inletTemp, dewpoint);
        if (!result.Success || !string.IsNullOrEmpty(result.ErrorMessage))
            txtResult.Text = result.ErrorMessage ?? "Sizing failed.";
        else if (!result.ValidationOk)
            txtResult.Text = "Input out of range.\r\n\r\n" + DryerSpecOutput.Build(result);
        else
            txtResult.Text = DryerSpecOutput.Build(result);
    }

    private void OnCompare(object? sender, EventArgs e)
    {
        MessageBox.Show("Compare feature – to be implemented.", "Compare", MessageBoxButtons.OK);
    }

    private void OnSavePdf(object? sender, EventArgs e)
    {
        MessageBox.Show("Save PDF feature – to be implemented.", "Save PDF", MessageBoxButtons.OK);
    }

    private void OnPrint(object? sender, EventArgs e)
    {
        MessageBox.Show("Print feature – to be implemented.", "Print", MessageBoxButtons.OK);
    }
}
