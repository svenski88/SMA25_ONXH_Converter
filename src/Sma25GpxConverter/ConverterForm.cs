namespace Sma25GpxConverter;

internal sealed class ConverterForm : Form
{
    private readonly TextBox inputBox = new() { Dock = DockStyle.Fill, ReadOnly = true, AccessibleName = "Input XLS report" };
    private readonly TextBox outputBox = new() { Dock = DockStyle.Fill, ReadOnly = true, AccessibleName = "Output GPX file" };
    private readonly Button inputButton = new() { Text = "Choose XLS…", AutoSize = true, Anchor = AnchorStyles.Right };
    private readonly Button outputButton = new() { Text = "Save GPX As…", AutoSize = true, Anchor = AnchorStyles.Right, Enabled = false };
    private readonly ComboBox modeBox = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 240, AccessibleName = "GPX contents" };
    private readonly Label statusLabel = new() { Dock = DockStyle.Fill, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };
    private readonly Button convertButton = new() { Text = "Convert", AutoSize = true, Anchor = AnchorStyles.Right, Enabled = false };

    public ConverterForm()
    {
        Text = "SMA25 GPX Converter";
        Font = new Font("Segoe UI", 10F);
        AutoScaleMode = AutoScaleMode.Font;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(620, 275);
        MinimumSize = new Size(510, 300);
        MaximizeBox = false;
        AcceptButton = convertButton;

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(20), ColumnCount = 2, RowCount = 7 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        for (int row = 0; row < 6; row++)
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        Controls.Add(layout);

        AddLabel(layout, "Input XLS report", 0);
        layout.Controls.Add(inputBox, 0, 1);
        layout.Controls.Add(inputButton, 1, 1);
        AddLabel(layout, "Output GPX file", 2);
        layout.Controls.Add(outputBox, 0, 3);
        layout.Controls.Add(outputButton, 1, 3);
        AddLabel(layout, "Include in GPX", 4);
        modeBox.Items.AddRange(["Waypoints and track", "Waypoints only", "Track only"]);
        modeBox.SelectedIndex = 0;
        layout.Controls.Add(modeBox, 0, 5);
        layout.Controls.Add(statusLabel, 0, 6);
        layout.Controls.Add(convertButton, 1, 6);

        inputButton.Click += (_, _) => ChooseInput();
        outputButton.Click += (_, _) => ChooseOutput();
        convertButton.Click += async (_, _) => await ConvertReport();
    }

    private static void AddLabel(TableLayoutPanel layout, string text, int row)
    {
        var label = new Label { Text = text, AutoSize = true, Margin = new Padding(3, row == 0 ? 0 : 10, 3, 3) };
        layout.Controls.Add(label, 0, row);
        layout.SetColumnSpan(label, 2);
    }

    private void ChooseInput()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Choose an SMA25 report",
            Filter = "Excel 97–2003 workbook (*.xls)|*.xls"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        inputBox.Text = dialog.FileName;
        outputBox.Text = Path.ChangeExtension(dialog.FileName, ".gpx");
        statusLabel.Text = "";
        outputButton.Enabled = true;
        convertButton.Enabled = true;
    }

    private void ChooseOutput()
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Save GPX As",
            Filter = "GPS Exchange Format (*.gpx)|*.gpx",
            DefaultExt = "gpx",
            AddExtension = true,
            OverwritePrompt = false,
            FileName = outputBox.Text
        };
        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            outputBox.Text = dialog.FileName;
            statusLabel.Text = "";
        }
    }

    private async Task ConvertReport()
    {
        string input = inputBox.Text;
        string output = outputBox.Text;
        var mode = (ExportMode)modeBox.SelectedIndex;
        bool overwrite = File.Exists(output);
        if (overwrite && MessageBox.Show(this, $"Replace the existing file {Path.GetFileName(output)}?",
                Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;

        SetBusy(true);
        statusLabel.Text = "Converting…";
        try
        {
            int count = await Task.Run(() => GpxConverter.Convert(input, output, mode, overwrite));
            string contents = mode switch
            {
                ExportMode.Waypoints => $"{count} waypoints",
                ExportMode.Track => $"1 track with {count} points",
                _ => $"{count} waypoints and 1 track"
            };
            statusLabel.Text = $"Saved {contents} to {Path.GetFileName(output)}.";
        }
        catch (Exception error)
        {
            statusLabel.Text = "Conversion failed.";
            MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private void SetBusy(bool busy)
    {
        UseWaitCursor = busy;
        inputButton.Enabled = !busy;
        outputButton.Enabled = !busy;
        modeBox.Enabled = !busy;
        convertButton.Enabled = !busy;
    }
}
