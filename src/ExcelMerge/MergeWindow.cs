namespace ExcelMerge;

internal sealed class MergeWindow : Form
{
    private static readonly Color Canvas = Color.FromArgb(250, 251, 250);
    private static readonly Color Ink = Color.FromArgb(28, 45, 39);
    private static readonly Color Muted = Color.FromArgb(81, 101, 94);
    private static readonly Color Green = Color.FromArgb(27, 97, 73);
    private static readonly Color[] FileColors =
    {
        Green, Color.FromArgb(57, 89, 157), Color.FromArgb(137, 77, 38), Color.FromArgb(121, 76, 153),
        Color.FromArgb(146, 59, 83), Color.FromArgb(25, 102, 127), Color.FromArgb(91, 103, 36), Color.FromArgb(152, 79, 13),
    };

    private readonly string[] files;
    private readonly MergeMode mode;
    private readonly FlowLayoutPanel sheetList;
    private readonly Label status;
    private readonly Button saveButton;
    private readonly Button cancelButton;
    private readonly ProgressBar progress;
    private readonly ToolTip toolTip = new();
    private readonly System.Windows.Forms.Timer dragScroll = new() { Interval = 75 };
    private Control? dragHandle;
    private Point dragOrigin;
    private bool dragging;
    private int dropIndex = -1;
    private bool merging;

    public MergeWindow(string[] files, MergeMode mode)
    {
        this.files = files;
        this.mode = mode;
        Text = mode == MergeMode.InstallationDrawing ? Program.InstallationAppName : Program.AppName;
        Font = SystemFonts.MessageBoxFont;
        AutoScaleMode = AutoScaleMode.Font;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(548, 508);
        MinimumSize = new Size(395, 320);
        MaximizeBox = false;
        BackColor = Canvas;
        ForeColor = Ink;

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(20, 16, 20, 12) };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var headingText = mode == MergeMode.InstallationDrawing ? "选择安装图工作表" : "选择工作表";
        var heading = new Label { Text = headingText, Font = new Font(Font.FontFamily, 14, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 4) };
        var instructions = new Label { Text = "拖动卡片调整顺序，取消勾选可跳过该工作表。", ForeColor = Muted, AutoSize = true, Margin = new Padding(0, 0, 0, 12) };
        var header = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Margin = Padding.Empty };
        header.Controls.AddRange(new Control[] { heading, instructions });
        layout.Controls.Add(header, 0, 0);

        sheetList = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true,
            Padding = new Padding(8, 8, 8, 0), Margin = Padding.Empty, BackColor = Color.FromArgb(235, 240, 237),
            AccessibleName = "工作表顺序",
        };
        sheetList.ClientSizeChanged += (_, _) => SizeCards();
        sheetList.Paint += PaintDropLine;
        dragScroll.Tick += (_, _) => ScrollWhileDragging();
        layout.Controls.Add(sheetList, 0, 1);

        status = new Label { Text = "正在读取工作表…", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Muted, AutoEllipsis = true, Margin = Padding.Empty };
        progress = new ProgressBar { Style = ProgressBarStyle.Marquee, Width = 36, Height = 8, Visible = false, Margin = new Padding(0, 15, 8, 0) };
        cancelButton = new Button { Text = "取消", Width = 65, Height = 34, Margin = new Padding(0, 0, 7, 0), FlatStyle = FlatStyle.Flat, BackColor = Color.White };
        cancelButton.FlatAppearance.BorderColor = Color.FromArgb(199, 211, 205);
        cancelButton.Click += (_, _) => Close();
        CancelButton = cancelButton;
        saveButton = new Button { Text = "融合并保存…", Width = 108, Height = 34, Margin = Padding.Empty, FlatStyle = FlatStyle.Flat, Enabled = false };
        saveButton.FlatAppearance.BorderSize = 0;
        saveButton.Click += async (_, _) => await SaveAsync();
        SetSaveEnabled(false);
        var actions = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, WrapContents = false, Margin = Padding.Empty, Dock = DockStyle.Fill };
        actions.Controls.AddRange(new Control[] { saveButton, cancelButton, progress });
        var footer = new TableLayoutPanel { ColumnCount = 2, Dock = DockStyle.Fill, AutoSize = true, Margin = new Padding(0, 12, 0, 0) };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.Controls.Add(status, 0, 0);
        footer.Controls.Add(actions, 1, 0);
        layout.Controls.Add(footer, 0, 2);
        Controls.Add(layout);
    }

    protected override async void OnShown(EventArgs e)
    {
        base.OnShown(e);
        SourceWorksheet[] worksheets;
        try { worksheets = await Task.Run(() => WorkbookMerger.InspectSources(WorkbookMerger.GetSources(files), mode)); }
        catch (Exception error)
        {
            if (!IsDisposed && !Disposing)
            {
                status.Text = "读取工作表失败";
                Program.ShowError(error.Message, this);
            }
            return;
        }

        if (IsDisposed || Disposing)
            return;

        var colors = new Dictionary<string, Color>(StringComparer.OrdinalIgnoreCase);
        sheetList.SuspendLayout();
        foreach (var worksheet in worksheets)
        {
            if (!colors.TryGetValue(worksheet.Path, out var color))
            {
                color = GetFileColor(colors.Count);
                colors.Add(worksheet.Path, color);
            }
            var card = new SheetCard(worksheet, color, this);
            card.TabIndex = sheetList.Controls.Count;
            sheetList.Controls.Add(card);
        }
        sheetList.ResumeLayout();
        SizeCards();
        UpdateSelectionCount();
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (merging && e.CloseReason == CloseReason.UserClosing)
            e.Cancel = true;
        base.OnFormClosing(e);
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData == Keys.Escape && dragHandle is not null)
        {
            EndDrag();
            return true;
        }
        if (!merging && keyData is (Keys.Alt | Keys.Up) or (Keys.Alt | Keys.Down))
        {
            var card = sheetList.Controls.OfType<SheetCard>().FirstOrDefault(candidate => candidate.ContainsFocus);
            if (card is not null)
            {
                var index = sheetList.Controls.GetChildIndex(card);
                var offset = keyData == (Keys.Alt | Keys.Up) ? -1 : 1;
                MoveCard(card, index + offset);
                return true;
            }
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            dragScroll.Dispose();
            toolTip.Dispose();
        }
        base.Dispose(disposing);
    }

    private void SizeCards()
    {
        var width = Math.Max(1, sheetList.ClientSize.Width - sheetList.Padding.Horizontal - 1);
        foreach (SheetCard card in sheetList.Controls)
            card.Width = width;
    }

    private void UpdateSelectionCount()
    {
        var cards = sheetList.Controls.Cast<SheetCard>();
        var eligible = cards.Count(card => card.Worksheet.CanSelect);
        var selected = cards.Count(card => card.Included);
        status.Text = eligible == 0 ? "没有可融合的工作表" : $"已选 {selected} / {eligible} 张工作表";
        SetSaveEnabled(selected > 0);
    }

    private void SetSaveEnabled(bool enabled)
    {
        saveButton.Enabled = enabled;
        saveButton.BackColor = enabled ? Green : Color.FromArgb(222, 231, 226);
        saveButton.ForeColor = enabled ? Color.White : Muted;
    }

    private async Task SaveAsync()
    {
        var selection = sheetList.Controls.Cast<SheetCard>().Where(card => card.Included).Select(card => card.Worksheet).ToArray();
        if (merging || selection.Length == 0)
            return;

        try
        {
            var destination = Program.ChooseDestination(this, Path.GetDirectoryName(selection[0].Path), mode);
            if (destination is null)
                return;

            merging = true;
            sheetList.Enabled = false;
            cancelButton.Enabled = false;
            SetSaveEnabled(false);
            progress.Visible = true;
            status.Text = "正在融合工作表…";
            var result = await Task.Run(() => WorkbookMerger.Merge(selection, destination, mode));
            progress.Visible = false;
            status.Text = "融合完成";
            var details = $"已将 {result.SourceSheets} 张工作表整理为 {result.OutputSheets} 张工作表，共 {result.Rows:N0} 行数据。";
            MessageBox.Show(this, $"{details}\n\n已保存到\n{destination}", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            merging = false;
            Close();
        }
        catch (Exception error)
        {
            Program.ShowError(error.Message, this);
            merging = false;
            sheetList.Enabled = true;
            cancelButton.Enabled = true;
            progress.Visible = false;
            UpdateSelectionCount();
        }
    }

    private void AttachDragHandle(SheetCard card, Control handle)
    {
        handle.MouseDown += (_, e) =>
        {
            if (e.Button != MouseButtons.Left)
                return;
            dragOrigin = handle.PointToScreen(e.Location);
            dragHandle = handle;
            handle.Capture = true;
        };
        handle.MouseMove += (_, e) =>
        {
            if (dragHandle == handle && e.Button == MouseButtons.Left)
                TrackDrag(handle.PointToScreen(e.Location));
        };
        handle.MouseUp += (_, e) =>
        {
            if (dragHandle != handle || e.Button != MouseButtons.Left)
                return;
            TrackDrag(handle.PointToScreen(e.Location));
            var index = dropIndex;
            EndDrag();
            if (index >= 0)
            {
                var current = sheetList.Controls.GetChildIndex(card);
                MoveCard(card, index > current ? index - 1 : index);
            }
        };
        handle.MouseCaptureChanged += (_, _) =>
        {
            if (dragHandle == handle && !handle.Capture)
                EndDrag();
        };
    }

    private void TrackDrag(Point screenPoint)
    {
        if (!dragging)
        {
            var threshold = SystemInformation.DragSize;
            var deadZone = new Rectangle(dragOrigin.X - threshold.Width / 2, dragOrigin.Y - threshold.Height / 2, threshold.Width, threshold.Height);
            if (deadZone.Contains(screenPoint))
                return;
            dragging = true;
            dragScroll.Start();
        }

        var point = sheetList.PointToClient(screenPoint);
        if (sheetList.ClientRectangle.Contains(point))
            UpdateDropIndex(point.Y);
        else if (dropIndex >= 0)
        {
            dropIndex = -1;
            sheetList.Invalidate();
        }
    }

    private void ScrollWhileDragging()
    {
        var point = sheetList.PointToClient(Cursor.Position);
        if (!sheetList.ClientRectangle.Contains(point))
            return;
        var edge = 28;
        var delta = point.Y < edge ? -18 : point.Y > sheetList.ClientSize.Height - edge ? 18 : 0;
        if (delta == 0)
            return;
        var offset = -sheetList.AutoScrollPosition.Y;
        sheetList.AutoScrollPosition = new Point(0, Math.Max(0, offset + delta));
        UpdateDropIndex(point.Y);
        sheetList.Invalidate();
    }

    private void UpdateDropIndex(int y)
    {
        var index = 0;
        foreach (SheetCard card in sheetList.Controls)
        {
            if (y < card.Top + card.Height / 2)
                break;
            index++;
        }
        if (dropIndex == index)
            return;
        dropIndex = index;
        sheetList.Invalidate();
    }

    private void PaintDropLine(object sender, PaintEventArgs e)
    {
        if (dropIndex < 0 || sheetList.Controls.Count == 0)
            return;
        var y = dropIndex < sheetList.Controls.Count ? sheetList.Controls[dropIndex].Top - 4 : sheetList.Controls[sheetList.Controls.Count - 1].Bottom + 4;
        using var pen = new Pen(Green, 2);
        e.Graphics.DrawLine(pen, 8, y, sheetList.ClientSize.Width - 9, y);
    }

    private void MoveCard(SheetCard card, int index)
    {
        if (index < 0 || index >= sheetList.Controls.Count || index == sheetList.Controls.GetChildIndex(card))
            return;
        sheetList.Controls.SetChildIndex(card, index);
        for (var order = 0; order < sheetList.Controls.Count; order++)
            sheetList.Controls[order].TabIndex = order;
        sheetList.ScrollControlIntoView(card);
        card.FocusCheckbox();
    }

    private void EndDrag()
    {
        dragScroll.Stop();
        dropIndex = -1;
        dragging = false;
        var previousHandle = dragHandle;
        dragHandle = null;
        if (previousHandle is not null)
            previousHandle.Capture = false;
        sheetList.Invalidate();
    }

    private static Color GetFileColor(int index)
    {
        if (index < FileColors.Length)
            return FileColors[index];
        var hue = ((index - FileColors.Length) * 137.508 + 38) % 360 / 60;
        const double chroma = 0.42;
        var intermediate = chroma * (1 - Math.Abs(hue % 2 - 1));
        var (red, green, blue) = (int)hue switch
        {
            0 => (chroma, intermediate, 0.0),
            1 => (intermediate, chroma, 0.0),
            2 => (0.0, chroma, intermediate),
            3 => (0.0, intermediate, chroma),
            4 => (intermediate, 0.0, chroma),
            _ => (chroma, 0.0, intermediate),
        };
        return Color.FromArgb((int)((red + 0.17) * 255), (int)((green + 0.17) * 255), (int)((blue + 0.17) * 255));
    }

    private static Color Tint(Color color, int strength) => Color.FromArgb(
        255 - (255 - color.R) * strength / 100,
        255 - (255 - color.G) * strength / 100,
        255 - (255 - color.B) * strength / 100);

    private sealed class SheetCard : Panel
    {
        private readonly CheckBox participate;
        private readonly Label name;
        private readonly Color accent;

        public SourceWorksheet Worksheet { get; }
        public bool Included => participate.Checked;

        public SheetCard(SourceWorksheet worksheet, Color accent, MergeWindow window)
        {
            Worksheet = worksheet;
            this.accent = accent;
            var title = $"{Path.GetFileName(worksheet.Path)} - {worksheet.Name}";
            AccessibleName = title;
            Margin = new Padding(0, 0, 0, 8);
            Size = new Size(475, 45);
            DoubleBuffered = true;

            var grip = new Panel { Location = new Point(12, 10), Size = new Size(23, 24), BackColor = Tint(accent, 17), Cursor = Cursors.SizeNS, TabStop = false };
            grip.Paint += (_, e) =>
            {
                using var brush = new SolidBrush(accent);
                for (var row = 0; row < 3; row++)
                    for (var column = 0; column < 2; column++)
                        e.Graphics.FillEllipse(brush, 7 + column * 6, 6 + row * 5, 3, 3);
            };
            name = new Label
            {
                Text = title, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false,
                Location = new Point(44, 3), Size = new Size(worksheet.CanSelect ? 391 : 350, 39),
                Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top, Cursor = Cursors.SizeNS,
            };
            participate = new CheckBox
            {
                AccessibleName = $"参与融合：{title}", Checked = worksheet.CanSelect, Visible = worksheet.CanSelect,
                Enabled = worksheet.CanSelect, Size = new Size(20, 26), Location = new Point(444, 9),
                Anchor = AnchorStyles.Top | AnchorStyles.Right, TabStop = worksheet.CanSelect,
            };
            participate.CheckedChanged += (_, _) =>
            {
                RefreshColors();
                window.UpdateSelectionCount();
            };
            if (!worksheet.CanSelect)
            {
                var unavailable = new Label
                {
                    Text = worksheet.HasHeader ? "列名不符" : "空工作表", ForeColor = Muted,
                    TextAlign = ContentAlignment.MiddleRight, Size = new Size(65, 39),
                    Location = new Point(395, 3), Anchor = AnchorStyles.Top | AnchorStyles.Right,
                };
                Controls.Add(unavailable);
                window.AttachDragHandle(this, unavailable);
                window.toolTip.SetToolTip(unavailable, worksheet.SelectionIssue ?? "该工作表没有标题行。");
            }
            Controls.AddRange(new Control[] { grip, name, participate });
            window.toolTip.SetToolTip(name, $"{title}\n{worksheet.Path}");
            window.toolTip.SetToolTip(grip, "拖动卡片排序（也可聚焦勾选框后按 Alt + ↑ / ↓）");
            window.toolTip.SetToolTip(participate, "参与融合");
            window.AttachDragHandle(this, this);
            window.AttachDragHandle(this, grip);
            window.AttachDragHandle(this, name);
            RefreshColors();
        }

        public void FocusCheckbox()
        {
            if (participate.Visible)
                participate.Focus();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using var border = new Pen(Tint(accent, 22));
            using var stripe = new SolidBrush(accent);
            e.Graphics.DrawRectangle(border, 0, 0, Width - 1, Height - 1);
            e.Graphics.FillRectangle(stripe, 0, 0, 3, Height);
        }

        private void RefreshColors()
        {
            BackColor = Tint(accent, Included ? 6 : 2);
            name.ForeColor = Included ? Ink : Muted;
        }
    }
}
