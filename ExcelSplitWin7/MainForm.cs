using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelSplitWin7
{
    public class MainForm : Form
    {
        private readonly TextBox _fileTextBox;
        private readonly Button _chooseButton;
        private readonly ComboBox _sheetCombo;
        private readonly ComboBox _columnCombo;
        private readonly Button _splitButton;
        private readonly Label _statusLabel;

        private string _sourceFile;
        private List<string> _sheetNames = new List<string>();
        private List<string> _headers = new List<string>();

        public MainForm()
        {
            Text = "Excel 按列拆分 (Win7)";
            Width = 760;
            Height = 360;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;

            var title = new Label
            {
                Text = "Excel 拆分工具",
                Left = 20,
                Top = 18,
                Width = 300,
                Height = 28,
                Font = new System.Drawing.Font("Microsoft YaHei", 14f, System.Drawing.FontStyle.Bold)
            };

            var fileLabel = new Label { Text = "Excel 文件:", Left = 20, Top = 66, Width = 80 };
            _fileTextBox = new TextBox { Left = 100, Top = 62, Width = 520, ReadOnly = true };
            _chooseButton = new Button { Text = "选择", Left = 630, Top = 60, Width = 90, Height = 28 };
            _chooseButton.Click += async (s, e) => await ChooseFileAsync();

            var sheetLabel = new Label { Text = "工作表:", Left = 20, Top = 110, Width = 80 };
            _sheetCombo = new ComboBox { Left = 100, Top = 106, Width = 240, DropDownStyle = ComboBoxStyle.DropDownList };
            _sheetCombo.SelectedIndexChanged += async (s, e) => await LoadHeadersAsync();

            var columnLabel = new Label { Text = "拆分列:", Left = 360, Top = 110, Width = 80 };
            _columnCombo = new ComboBox { Left = 440, Top = 106, Width = 280, DropDownStyle = ComboBoxStyle.DropDownList };

            _splitButton = new Button { Text = "开始拆分", Left = 20, Top = 156, Width = 120, Height = 34, Enabled = false };
            _splitButton.Click += async (s, e) => await SplitAsync();

            _statusLabel = new Label { Text = "请选择 Excel 文件", Left = 20, Top = 210, Width = 700, Height = 70 };

            Controls.Add(title);
            Controls.Add(fileLabel);
            Controls.Add(_fileTextBox);
            Controls.Add(_chooseButton);
            Controls.Add(sheetLabel);
            Controls.Add(_sheetCombo);
            Controls.Add(columnLabel);
            Controls.Add(_columnCombo);
            Controls.Add(_splitButton);
            Controls.Add(_statusLabel);
        }

        private async Task ChooseFileAsync()
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Filter = "Excel Files (*.xlsx)|*.xlsx";
                dialog.Multiselect = false;
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                _sourceFile = dialog.FileName;
                _fileTextBox.Text = _sourceFile;
                _statusLabel.Text = "正在读取工作表...";
                SetBusy(true);

                try
                {
                    _sheetNames = await Task.Run(() => ExcelSplitter.ListSheets(_sourceFile));
                    _sheetCombo.Items.Clear();
                    foreach (var name in _sheetNames)
                    {
                        _sheetCombo.Items.Add(name);
                    }

                    if (_sheetCombo.Items.Count > 0)
                    {
                        _sheetCombo.SelectedIndex = 0;
                    }

                    _statusLabel.Text = _sheetNames.Count == 0 ? "未找到工作表" : "已加载工作表，请选择拆分列";
                }
                catch (Exception ex)
                {
                    _statusLabel.Text = "读取失败: " + ex.Message;
                }
                finally
                {
                    SetBusy(false);
                }
            }
        }

        private async Task LoadHeadersAsync()
        {
            if (string.IsNullOrWhiteSpace(_sourceFile) || _sheetCombo.SelectedIndex < 0)
            {
                return;
            }

            var sheetName = _sheetCombo.SelectedItem.ToString();
            _statusLabel.Text = "正在读取列名...";
            SetBusy(true);

            try
            {
                var data = await Task.Run(() => ExcelSplitter.ReadSheet(_sourceFile, sheetName));
                _headers = data.Headers;
                if (_headers.Count == 0)
                {
                    var maxCols = data.Rows.Count == 0 ? 1 : data.Rows.Max(r => r.Count);
                    _headers = Enumerable.Range(1, Math.Max(1, maxCols)).Select(i => "Column" + i).ToList();
                }

                _columnCombo.Items.Clear();
                for (int i = 0; i < _headers.Count; i++)
                {
                    var header = string.IsNullOrWhiteSpace(_headers[i]) ? "Column" + (i + 1) : _headers[i];
                    _columnCombo.Items.Add((i + 1) + ": " + header);
                }

                if (_columnCombo.Items.Count > 0)
                {
                    _columnCombo.SelectedIndex = 0;
                }

                _splitButton.Enabled = _columnCombo.Items.Count > 0;
                _statusLabel.Text = "列已加载，可开始拆分";
            }
            catch (Exception ex)
            {
                _statusLabel.Text = "读取列失败: " + ex.Message;
            }
            finally
            {
                SetBusy(false);
            }
        }

        private async Task SplitAsync()
        {
            if (string.IsNullOrWhiteSpace(_sourceFile) || _sheetCombo.SelectedIndex < 0 || _columnCombo.SelectedIndex < 0)
            {
                return;
            }

            var sheetName = _sheetCombo.SelectedItem.ToString();
            var columnIndex = _columnCombo.SelectedIndex;
            var fieldName = _headers[columnIndex];

            _statusLabel.Text = "正在拆分并生成文件...";
            SetBusy(true);

            try
            {
                var outputs = await Task.Run(() => ExcelSplitter.SplitByColumn(_sourceFile, sheetName, columnIndex, fieldName));
                var dir = Path.GetDirectoryName(_sourceFile);
                _statusLabel.Text = "完成：生成 " + outputs.Count + " 个文件\n目录：" + dir;
                MessageBox.Show(this, "拆分完成，共生成 " + outputs.Count + " 个文件。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                _statusLabel.Text = "拆分失败: " + ex.Message;
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void SetBusy(bool busy)
        {
            _chooseButton.Enabled = !busy;
            _sheetCombo.Enabled = !busy;
            _columnCombo.Enabled = !busy;
            _splitButton.Enabled = !busy && _columnCombo.Items.Count > 0;
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
        }
    }
}
