using System;
using System.Drawing;
using System.Security.Cryptography;
using System.Windows.Forms;
using AgentOffice.Agent;
using AgentOffice.Taskpane;

namespace AgentOffice.SettingsApp
{
    internal sealed class SettingsForm : Form
    {
        private readonly TextBox _endpoint = new TextBox();
        private readonly TextBox _model = new TextBox();
        private readonly TextBox _key = new TextBox { UseSystemPasswordChar = true };
        private readonly ComboBox _language = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly CheckBox _confirm = new CheckBox { Text = "문서 편집 전에 확인", AutoSize = true, CheckState = CheckState.Indeterminate };
        private readonly Label _status = new Label { AutoSize = true, MaximumSize = new Size(475, 0) };
        private readonly CheckBox _clearKey = new CheckBox { Text = "저장된 API 키 지우기", AutoSize = true };
        private bool _settingsUnreadable;

        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SettingsForm());
        }

        internal SettingsForm()
        {
            Text = "DnA Office 설정";
            Font = new Font("Segoe UI", 10);
            MinimumSize = new Size(520, 370);
            ClientSize = new Size(540, 360);
            StartPosition = FormStartPosition.CenterScreen;
            var layout = new TableLayoutPanel { AutoScroll = true, Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 2 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            Controls.Add(layout);
            _language.Items.AddRange(new object[] { "자동", "한국어", "English", "Español" });
            AddRow(layout, "API 주소", _endpoint);
            AddRow(layout, "모델 ID", _model);
            AddRow(layout, "새 API 키", _key);
            AddRow(layout, "", _clearKey);
            AddRow(layout, "언어", _language);
            AddRow(layout, "", _confirm);
            var save = new Button { Text = "저장", AutoSize = true };
            save.Click += (sender, e) => SaveSettings();
            AddRow(layout, "", save);
            layout.Controls.Add(_status, 0, layout.RowCount++);
            layout.SetColumnSpan(_status, 2);
            AcceptButton = save;
            LoadSettings();
        }

        private static void AddRow(TableLayoutPanel layout, string label, Control field)
        {
            var row = layout.RowCount++;
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left }, 0, row);
            field.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            layout.Controls.Add(field, 1, row);
        }

        private void LoadSettings()
        {
            try
            {
                SettingsStorage.Read(HostSettings.SettingsFile);
                _endpoint.Text = ProviderSettings.BaseUrl;
                _model.Text = ProviderSettings.Model ?? "";
                _language.SelectedIndex = Array.IndexOf(new[] { "", "ko", "en", "es" }, HostSettings.Language ?? "");
                if (_language.SelectedIndex < 0) _language.SelectedIndex = 0;
                _confirm.Checked = HostSettings.ConfirmChanges;
                _status.Text = "API 키를 비워 두면 기존 키를 유지합니다.";
            }
            catch (Exception error)
            {
                _settingsUnreadable = true;
                ShowFailure(error);
            }
        }

        private void SaveSettings()
        {
            try
            {
                var recover = false;
                try { SettingsStorage.Read(HostSettings.SettingsFile); }
                catch (SettingsFormatException)
                {
                    if (MessageBox.Show(this,
                        "기존 설정 파일이 손상되었습니다. 원본을 따로 복사하고, 읽을 수 있는 백업이 있으면 복구한 뒤 저장할까요? 백업이 없으면 입력한 값으로 새 설정을 만듭니다.",
                        Text, MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
                    recover = true;
                }
                var endpoint = _endpoint.Text.Trim();
                if (endpoint.Length > 0 && (!Uri.TryCreate(endpoint, UriKind.Absolute, out var uri) ||
                    (uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeHttp)))
                {
                    _status.Text = "API 주소에 http:// 또는 https://로 시작하는 주소를 입력하세요.";
                    return;
                }
                var key = _clearKey.Checked ? "" : string.IsNullOrWhiteSpace(_key.Text) ? null : _key.Text;
                var language = _language.SelectedIndex < 0 ? null : new[] { "", "ko", "en", "es" }[_language.SelectedIndex];
                ProviderSettings.Save(key, _settingsUnreadable && endpoint.Length == 0 ? null : endpoint,
                    _settingsUnreadable && string.IsNullOrWhiteSpace(_model.Text) ? null : _model.Text,
                    null, null, null, recoverInvalid: recover, applyPreferences: settings =>
                        HostSettings.ApplyPreferences(settings, language,
                            _confirm.CheckState == CheckState.Indeterminate ? (bool?)null : _confirm.Checked));
                _key.Clear();
                _clearKey.Checked = false;
                _settingsUnreadable = false;
                LoadSettings();
                if (!_settingsUnreadable) _status.Text = recover
                    ? "저장했습니다. 기존 파일은 settings.json.invalid-*.bak으로 보존했습니다."
                    : "이 Windows 사용자 계정에 저장했습니다.";
            }
            catch (Exception error) { ShowFailure(error); }
        }

        private void ShowFailure(Exception error)
        {
            var log = Bridge.Log.SettingsFailure(error);
            var reason = error is SettingsFormatException ? "기존 설정 파일을 읽을 수 없습니다. 저장할 때 복구 여부를 선택할 수 있습니다."
                : error is UnauthorizedAccessException ? "Windows가 설정 파일에 대한 접근을 거부했습니다."
                : error is CryptographicException ? "Windows가 API 키를 암호화하지 못했습니다."
                : "로컬 설정을 읽거나 저장하지 못했습니다.";
            _status.Text = reason + (log == null ? " 진단 로그도 기록할 수 없었습니다." : Environment.NewLine + log);
        }
    }
}
