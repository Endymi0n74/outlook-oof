using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using OutlookOof.Core.Model;

namespace OutlookOof.Addin.Ui
{
    public sealed class RuleEditForm : Form
    {
        private static readonly string[] DayLabels = { "Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim" };
        private static readonly DayOfWeek[] DayValues =
        {
            DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday,
            DayOfWeek.Friday, DayOfWeek.Saturday, DayOfWeek.Sunday
        };

        private readonly OofRule _original;
        private readonly TextBox _name = new TextBox { Width = 520 };
        private readonly CheckBox _enabled = new CheckBox { Text = "Regle activee", AutoSize = true };
        private readonly NumericUpDown _priority = new NumericUpDown { Minimum = 0, Maximum = 10000, Value = 100, Width = 90 };
        private readonly ComboBox _kind = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 280 };
        private readonly ComboBox _audience = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 280 };
        private readonly DateTimePicker _onceStart = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy HH:mm", Width = 170 };
        private readonly DateTimePicker _onceEnd = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy HH:mm", Width = 170 };
        private readonly CheckBox[] _dayChecks = new CheckBox[7];
        private readonly DateTimePicker _startTime = new DateTimePicker { Format = DateTimePickerFormat.Time, ShowUpDown = true, Width = 90 };
        private readonly DateTimePicker _endTime = new DateTimePicker { Format = DateTimePickerFormat.Time, ShowUpDown = true, Width = 90 };
        private readonly NumericUpDown _endDayOffset = new NumericUpDown { Minimum = 0, Maximum = 7, Value = 0, Width = 60 };
        private readonly CheckBox _validFromCheck = new CheckBox { Text = "Du", AutoSize = true };
        private readonly DateTimePicker _validFrom = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Width = 110 };
        private readonly CheckBox _validToCheck = new CheckBox { Text = "au", AutoSize = true };
        private readonly DateTimePicker _validTo = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Width = 110 };
        private readonly TextBox _internal = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, Width = 520, Height = 90, AcceptsTab = false };
        private readonly TextBox _external = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, Width = 520, Height = 90, AcceptsTab = false };
        private readonly TableLayoutPanel _oncePanel;
        private readonly TableLayoutPanel _weeklyPanel;

        public OofRule Rule { get; private set; }

        public RuleEditForm(OofRule rule)
        {
            _original = rule;
            Text = rule == null ? "Nouvelle regle d'absence" : "Modifier la regle d'absence";
            Font = new Font("Segoe UI", 9F);
            AutoScaleMode = AutoScaleMode.Font;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            Padding = new Padding(12);

            _kind.Items.AddRange(new object[] { "Ponctuelle (dates et heures)", "Hebdomadaire (jours de la semaine)" });
            _audience.Items.AddRange(new object[] { "Aucune (interne uniquement)", "Contacts uniquement", "Tout le monde (externe)" });
            _audience.SelectedIndex = 2;

            for (var i = 0; i < 7; i++)
            {
                _dayChecks[i] = new CheckBox { Text = DayLabels[i], Tag = DayValues[i], AutoSize = true, Margin = new Padding(0, 0, 8, 0) };
            }

            _oncePanel = BuildOncePanel();
            _weeklyPanel = BuildWeeklyPanel();

            var root = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Dock = DockStyle.Fill
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            AddRow(root, "Nom", _name);
            AddRow(root, "Etat", _enabled);
            AddRow(root, "Priorite", _priority);
            AddRow(root, "Type", _kind);
            AddRow(root, "", _oncePanel);
            AddRow(root, "", _weeklyPanel);
            AddRow(root, "Message interne", _internal);
            AddRow(root, "Message externe", _external);
            AddRow(root, "Audience externe", _audience);

            var hint = new Label
            {
                AutoSize = true,
                ForeColor = Color.DimGray,
                Text = "Jetons : {name} {start} {end} {startDate} {endDate} {startTime} {endTime} {startDay} {endDay}\r\n" +
                       "Heures locales (fuseau defini dans Parametres). En cas de chevauchement, la priorite la plus haute gagne."
            };
            root.Controls.Add(hint, 1, root.RowCount);
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowCount++;

            var buttons = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.RightToLeft,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 8, 0, 0)
            };
            var cancel = new Button { Text = "Annuler", DialogResult = DialogResult.Cancel, Width = 90, Height = 28 };
            var ok = new Button { Text = "OK", Width = 90, Height = 28 };
            ok.Click += (s, e) => Guard("RuleEdit.Ok", OnOk);
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);
            root.Controls.Add(buttons, 1, root.RowCount);
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowCount++;

            Controls.Add(root);
            AcceptButton = ok;
            CancelButton = cancel;

            LoadRule(rule ?? new OofRule());

            _kind.SelectedIndexChanged += (s, e) => UpdatePanels();
            _validFromCheck.CheckedChanged += (s, e) => _validFrom.Enabled = _validFromCheck.Checked;
            _validToCheck.CheckedChanged += (s, e) => _validTo.Enabled = _validToCheck.Checked;
            UpdatePanels();
        }

        private static Label MakeLabel(string text)
        {
            return new Label { Text = text, AutoSize = true, Margin = new Padding(0, 6, 12, 6) };
        }

        private static void AddRow(TableLayoutPanel root, string label, Control control)
        {
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.Controls.Add(MakeLabel(label), 0, root.RowCount);
            root.Controls.Add(control, 1, root.RowCount);
            root.RowCount++;
        }

        private TableLayoutPanel BuildOncePanel()
        {
            var panel = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Margin = new Padding(0), Dock = DockStyle.Fill };
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            AddRow(panel, "Debut", _onceStart);
            AddRow(panel, "Fin", _onceEnd);
            return panel;
        }

        private TableLayoutPanel BuildWeeklyPanel()
        {
            var panel = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Margin = new Padding(0), Dock = DockStyle.Fill };
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var daysFlow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            daysFlow.Controls.AddRange(_dayChecks);
            AddRow(panel, "Jours", daysFlow);
            AddRow(panel, "Debut", _startTime);
            AddRow(panel, "Fin", _endTime);

            var offsetFlow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            offsetFlow.Controls.Add(_endDayOffset);
            offsetFlow.Controls.Add(new Label
            {
                Text = "jour(s) apres le debut (0 = meme jour ; si l'heure de fin est avant celle de debut, la fin tombe le lendemain)",
                AutoSize = true,
                Margin = new Padding(6, 6, 0, 0)
            });
            AddRow(panel, "Fin le", offsetFlow);

            var validFlow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            validFlow.Controls.Add(_validFromCheck);
            validFlow.Controls.Add(_validFrom);
            validFlow.Controls.Add(_validToCheck);
            validFlow.Controls.Add(_validTo);
            AddRow(panel, "Validite", validFlow);

            return panel;
        }

        private void LoadRule(OofRule rule)
        {
            _name.Text = rule.Name ?? "";
            _enabled.Checked = rule.Enabled;
            _priority.Value = Math.Max(0, Math.Min(10000, rule.Priority));
            _internal.Text = rule.InternalMessage ?? "";
            _external.Text = rule.ExternalMessage ?? "";
            _audience.SelectedIndex = rule.ExternalAudience == ExternalAudience.None ? 0 :
                rule.ExternalAudience == ExternalAudience.Contacts ? 1 : 2;

            var schedule = rule.Schedule ?? new ScheduleSpec();
            _kind.SelectedIndex = schedule.Kind == ScheduleKind.Weekly ? 1 : 0;

            var defaultStart = DefaultStart();
            var start = schedule.Start ?? defaultStart;
            var end = schedule.End ?? start.AddHours(2);
            _onceStart.Value = ClampPicker(start);
            _onceEnd.Value = ClampPicker(end);

            for (var i = 0; i < 7; i++)
            {
                _dayChecks[i].Checked = schedule.Days != null && schedule.Days.Contains(DayValues[i]);
            }

            _startTime.Value = DateTime.Today.Add(ParseTimeOr(schedule.StartTime, new TimeSpan(9, 0, 0)));
            _endTime.Value = DateTime.Today.Add(ParseTimeOr(schedule.EndTime, new TimeSpan(18, 0, 0)));
            _endDayOffset.Value = Math.Max(0, Math.Min(7, schedule.EndDayOffset));

            _validFromCheck.Checked = schedule.ValidFrom.HasValue;
            _validToCheck.Checked = schedule.ValidTo.HasValue;
            _validFrom.Value = ClampPicker(schedule.ValidFrom ?? DateTime.Today);
            _validTo.Value = ClampPicker(schedule.ValidTo ?? DateTime.Today.AddMonths(1));
            _validFrom.Enabled = _validFromCheck.Checked;
            _validTo.Enabled = _validToCheck.Checked;
        }

        private static DateTime DefaultStart()
        {
            var now = DateTime.Now;
            return new DateTime(now.Year, now.Month, now.Day, now.Hour, 0, 0).AddHours(1);
        }

        private static DateTime ClampPicker(DateTime value)
        {
            var min = new DateTime(1754, 1, 1);
            var max = new DateTime(9997, 12, 31);
            if (value < min) value = min;
            if (value > max) value = max;
            return new DateTime(value.Year, value.Month, value.Day, value.Hour, value.Minute, 0, DateTimeKind.Unspecified);
        }

        private static TimeSpan ParseTimeOr(string text, TimeSpan fallback)
        {
            return RuleValidator.TryParseTime(text, out var value) ? value : fallback;
        }

        private void UpdatePanels()
        {
            var weekly = _kind.SelectedIndex == 1;
            _weeklyPanel.Visible = weekly;
            _oncePanel.Visible = !weekly;
        }

        private void Guard(string context, Action action)
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                AddinLog.Error(context, ex);
                try
                {
                    if (IsDisposed) MessageBox.Show("Erreur :\r\n" + ex.Message, "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    else MessageBox.Show(this, "Erreur :\r\n" + ex.Message, "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch (Exception)
                {
                    // Ne jamais propager d'exception vers la boucle de messages d'Outlook.
                }
            }
        }

        private void OnOk()
        {
            var rule = (_original ?? new OofRule()).Clone();
            rule.Name = _name.Text.Trim();
            rule.Enabled = _enabled.Checked;
            rule.Priority = (int)_priority.Value;
            rule.InternalMessage = _internal.Text;
            rule.ExternalMessage = _external.Text;
            rule.ExternalAudience = _audience.SelectedIndex == 0 ? ExternalAudience.None :
                _audience.SelectedIndex == 1 ? ExternalAudience.Contacts : ExternalAudience.All;

            var schedule = new ScheduleSpec
            {
                Kind = _kind.SelectedIndex == 1 ? ScheduleKind.Weekly : ScheduleKind.Once
            };

            if (schedule.Kind == ScheduleKind.Once)
            {
                schedule.Start = _onceStart.Value;
                schedule.End = _onceEnd.Value;
            }
            else
            {
                schedule.Days = new List<DayOfWeek>();
                for (var i = 0; i < 7; i++)
                {
                    if (_dayChecks[i].Checked) schedule.Days.Add(DayValues[i]);
                }

                schedule.StartTime = _startTime.Value.ToString("HH:mm", CultureInfo.InvariantCulture);
                schedule.EndTime = _endTime.Value.ToString("HH:mm", CultureInfo.InvariantCulture);
                schedule.EndDayOffset = (int)_endDayOffset.Value;
                schedule.ValidFrom = _validFromCheck.Checked ? _validFrom.Value.Date : (DateTime?)null;
                schedule.ValidTo = _validToCheck.Checked ? _validTo.Value.Date : (DateTime?)null;
            }

            rule.Schedule = schedule;

            var errors = RuleValidator.Validate(rule);
            if (errors.Count > 0)
            {
                MessageBox.Show(this,
                    "Corrigez avant d'enregistrer :\r\n\r\n- " + string.Join("\r\n- ", errors),
                    "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Rule = rule;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
