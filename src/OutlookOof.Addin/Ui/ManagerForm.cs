using System;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using OutlookOof.Core.Model;
using OutlookOof.Core.Reporting;
using OutlookOof.Core.Storage;
using OutlookOof.Core.Text;

namespace OutlookOof.Addin.Ui
{
    public sealed class ManagerForm : Form
    {
        private static ManagerForm _instance;

        private readonly ListView _list;
        private readonly Label _summary;
        private readonly TextBox _details;
        private readonly Button _btnAdd;
        private readonly Button _btnEdit;
        private readonly Button _btnDelete;
        private readonly Button _btnToggle;
        private readonly Button _btnApply;
        private readonly Button _btnDisable;
        private readonly Button _btnTest;
        private readonly Button _btnSettings;
        private readonly Button _btnRefresh;
        private readonly Button _btnFolder;

        private RulesFile _rulesFile = new RulesFile();
        private StatusReport _report;
        private bool _busy;

        private static bool _visualStylesInitialized;

        /// <summary>
        /// Initialisation WinForms differee au premier affichage d'une fenetre : le type
        /// ManagerForm peut ainsi etre touche par OnDisconnection (fermeture) sans activer
        /// de contexte visuel WinForms pendant l'arret d'Outlook.
        /// </summary>
        private static void EnsureVisualStyles()
        {
            if (_visualStylesInitialized) return;
            _visualStylesInitialized = true;

            try
            {
                Application.EnableVisualStyles();
            }
            catch (Exception ex)
            {
                AddinLog.Error("EnableVisualStyles", ex);
            }

            try
            {
                Application.SetCompatibleTextRenderingDefault(false);
            }
            catch (Exception)
            {
                // Deja initialise par un autre composant.
            }
        }

        public static void ShowSingleton()
        {
            EnsureVisualStyles();
            if (_instance != null && !_instance.IsDisposed)
            {
                if (_instance.WindowState == FormWindowState.Minimized) _instance.WindowState = FormWindowState.Normal;
                _instance.Activate();
                _instance.BringToFront();
                return;
            }

            _instance = new ManagerForm();
            _instance.FormClosed += (s, e) => _instance = null;

            var owner = NativeMethods.GetForegroundWindow();
            if (owner != IntPtr.Zero) _instance.Show(new WindowWrapper(owner));
            else _instance.Show();
        }

        public static void CloseSingleton()
        {
            if (_instance != null && !_instance.IsDisposed)
            {
                try { _instance.Close(); } catch (Exception) { }
            }

            _instance = null;
        }

        public static void OpenSettingsFromRibbon()
        {
            EnsureVisualStyles();
            using (var dialog = new SettingsForm())
            {
                var owner = NativeMethods.GetForegroundWindow();
                if (owner != IntPtr.Zero) dialog.ShowDialog(new WindowWrapper(owner));
                else dialog.ShowDialog();
            }
        }

        public static void ApplyNowFromRibbon()
        {
            var ownerHandle = NativeMethods.GetForegroundWindow();
            IWin32Window owner = ownerHandle != IntPtr.Zero ? (IWin32Window)new WindowWrapper(ownerHandle) : null;

            using (new WaitCursor())
            {
                var outcome = SchedulerBridge.ParseOutcome(SchedulerBridge.Apply(false));
                if (outcome.Result == "manual-override")
                {
                    var answer = MessageBox.Show(owner,
                        "Une absence geree manuellement est active dans Exchange.\r\n\r\nVoulez-vous l'ecraser par l'absence programmee par OutlookOof ?",
                        "OutlookOof", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                    if (answer == DialogResult.Yes)
                    {
                        outcome = SchedulerBridge.ParseOutcome(SchedulerBridge.Apply(true));
                    }
                }

                MessageBox.Show(owner, SchedulerBridge.DescribeOutcome(outcome), "OutlookOof - Appliquer maintenant",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        public ManagerForm()
        {
            Text = "OutlookOof - Absences programmees";
            Font = new Font("Segoe UI", 9F);
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(1000, 680);
            MinimumSize = new Size(840, 560);
            ShowInTaskbar = true;

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(10)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 150F));

            _summary = new Label
            {
                Dock = DockStyle.Fill,
                AutoSize = false,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "Chargement..."
            };
            root.Controls.Add(_summary, 0, 0);

            _list = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                HideSelection = false,
                MultiSelect = false,
                GridLines = true
            };
            _list.Columns.Add("Nom", 230);
            _list.Columns.Add("Planning", 420);
            _list.Columns.Add("Priorite", 65, HorizontalAlignment.Right);
            _list.Columns.Add("Active", 60);
            _list.DoubleClick += (s, e) => Guard("ListDoubleClick", EditSelected);
            _list.SelectedIndexChanged += (s, e) => Guard("ListSelectedIndexChanged", UpdateButtons);
            _list.KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete) Guard("ListDelete", DeleteSelected); };
            root.Controls.Add(_list, 0, 1);

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                WrapContents = true,
                Padding = new Padding(0, 8, 0, 8)
            };

            _btnAdd = MakeButton("Ajouter", AddRule);
            _btnEdit = MakeButton("Modifier", EditSelected);
            _btnDelete = MakeButton("Supprimer", DeleteSelected);
            _btnToggle = MakeButton("Activer / Desactiver", ToggleSelected);
            _btnApply = MakeButton("Appliquer maintenant", ApplyNow);
            _btnDisable = MakeButton("Desactiver l'absence", DisableOof);
            _btnTest = MakeButton("Tester EWS", TestEws);
            _btnSettings = MakeButton("Parametres", OpenSettings);
            _btnRefresh = MakeButton("Actualiser", RefreshAll);
            _btnFolder = MakeButton("Dossier", OpenFolder);

            buttons.Controls.AddRange(new Control[]
            {
                _btnAdd, _btnEdit, _btnDelete, _btnToggle, _btnApply, _btnDisable,
                _btnTest, _btnSettings, _btnRefresh, _btnFolder
            });
            root.Controls.Add(buttons, 0, 2);

            _details = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = SystemColors.Window,
                Font = new Font("Consolas", 9F)
            };
            root.Controls.Add(_details, 0, 3);

            Controls.Add(root);
            Shown += (s, e) => Guard("Shown", RefreshAll);
        }

        private Button MakeButton(string text, Action handler)
        {
            var button = new Button
            {
                Text = text,
                AutoSize = true,
                Height = 28,
                Padding = new Padding(6, 2, 6, 2),
                UseVisualStyleBackColor = true,
                Margin = new Padding(0, 0, 6, 0)
            };
            button.Click += (s, e) => Guard("Bouton " + text, handler);
            return button;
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
                ShowUnexpected(ex);
            }
        }

        private void RefreshAll()
        {
            ReloadRules();
            RefreshStatus();
        }

        private void ReloadRules()
        {
            try
            {
                _rulesFile = RulesStore.Load();
            }
            catch (Exception ex)
            {
                AddinLog.Error("ReloadRules", ex);
                _rulesFile = new RulesFile();
            }

            var selectedId = SelectedRuleId();
            _list.BeginUpdate();
            _list.Items.Clear();
            foreach (var rule in _rulesFile.Rules)
            {
                if (rule == null) continue;
                var item = new ListViewItem(rule.Name ?? "(sans nom)") { Tag = rule };
                item.SubItems.Add(ScheduleText.Describe(rule));
                item.SubItems.Add(rule.Priority.ToString(CultureInfo.InvariantCulture));
                item.SubItems.Add(rule.Enabled ? "Oui" : "Non");
                if (!rule.Enabled) item.ForeColor = Color.Gray;
                _list.Items.Add(item);
                if (selectedId != null && rule.Id == selectedId) item.Selected = true;
            }

            _list.EndUpdate();
            UpdateButtons();
        }

        private void RefreshStatus()
        {
            if (_busy) return;
            _busy = true;
            Cursor = Cursors.WaitCursor;
            _summary.Text = "Interrogation d'Exchange...";
            UpdateButtons();

            Task.Run(() =>
            {
                string error;
                var report = SchedulerBridge.GetStatus(out error);
                return new StatusResult { Report = report, Error = error };
            }).ContinueWith(task =>
            {
                OnUi(() =>
                {
                    _busy = false;
                    Cursor = Cursors.Default;

                    if (task.IsFaulted)
                    {
                        _report = null;
                        _summary.Text = "Planificateur indisponible";
                        _details.Text = (task.Exception != null ? task.Exception.GetBaseException().Message : "Erreur inattendue");
                    }
                    else
                    {
                        var result = task.Result;
                        _report = result.Report;
                        if (_report == null)
                        {
                            _summary.Text = "Planificateur indisponible";
                            _details.Text = result.Error ?? "Impossible d'interroger OutlookOof.Scheduler.";
                        }
                        else
                        {
                            _summary.Text = BuildSummary(_report);
                            _details.Text = BuildDetails(_report);
                        }
                    }

                    UpdateButtons();
                });
            });
        }

        private static string BuildSummary(StatusReport report)
        {
            if (!report.Configured)
            {
                return "Exchange non configure - ouvrez « Parametres » pour renseigner l'adresse SMTP.";
            }

            var exchange = report.Exchange;
            if (exchange == null || !exchange.Reachable)
            {
                return "Exchange injoignable : " + ((exchange != null && !string.IsNullOrEmpty(exchange.Error)) ? exchange.Error : "erreur inconnue");
            }

            string text;
            if (string.IsNullOrEmpty(exchange.State) || string.Equals(exchange.State, "Disabled", StringComparison.OrdinalIgnoreCase))
            {
                text = "Aucune absence active dans Exchange.";
            }
            else
            {
                var state = string.Equals(exchange.State, "Enabled", StringComparison.OrdinalIgnoreCase) ? "activee" : "programmee";
                text = "Absence Exchange : " + state + " du " + LocalDateTime(exchange.StartUtc) + " au " + LocalDateTime(exchange.EndUtc) +
                       (exchange.OwnedByUs ? " (regle OutlookOof)" : " (geree manuellement)");
            }

            if (report.Occurrences != null && report.Occurrences.Count > 0)
            {
                var next = report.Occurrences[0];
                text += "\r\nProchaine : " + next.StartLocal + " -> " + next.EndLocal + " - " + next.RuleName;
                if (report.Occurrences.Count > 1) text += " (+" + (report.Occurrences.Count - 1) + " autres)";
            }
            else
            {
                text += "\r\nAucune occurrence a venir dans l'horizon.";
            }

            return text;
        }

        private static string BuildDetails(StatusReport report)
        {
            var builder = new System.Text.StringBuilder();
            builder.AppendLine("Dossier : " + report.Home);
            if (report.Configured)
            {
                builder.AppendLine("Boite   : " + report.SmtpAddress);
                builder.AppendLine("URL EWS : " + (string.IsNullOrEmpty(report.EwsUrl) ? "(non resolue)" : report.EwsUrl));
                if (report.Exchange != null && report.Exchange.Reachable)
                {
                    builder.AppendLine("Absence : " + report.Exchange.State + " du " + LocalDateTime(report.Exchange.StartUtc) + " au " +
                                       LocalDateTime(report.Exchange.EndUtc) + (report.Exchange.OwnedByUs ? " [OutlookOof]" : "") +
                                       " | audience " + report.Exchange.Audience);
                    if (!string.IsNullOrEmpty(report.Exchange.InternalMessage))
                    {
                        builder.AppendLine("  Interne : " + OneLine(report.Exchange.InternalMessage));
                        builder.AppendLine("  Externe : " + OneLine(report.Exchange.ExternalMessage));
                    }
                }
                else if (report.Exchange != null)
                {
                    builder.AppendLine("Absence : injoignable - " + report.Exchange.Error);
                }
            }

            if (!string.IsNullOrEmpty(report.Warning))
            {
                builder.AppendLine("Avertissement : " + report.Warning);
            }

            if (report.LastRun != null)
            {
                builder.AppendLine("Derniere execution : " + LocalDateTime(report.LastRun.AtUtc) + "  " + report.LastRun.Result + " - " + report.LastRun.Detail);
            }

            if (report.Occurrences != null && report.Occurrences.Count > 0)
            {
                builder.AppendLine("Prochaines occurrences :");
                foreach (var occurrence in report.Occurrences)
                {
                    builder.AppendLine("  " + occurrence.StartLocal + " -> " + occurrence.EndLocal + "  " + occurrence.RuleName);
                }
            }
            else
            {
                builder.AppendLine("Aucune occurrence a venir dans l'horizon.");
            }

            return builder.ToString();
        }

        private static string LocalDateTime(string utcText)
        {
            if (string.IsNullOrWhiteSpace(utcText)) return "?";
            if (DateTime.TryParse(utcText, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var value))
            {
                return value.ToLocalTime().ToString("dd/MM/yyyy HH:mm");
            }

            return utcText;
        }

        private static string OneLine(string text)
        {
            if (string.IsNullOrEmpty(text)) return "(vide)";
            var line = text.Replace("\r", "").Split('\n')[0].Trim();
            return line.Length > 110 ? line.Substring(0, 110) + "..." : line;
        }

        private void UpdateButtons()
        {
            var hasSelection = _list.SelectedItems.Count > 0;
            var idle = !_busy;

            _btnAdd.Enabled = idle;
            _btnEdit.Enabled = idle && hasSelection;
            _btnDelete.Enabled = idle && hasSelection;
            _btnToggle.Enabled = idle && hasSelection;
            _btnApply.Enabled = idle;
            _btnDisable.Enabled = idle;
            _btnTest.Enabled = idle;
            _btnRefresh.Enabled = idle;
            _btnSettings.Enabled = idle;
            _btnFolder.Enabled = true;
        }

        private OofRule SelectedRule()
        {
            if (_list.SelectedItems.Count == 0) return null;
            return _list.SelectedItems[0].Tag as OofRule;
        }

        private string SelectedRuleId()
        {
            var rule = SelectedRule();
            return rule == null ? null : rule.Id;
        }

        private void SelectRule(string id)
        {
            foreach (ListViewItem item in _list.Items)
            {
                var rule = item.Tag as OofRule;
                if (rule != null && rule.Id == id)
                {
                    item.Selected = true;
                    item.EnsureVisible();
                    return;
                }
            }
        }

        private bool SaveRules()
        {
            try
            {
                RulesStore.Save(_rulesFile);
                return true;
            }
            catch (Exception ex)
            {
                AddinLog.Error("SaveRules", ex);
                MessageBox.Show(this, "Impossible d'enregistrer les regles :\r\n" + ex.Message, "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        private void AddRule()
        {
            using (var dialog = new RuleEditForm(null))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                _rulesFile.Rules.Add(dialog.Rule);
                if (!SaveRules()) return;
                ReloadRules();
                SelectRule(dialog.Rule.Id);
                PromptApplyAfterEdit();
            }
        }

        private void EditSelected()
        {
            var selected = SelectedRule();
            if (selected == null) return;

            using (var dialog = new RuleEditForm(selected.Clone()))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                var index = _rulesFile.Rules.FindIndex(r => r != null && r.Id == selected.Id);
                if (index < 0) return;
                _rulesFile.Rules[index] = dialog.Rule;
                if (!SaveRules()) return;
                ReloadRules();
                SelectRule(dialog.Rule.Id);
                PromptApplyAfterEdit();
            }
        }

        private void DeleteSelected()
        {
            var selected = SelectedRule();
            if (selected == null) return;

            var answer = MessageBox.Show(this,
                "Supprimer la regle « " + selected.Name + " » ?",
                "OutlookOof", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes) return;

            _rulesFile.Rules.RemoveAll(r => r != null && r.Id == selected.Id);
            if (!SaveRules()) return;
            ReloadRules();
            RefreshStatus();
        }

        private void ToggleSelected()
        {
            var selected = SelectedRule();
            if (selected == null) return;
            selected.Enabled = !selected.Enabled;
            if (!SaveRules()) return;
            ReloadRules();
            RefreshStatus();
        }

        private void PromptApplyAfterEdit()
        {
            var answer = MessageBox.Show(this,
                "Regle enregistree.\r\n\r\nAppliquer tout de suite dans Exchange ?\r\n(Sinon, la tache planifiee l'appliquera au prochain passage, sous 15 minutes.)",
                "OutlookOof", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            if (answer == DialogResult.Yes) ApplyNow();
            else RefreshStatus();
        }

        private void ApplyNow()
        {
            if (_busy) return;
            StartBusy("Application de l'absence...");

            Task.Run(() => SchedulerBridge.ParseOutcome(SchedulerBridge.Apply(false))).ContinueWith(task =>
            {
                OnUi(() =>
                {
                    if (task.IsFaulted)
                    {
                        EndBusy();
                        ShowUnexpected(task.Exception);
                        return;
                    }

                    var outcome = task.Result;
                    if (outcome.Result == "manual-override")
                    {
                        var answer = MessageBox.Show(this,
                            "Une absence geree manuellement est active dans Exchange.\r\n\r\nVoulez-vous l'ecraser par l'absence programmee par OutlookOof ?",
                            "OutlookOof", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                        if (answer == DialogResult.Yes)
                        {
                            StartBusy("Application de l'absence...");
                            Task.Run(() => SchedulerBridge.ParseOutcome(SchedulerBridge.Apply(true))).ContinueWith(forcedTask =>
                            {
                                OnUi(() =>
                                {
                                    EndBusy();
                                    if (forcedTask.IsFaulted) ShowUnexpected(forcedTask.Exception);
                                    else ShowOutcome(forcedTask.Result);
                                    RefreshStatus();
                                });
                            });
                            return;
                        }

                        EndBusy();
                        RefreshStatus();
                        return;
                    }

                    EndBusy();
                    ShowOutcome(outcome);
                    RefreshStatus();
                });
            });
        }

        private void DisableOof()
        {
            if (_busy) return;
            var answer = MessageBox.Show(this,
                "Desactiver l'absence actuelle dans Exchange ?\r\n\r\nUne absence geree manuellement n'est pas modifiee.",
                "OutlookOof", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes) return;

            StartBusy("Desactivation de l'absence...");
            Task.Run(() => SchedulerBridge.Disable()).ContinueWith(task =>
            {
                OnUi(() =>
                {
                    EndBusy();
                    if (task.IsFaulted)
                    {
                        ShowUnexpected(task.Exception);
                    }
                    else
                    {
                        ShowOutcome(SchedulerBridge.ParseOutcome(task.Result));
                    }

                    RefreshStatus();
                });
            });
        }

        private void TestEws()
        {
            if (_busy) return;
            StartBusy("Test de la connexion EWS...");
            Task.Run(() => SchedulerBridge.TestEws()).ContinueWith(task =>
            {
                OnUi(() =>
                {
                    EndBusy();
                    if (task.IsFaulted)
                    {
                        ShowUnexpected(task.Exception);
                    }
                    else
                    {
                        MessageBox.Show(this, SchedulerBridge.FormatTestEws(task.Result), "OutlookOof - Test EWS",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }

                    UpdateButtons();
                });
            });
        }

        private void OpenSettings()
        {
            using (var dialog = new SettingsForm())
            {
                dialog.ShowDialog(this);
            }

            RefreshAll();
        }

        private void OpenFolder()
        {
            try
            {
                System.Diagnostics.Process.Start("explorer.exe", "\"" + AppPaths.Root + "\"");
            }
            catch (Exception ex)
            {
                AddinLog.Error("OpenFolder", ex);
                MessageBox.Show(this, "Impossible d'ouvrir le dossier : " + ex.Message, "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void StartBusy(string message)
        {
            _busy = true;
            Cursor = Cursors.WaitCursor;
            _summary.Text = message;
            UpdateButtons();
        }

        private void EndBusy()
        {
            _busy = false;
            Cursor = Cursors.Default;
            UpdateButtons();
        }

        private void ShowOutcome(SchedulerOutcomeDto outcome)
        {
            MessageBox.Show(this, SchedulerBridge.DescribeOutcome(outcome), "OutlookOof",
                MessageBoxButtons.OK, outcome.Result == "error" ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        private void ShowUnexpected(Exception exception)
        {
            var message = exception != null ? exception.GetBaseException().Message : "Erreur inattendue";
            AddinLog.Error("Unexpected", exception);
            try
            {
                if (IsDisposed) MessageBox.Show("Erreur :\r\n" + message, "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Error);
                else MessageBox.Show(this, "Erreur :\r\n" + message, "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception)
            {
                // La fenetre est peut-etre en cours de fermeture : ne jamais propager vers Outlook.
            }
        }

        private void OnUi(Action action)
        {
            try
            {
                if (IsDisposed) return;
                if (IsHandleCreated)
                {
                    BeginInvoke(new Action(() =>
                    {
                        if (IsDisposed) return;
                        try { action(); }
                        catch (Exception ex) { AddinLog.Error("OnUi", ex); ShowUnexpected(ex); }
                    }));
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnUi(BeginInvoke)", ex);
            }
        }

        private sealed class StatusResult
        {
            public StatusReport Report { get; set; }
            public string Error { get; set; }
        }
    }

    internal sealed class WaitCursor : IDisposable
    {
        public WaitCursor()
        {
            Cursor.Current = Cursors.WaitCursor;
        }

        public void Dispose()
        {
            Cursor.Current = Cursors.Default;
        }
    }
}
