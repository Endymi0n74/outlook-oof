using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using OutlookOof.Core.Model;
using OutlookOof.Core.Storage;

namespace OutlookOof.Addin.Ui
{
    public sealed class SettingsForm : Form
    {
        private readonly TextBox _smtp = new TextBox { Width = 420 };
        private readonly TextBox _ews = new TextBox { Width = 420 };
        private readonly TextBox _autodiscover = new TextBox { Width = 420 };
        private readonly CheckBox _useWindows = new CheckBox { Text = "Utiliser l'identite Windows (Exchange on-premise en domaine uniquement ; laisser decoche pour OVH)", AutoSize = true };
        private readonly TextBox _user = new TextBox { Width = 300 };
        private readonly TextBox _password = new TextBox { Width = 200, UseSystemPasswordChar = true };
        private readonly TextBox _domain = new TextBox { Width = 160 };
        private readonly TextBox _timeZone = new TextBox { Width = 220 };
        private readonly TextBox _culture = new TextBox { Width = 100 };
        private readonly NumericUpDown _horizon = new NumericUpDown { Minimum = 1, Maximum = 365, Value = 60, Width = 80 };
        private readonly ComboBox _version = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 200 };
        private readonly CheckBox _insecure = new CheckBox { Text = "Accepter un certificat serveur non approuve (depannage uniquement)", AutoSize = true };
        private readonly CheckBox _useProxy = new CheckBox { Text = "Utiliser le proxy systeme", AutoSize = true, Checked = true };

        public SettingsForm()
        {
            Text = "OutlookOof - Parametres";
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

            _user.Enabled = false;
            _password.Enabled = false;
            _domain.Enabled = false;
            _useWindows.CheckedChanged += (s, e) => UpdateCredentialFields();

            _version.Items.AddRange(new object[]
            {
                "Exchange2010_SP1", "Exchange2010", "Exchange2010_SP2",
                "Exchange2013", "Exchange2013_SP1", "Exchange2016"
            });

            var root = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Dock = DockStyle.Fill
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            AddRow(root, "Boite (adresse SMTP)", _smtp);
            AddRow(root, "URL EWS", _ews);
            AddRow(root, "URL autodiscover", _autodiscover);
            AddRow(root, "", _useWindows);
            AddRow(root, "Utilisateur", _user);
            AddRow(root, "Mot de passe", _password);
            AddRow(root, "Domaine", _domain);
            AddRow(root, "Fuseau horaire", _timeZone);
            AddRow(root, "Culture", _culture);
            AddRow(root, "Horizon (jours)", _horizon);
            AddRow(root, "Version Exchange", _version);
            AddRow(root, "", _insecure);
            AddRow(root, "", _useProxy);

            var hint = new Label
            {
                AutoSize = true,
                ForeColor = Color.DimGray,
                MaximumSize = new Size(560, 0),
                Text = "OVH Hosted Exchange : Boite = adresse email complete (ex. prenom.nom@entreprise.fr), Utilisateur = la meme adresse email, " +
                       "Domaine vide, Mot de passe = celui de la boite ; laissez l'identite Windows decochee. URL EWS : vide pour l'autodiscover, " +
                       "ou https://ex?.mail.ovh.net/EWS/Exchange.asmx (numero de serveur visible dans l'espace client OVHcloud ; Private Exchange : " +
                       "nom d'hote de la plateforme). Le mot de passe est chiffre en DPAPI pour l'utilisateur Windows courant ; laissez-le vide pour " +
                       "conserver celui deja enregistre. Version Exchange : Exchange2010_SP1 par defaut (OVHcloud = Exchange SE, schema Exchange2016). " +
                       "Identite Windows : uniquement pour un Exchange on-premise dans le domaine."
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
            var save = new Button { Text = "Enregistrer", Width = 100, Height = 28 };
            var test = new Button { Text = "Tester la connexion", Width = 150, Height = 28 };
            save.Click += (s, e) => Guard("Settings.Save", OnSave);
            test.Click += (s, e) => Guard("Settings.Test", OnTest);
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(save);
            buttons.Controls.Add(test);
            root.Controls.Add(buttons, 1, root.RowCount);
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowCount++;

            Controls.Add(root);
            AcceptButton = save;
            CancelButton = cancel;

            LoadSettings();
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

        private void LoadSettings()
        {
            var settings = SettingsStore.Load();
            _smtp.Text = settings.SmtpAddress ?? "";
            _ews.Text = settings.EwsUrl ?? "";
            _autodiscover.Text = settings.AutodiscoverUrl ?? "";
            _useWindows.Checked = settings.UseDefaultCredentials;
            _user.Text = settings.CredentialUserName ?? "";
            _timeZone.Text = settings.TimeZoneId ?? "Romance Standard Time";
            _culture.Text = settings.Culture ?? "fr-FR";
            _horizon.Value = Math.Max(1, Math.Min(365, settings.HorizonDays));
            _insecure.Checked = settings.AllowUntrustedCertificate;
            _useProxy.Checked = settings.UseSystemProxy;

            var version = string.IsNullOrWhiteSpace(settings.RequestServerVersion) ? "Exchange2010_SP1" : settings.RequestServerVersion.Trim();
            var index = _version.Items.IndexOf(version);
            if (index < 0)
            {
                _version.Items.Add(version);
                index = _version.Items.IndexOf(version);
            }

            _version.SelectedIndex = index;
            UpdateCredentialFields();
        }

        private void UpdateCredentialFields()
        {
            var enabled = !_useWindows.Checked;
            _user.Enabled = enabled;
            _password.Enabled = enabled;
            _domain.Enabled = enabled;
        }

        private bool TrySave()
        {
            var smtp = _smtp.Text.Trim();
            if (smtp.Length > 0 && (!smtp.Contains("@") || smtp.IndexOf('@') == smtp.Length - 1))
            {
                MessageBox.Show(this, "Adresse SMTP invalide (exemple : prenom.nom@entreprise.fr).", "OutlookOof",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            var settings = SettingsStore.Load();
            settings.SmtpAddress = smtp;
            settings.EwsUrl = _ews.Text.Trim();
            settings.AutodiscoverUrl = _autodiscover.Text.Trim();
            settings.TimeZoneId = string.IsNullOrWhiteSpace(_timeZone.Text) ? "Romance Standard Time" : _timeZone.Text.Trim();
            settings.Culture = string.IsNullOrWhiteSpace(_culture.Text) ? "fr-FR" : _culture.Text.Trim();
            settings.HorizonDays = (int)_horizon.Value;
            settings.RequestServerVersion = _version.SelectedItem != null ? _version.SelectedItem.ToString() : "Exchange2010_SP1";
            settings.AllowUntrustedCertificate = _insecure.Checked;
            settings.UseSystemProxy = _useProxy.Checked;

            if (_useWindows.Checked)
            {
                settings.UseDefaultCredentials = true;
                SettingsStore.Save(settings);
                return true;
            }

            var user = _user.Text.Trim();
            if (user.Length == 0)
            {
                MessageBox.Show(this, "Indiquez l'adresse email de la boite (ex. prenom.nom@entreprise.fr ; ou DOMAINE\\utilisateur pour un Exchange on-premise).", "OutlookOof",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            var password = _password.Text;
            if (password.Length > 0)
            {
                var saved = SchedulerBridge.SaveCredentials(user, _domain.Text.Trim(), password);
                if (!saved.Ok)
                {
                    MessageBox.Show(this, "Impossible d'enregistrer les identifiants :\r\n" + saved.Error, "OutlookOof",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }

                _password.Text = "";
            }
            else if (!File.Exists(AppPaths.CredentialsFile))
            {
                MessageBox.Show(this, "Aucun identifiant enregistre : saisissez le mot de passe.", "OutlookOof",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            settings.UseDefaultCredentials = false;
            settings.CredentialUserName = user;
            SettingsStore.Save(settings);
            return true;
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

        private void OnSave()
        {
            if (!TrySave()) return;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void OnTest()
        {
            if (!TrySave()) return;

            using (new WaitCursor())
            {
                var result = SchedulerBridge.TestEws();
                MessageBox.Show(this, SchedulerBridge.FormatTestEws(result), "OutlookOof - Test EWS",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
    }
}
