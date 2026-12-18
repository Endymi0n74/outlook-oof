using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OutlookOof.Addin.Interop;
using OutlookOof.Addin.Ui;
using OutlookOof.Core.Storage;

namespace OutlookOof.Addin
{
    /// <summary>
    /// Add-in COM Outlook classique : ruban « Absences » + ouverture de la fenetre de gestion.
    /// ClassInterface AutoDual expose les methodes publiques (callbacks du ruban) via IDispatch.
    /// </summary>
    [ComVisible(true)]
    [Guid("2F8A6D41-7B3C-4E59-9A10-6C4D8E2B5F71")]
    [ProgId("OutlookOof.Addin")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private object _application;

        private const string RibbonXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
            "  <ribbon>" +
            "    <tabs>" +
            "      <tab idMso=\"TabMail\">" +
            "        <group id=\"grpOutlookOof\" label=\"Absences\">" +
            "          <button id=\"btnOofManager\" label=\"Absences...\" size=\"large\" imageMso=\"CalendarInsert\" onAction=\"OnOpenManager\" screentip=\"Gerer les messages d'absence\" supertip=\"Plusieurs messages d'absence programmes par dates ou par jour de la semaine.\"/>" +
            "          <button id=\"btnOofApply\" label=\"Appliquer\" size=\"large\" imageMso=\"SendDefault\" onAction=\"OnApplyNow\" screentip=\"Appliquer maintenant\" supertip=\"Programme immediatement l'absence dans Exchange, meme si une autre absence est active.\"/>" +
            "          <button id=\"btnOofSettings\" label=\"Parametres\" size=\"large\" imageMso=\"ApplicationOptionsDialog\" onAction=\"OnOpenSettings\" screentip=\"Parametres Exchange\" supertip=\"Adresse SMTP, URL EWS, identifiants, fuseau horaire.\"/>" +
            "        </group>" +
            "      </tab>" +
            "    </tabs>" +
            "  </ribbon>" +
            "</customUI>";

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                _application = application;
                AppPaths.EnsureCreated();
                AddinLog.Write("OnConnection mode=" + connectMode + " assembly=" + typeof(Connect).Assembly.GetName().Version);
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnConnection", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            try
            {
                AddinLog.Write("OnDisconnection mode=" + removeMode);
                ManagerForm.CloseSingleton();
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnDisconnection", ex);
            }
            finally
            {
                _application = null;
            }
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        public void OnBeginShutdown(ref Array custom)
        {
        }

        public string GetCustomUI(string ribbonID)
        {
            try
            {
                AddinLog.Write("GetCustomUI " + ribbonID);
                // Le ruban « Absences » est sur l'onglet Accueil de la fenetre principale Outlook.
                if (string.Equals(ribbonID, "Microsoft.Outlook.Explorer", StringComparison.OrdinalIgnoreCase))
                {
                    return RibbonXml;
                }

                // Les autres contextes (Mail.Read, Mail.Compose, ...) ne sont pas personnalises.
                return null;
            }
            catch (Exception ex)
            {
                AddinLog.Error("GetCustomUI", ex);
                return null;
            }
        }

        public void OnOpenManager(object control)
        {
            try
            {
                ManagerForm.ShowSingleton();
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnOpenManager", ex);
                ShowError("Impossible d'ouvrir la fenetre Absences", ex);
            }
        }

        public void OnOpenSettings(object control)
        {
            try
            {
                ManagerForm.OpenSettingsFromRibbon();
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnOpenSettings", ex);
                ShowError("Impossible d'ouvrir les parametres", ex);
            }
        }

        public void OnApplyNow(object control)
        {
            try
            {
                ManagerForm.ApplyNowFromRibbon();
            }
            catch (Exception ex)
            {
                AddinLog.Error("OnApplyNow", ex);
                ShowError("Impossible d'appliquer l'absence", ex);
            }
        }

        private static void ShowError(string title, Exception ex)
        {
            MessageBox.Show(title + " :\r\n" + ex.Message, "OutlookOof", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
