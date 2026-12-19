Option Strict On
Option Explicit On

Imports System.Runtime.InteropServices
Imports System.Windows.Forms
Imports Office = Microsoft.Office.Core

' Eigener Tab "Anhangmanager" im Outlook-Hauptfenster (Explorer).
<ComVisible(True)>
Public Class AnhangRibbon
    Implements Office.IRibbonExtensibility

    Private Const RibbonXml As String =
        "<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">" &
        "  <ribbon>" &
        "    <tabs>" &
        "      <tab id=""tabAnhangManager"" label=""Anhangmanager"">" &
        "        <group id=""grpAnhaenge"" label=""Anhänge"">" &
        "          <button id=""btnAnhangManager"" size=""large""" &
        "                  label=""Dateitypen sperren / freigeben""" &
        "                  imageMso=""AttachFile""" &
        "                  screentip=""Outlook Anhangmanager""" &
        "                  supertip=""Level1Remove und Level1Add bearbeiten. Änderungen wirken nach einem Neustart von Outlook.""" &
        "                  onAction=""OnAnhangManager""/>" &
        "        </group>" &
        "      </tab>" &
        "    </tabs>" &
        "  </ribbon>" &
        "</customUI>"

    Public Function GetCustomUI(ribbonID As String) As String Implements Office.IRibbonExtensibility.GetCustomUI
        ' Nur im Hauptfenster anzeigen, nicht in Mail-/Termin-Fenstern
        If ribbonID = "Microsoft.Outlook.Explorer" Then Return RibbonXml
        Return Nothing
    End Function

    ' Callback des Buttons (muss Public sein)
    Public Sub OnAnhangManager(control As Office.IRibbonControl)
        Try
            ' Application.Version liefert z. B. "16.0.17928.20114" -> "16"
            Dim version As String = Globals.ThisAddIn.Application.Version.Split("."c)(0)
            Using frm As New FrmAnhangManager(version)
                frm.ShowDialog()
            End Using
        Catch ex As Exception
            MessageBox.Show("Der Anhangmanager konnte nicht geöffnet werden:" & Environment.NewLine & ex.Message,
                            "Outlook Anhangmanager", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

End Class
