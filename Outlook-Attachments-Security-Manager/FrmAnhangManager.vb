Option Strict On
Option Explicit On

Imports System.Collections.Generic
Imports System.Drawing
Imports System.Windows.Forms
Imports Microsoft.Win32

' Outlook Anhangmanager – bearbeitet Level1Remove und Level1Add unter
' HKCU\Software\Microsoft\Office\<Version>.0\Outlook\Security
' Das Formular wird komplett im Code aufgebaut (kein Designer nötig).
Public Class FrmAnhangManager
    Inherits Form

    ' ---- Dateitypen: hier ergänzen oder entfernen ----------------------------
    ' Blauer Rahmen: von Outlook standardmäßig gesperrt -> per Level1Remove freigeben
    Private Shared ReadOnly GruppeGesperrt As String() = (
        "ade;adp;app;asp;bas;bat;cer;chm;cmd;cnt;com;cpl;crt;csh;exe;fxp;hlp;hpj;hta;" &
        "inf;ins;isp;its;js;jse;ksh;lnk;mad;maf;mag;mam;maq;mar;mas;mat;mau;mav;maw;" &
        "mda;mdb;mde;mdt;mdw;mdz;msc;msi;msp;mst;ops;osd;pcd;pif;prf;prg;pst;reg;scf;" &
        "scr;sct;shb;shs;tmp;url;vb;vbe;vbp;vbs;vsmacros;vss;vst;vsw;ws;wsc;wsf;wsh").Split(";"c)

    ' Orangener Rahmen: standardmäßig bzw. je nach Version freigegeben -> per Level1Add sperren
    Private Shared ReadOnly GruppeErlaubt As String() = (
        "doc;docm;docx;dot;dotm;dotx;xls;xla;xlam;xlsb;xlsm;xlsx;xlt;xltm;xltx;" &
        "ppam;pptm;pptx;accda;accdb;accdc;accde;accdp;accdr;accdt;accdu;accdw;" &
        "rar;zip;7z").Split(";"c)
    ' ---------------------------------------------------------------------------

    Private Const Spalten As Integer = 12      ' Checkboxen pro Zeile

    Private ReadOnly _version As String
    Private ReadOnly _schluessel As String
    Private ReadOnly _policySchluessel As String
    Private ReadOnly _boxen As New Dictionary(Of String, CheckBox)(StringComparer.OrdinalIgnoreCase)
    Private ReadOnly _reihenfolge As New List(Of String)
    Private ReadOnly _unbekannt As New List(Of String)   ' Einträge aus der Registry, die keine Checkbox haben

    Private _rbRemove As RadioButton
    Private _rbAdd As RadioButton
    Private _lblModus As Label
    Private _lblPolicy As Label

    Private _aktiverWert As String = "Level1Remove"
    Private _laedt As Boolean
    Private _geaendert As Boolean

    Public Sub New(officeVersion As String)
        _version = officeVersion
        _schluessel = "Software\Microsoft\Office\" & _version & ".0\Outlook\Security"
        _policySchluessel = "Software\Policies\Microsoft\Office\" & _version & ".0\Outlook\Security"
        AufbauUI()
        LadeWerte()
    End Sub

    ' ======================= Oberfläche =======================
    ' Alles wird über Layout-Panels mit AutoSize angeordnet: keine festen Pixelwerte,
    ' daher passt sich das Fenster an Schriftgröße und Bildschirmskalierung an.

    Private Sub AufbauUI()
        SuspendLayout()
        AutoScaleMode = AutoScaleMode.None
        Font = New Font("Segoe UI", 9.0F)
        Text = "Outlook Anhangmanager"
        StartPosition = FormStartPosition.CenterScreen
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        ShowInTaskbar = False
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink

        Dim haupt As New FlowLayoutPanel With {
            .FlowDirection = FlowDirection.TopDown, .WrapContents = False,
            .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .Location = New Point(0, 0), .Padding = New Padding(10)}

        haupt.Controls.Add(New Label With {
            .Text = "Ihre Outlook-Version: " & _version & ".0", .AutoSize = True,
            .Margin = New Padding(3, 0, 3, 6)})

        _rbRemove = New RadioButton With {
            .Text = "Level1Remove – standardmäßig gesperrte Dateitypen freigeben",
            .AutoSize = True, .Checked = True, .Margin = New Padding(3, 0, 3, 0)}
        _rbAdd = New RadioButton With {
            .Text = "Level1Add – standardmäßig freigegebene Dateitypen sperren",
            .AutoSize = True, .Margin = New Padding(3, 0, 3, 6)}
        haupt.Controls.Add(_rbRemove)
        haupt.Controls.Add(_rbAdd)

        _lblModus = New Label With {.AutoSize = True, .Font = New Font(Font, FontStyle.Bold),
                                    .Margin = New Padding(3, 0, 3, 2)}
        haupt.Controls.Add(_lblModus)

        _lblPolicy = New Label With {.AutoSize = True, .ForeColor = Color.DarkRed, .Visible = False,
                                     .Margin = New Padding(3, 0, 3, 2)}
        haupt.Controls.Add(_lblPolicy)

        FuegeGruppeHinzu(haupt, "Standardmäßig gesperrt (zum Freigeben: Level1Remove)",
                         GruppeGesperrt, Color.SteelBlue)
        FuegeGruppeHinzu(haupt, "Standardmäßig bzw. je nach Version freigegeben (zum Sperren: Level1Add)",
                         GruppeErlaubt, Color.DarkOrange)

        Dim knopfleiste As New FlowLayoutPanel With {
            .FlowDirection = FlowDirection.LeftToRight, .WrapContents = False,
            .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .Margin = New Padding(0, 10, 0, 0)}
        Dim btnAlle = MachButton(knopfleiste, "Alle anhaken")
        Dim btnKeine = MachButton(knopfleiste, "Keine anhaken")
        Dim btnNeu = MachButton(knopfleiste, "Neu laden")
        Dim btnSpeichern = MachButton(knopfleiste, "Speichern")
        Dim btnSchliessen = MachButton(knopfleiste, "Schließen")
        btnSpeichern.Margin = New Padding(24, 3, 3, 3)   ' etwas Abstand zu den Auswahl-Knöpfen
        haupt.Controls.Add(knopfleiste)

        haupt.Controls.Add(New Label With {
            .Text = "Änderungen werden erst nach einem Neustart von Outlook wirksam.",
            .AutoSize = True, .ForeColor = Color.DimGray, .Margin = New Padding(3, 6, 3, 0)})

        AddHandler btnAlle.Click, Sub() SetzeAlle(True)
        AddHandler btnKeine.Click, Sub() SetzeAlle(False)
        AddHandler btnNeu.Click, Sub()
                                     If FrageSpeichern() Then LadeWerte()
                                 End Sub
        AddHandler btnSpeichern.Click, Sub() Speichern(stumm:=False)
        AddHandler btnSchliessen.Click, Sub() Close()
        AddHandler _rbAdd.CheckedChanged, AddressOf Modus_Geaendert

        AcceptButton = btnSpeichern
        CancelButton = btnSchliessen

        Controls.Add(haupt)
        ResumeLayout(False)
        PerformLayout()
    End Sub

    Private Sub FuegeGruppeHinzu(ziel As FlowLayoutPanel, titel As String, endungen As String(), farbe As Color)
        ziel.Controls.Add(New Label With {
            .Text = titel, .AutoSize = True, .ForeColor = farbe,
            .Font = New Font(Font, FontStyle.Bold), .Margin = New Padding(3, 10, 3, 2)})

        ' Raster: Spaltenbreite richtet sich automatisch nach dem längsten Eintrag
        Dim raster As New TableLayoutPanel With {
            .ColumnCount = Spalten, .GrowStyle = TableLayoutPanelGrowStyle.AddRows,
            .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .Margin = New Padding(12, 0, 3, 0)}

        For Each endung In endungen
            Dim cb As New CheckBox With {
                .Text = endung, .Name = "chk_" & endung,
                .AutoSize = True, .Margin = New Padding(0, 0, 10, 0)}
            AddHandler cb.CheckedChanged, AddressOf Box_Geaendert
            raster.Controls.Add(cb)
            _boxen(endung) = cb
            _reihenfolge.Add(endung)
        Next

        ziel.Controls.Add(raster)
    End Sub

    Private Function MachButton(ziel As FlowLayoutPanel, beschriftung As String) As Button
        Dim b As New Button With {
            .Text = beschriftung, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .Padding = New Padding(8, 2, 8, 2)}
        ziel.Controls.Add(b)
        Return b
    End Function

    ' ======================= Ereignisse =======================

    Private Sub Box_Geaendert(sender As Object, e As EventArgs)
        If Not _laedt Then _geaendert = True
    End Sub

    Private Sub SetzeAlle(wert As Boolean)
        For Each cb In _boxen.Values
            cb.Checked = wert
        Next
    End Sub

    Private Sub Modus_Geaendert(sender As Object, e As EventArgs)
        If _laedt Then Return
        Dim neuerWert As String = If(_rbAdd.Checked, "Level1Add", "Level1Remove")
        If neuerWert = _aktiverWert Then Return

        If Not FrageSpeichern() Then
            ' Abgebrochen: alte Auswahl wiederherstellen
            _laedt = True
            _rbAdd.Checked = (_aktiverWert = "Level1Add")
            _rbRemove.Checked = Not _rbAdd.Checked
            _laedt = False
            Return
        End If

        _aktiverWert = neuerWert
        LadeWerte()
    End Sub

    Protected Overrides Sub OnFormClosing(e As FormClosingEventArgs)
        If Not FrageSpeichern() Then e.Cancel = True
        MyBase.OnFormClosing(e)
    End Sub

    ' ======================= Registry =======================

    Private Sub LadeWerte()
        _laedt = True
        _unbekannt.Clear()
        For Each cb In _boxen.Values
            cb.Checked = False          ' vorher alles leeren, sonst bleiben Haken vom anderen Modus stehen
        Next

        For Each endung In Zerlege(LeseWert(_aktiverWert))
            Dim cb As CheckBox = Nothing
            If _boxen.TryGetValue(endung, cb) Then
                cb.Checked = True
            Else
                _unbekannt.Add(endung)
            End If
        Next

        _laedt = False
        _geaendert = False
        AktualisiereHinweise()
    End Sub

    Private Function LeseWert(name As String) As String
        Using key As RegistryKey = Registry.CurrentUser.OpenSubKey(_schluessel)
            If key Is Nothing Then Return ""
            Dim wert As String = TryCast(key.GetValue(name), String)
            Return If(wert, "")
        End Using
    End Function

    ' Gibt True zurück, wenn erfolgreich gespeichert wurde
    Private Function Speichern(stumm As Boolean) As Boolean
        Dim liste As New List(Of String)
        For Each endung In _reihenfolge
            If _boxen(endung).Checked Then liste.Add(endung)
        Next
        liste.AddRange(_unbekannt)      ' manuell eingetragene Typen nicht verlieren
        Dim wert As String = String.Join(";", liste)

        Try
            Using key As RegistryKey = Registry.CurrentUser.CreateSubKey(_schluessel)
                key.SetValue(_aktiverWert, wert, RegistryValueKind.String)
            End Using
        Catch ex As Exception
            MessageBox.Show("Speichern fehlgeschlagen:" & Environment.NewLine & ex.Message,
                            Text, MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return False
        End Try

        _geaendert = False
        If Not stumm Then
            Dim nl As String = Environment.NewLine
            Dim meldung As String = _aktiverWert & " gespeichert (" & liste.Count & " Dateitypen)." & nl & nl &
                                    "Die Änderung wird nach einem Neustart von Outlook wirksam."
            If _unbekannt.Count > 0 Then
                meldung &= nl & nl & "Zusätzlich beibehalten (ohne Checkbox): " & String.Join(";", _unbekannt)
            End If
            MessageBox.Show(meldung, Text, MessageBoxButtons.OK, MessageBoxIcon.Information)
        End If
        Return True
    End Function

    ' Gibt True zurück, wenn weitergemacht werden darf
    Private Function FrageSpeichern() As Boolean
        If Not _geaendert Then Return True
        Select Case MessageBox.Show("Die Änderungen an " & _aktiverWert & " sind noch nicht gespeichert." &
                                    Environment.NewLine & "Jetzt speichern?",
                                    Text, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question)
            Case DialogResult.Yes
                Return Speichern(stumm:=True)
            Case DialogResult.No
                _geaendert = False
                Return True
            Case Else
                Return False
        End Select
    End Function

    Private Sub AktualisiereHinweise()
        _lblModus.Text = If(_aktiverWert = "Level1Remove",
                            "Haken gesetzt = Dateityp wird freigegeben (Level1Remove)",
                            "Haken gesetzt = Dateityp wird gesperrt (Level1Add)")

        Dim hinweise As New List(Of String)
        If LiesPolicy(_aktiverWert) IsNot Nothing Then
            hinweise.Add("Achtung: Für " & _aktiverWert & " ist eine Gruppenrichtlinie gesetzt. Sie hat Vorrang vor dieser Einstellung.")
        End If
        Dim sperre As Object = LiesPolicy("DisallowAttachmentCustomization")
        If TypeOf sperre Is Integer AndAlso CInt(sperre) = 1 Then
            hinweise.Add("Die Gruppenrichtlinie verbietet eigene Anlagen-Einstellungen (DisallowAttachmentCustomization).")
        End If
        _lblPolicy.Text = String.Join(Environment.NewLine, hinweise)
        _lblPolicy.Visible = hinweise.Count > 0
    End Sub

    Private Function LiesPolicy(name As String) As Object
        For Each root As RegistryKey In {Registry.CurrentUser, Registry.LocalMachine}
            Using key As RegistryKey = root.OpenSubKey(_policySchluessel)
                If key IsNot Nothing Then
                    Dim v As Object = key.GetValue(name)
                    If v IsNot Nothing Then Return v
                End If
            End Using
        Next
        Return Nothing
    End Function

    Private Shared Function Zerlege(wert As String) As List(Of String)
        Dim ergebnis As New List(Of String)
        For Each teil In wert.Split(";"c)
            Dim t As String = teil.Trim().TrimStart("."c).ToLowerInvariant()
            If t.Length > 0 AndAlso Not ergebnis.Contains(t) Then ergebnis.Add(t)
        Next
        Return ergebnis
    End Function

End Class
