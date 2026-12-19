Option Strict On
Option Explicit On

' Ersetzt die von Visual Studio erzeugte ThisAddIn.vb.
' Einzige Aufgabe: Outlook den eigenen Menüband-Tab (AnhangRibbon) übergeben.
Public Class ThisAddIn

    Private Sub ThisAddIn_Startup() Handles Me.Startup
    End Sub

    Private Sub ThisAddIn_Shutdown() Handles Me.Shutdown
    End Sub

    Protected Overrides Function CreateRibbonExtensibilityObject() As Microsoft.Office.Core.IRibbonExtensibility
        Return New AnhangRibbon()
    End Function

End Class
