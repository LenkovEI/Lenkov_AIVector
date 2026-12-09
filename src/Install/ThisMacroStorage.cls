VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisMacroStorage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Public Sub StartInstaller()
    Dim uf As Object
    For Each uf In VBA.UserForms
        If uf.Name = "frmInstaller" Then
            uf.Repaint
            Exit Sub
        End If
    Next uf
    
    frmInstaller.Show vbModeless
End Sub
