Attribute VB_Name = "modMain"
Option Explicit
Public ProgTitle As String
Public strPath As String
Public strData As String
Public strPathEmp As String
Public strDataEmp As String
Public db As Database
Public Const Pi = 3.141592

Public Sub Main()
    ProgTitle = "Aparatos a Presión"
    'Hugo
    strPath = "C:\Documents and Settings\Administrador\Software\Recipientes a Presion\"
    strData = "AuditorRecip_SF.mdb"
    strPathEmp = "C:\Documents and Settings\Administrador\Software\Empresas Contactos\"
    strDataEmp = "GestionComercial.mdb"
    Set db = OpenDatabase(strPath & strData)
    frmInicio.Show
End Sub

Public Function StringFecha(lngValor As Long) As String
    Dim strValor As String
    Dim lngLong As Long
    strValor = CStr(lngValor)
    lngLong = Len(strValor)
    Select Case lngLong
        Case 1
            StringFecha = "0" & strValor
        Case 2
            StringFecha = strValor
        Case Else
            MsgBox "Error de Programa", vbExclamation + vbOKOnly, "Función Numerar"
    End Select
End Function


