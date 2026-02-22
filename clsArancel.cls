VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsArancel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strEmp As String
Private strRub As String
Private strCUI As String
Private strCal As String
Private strNum As String
Private strLoc As String
Private strCpos As String
Private strTel As String
Private strMod As String
Private sngVol As Single
Private strID  As String
Private strCod  As String
Private strDes As String
Private sngUnt As Single
Private sngAra As Single

Public Property Get Empresa() As String
    Empresa = strEmp
End Property

Public Property Let Empresa(ByVal strValue As String)
    strEmp = strValue
End Property

Public Property Get Rubro() As String
    Rubro = strRub
End Property

Public Property Let Rubro(ByVal strValue As String)
    strRub = strValue
End Property

Public Property Get CUIT() As String
    CUIT = strCUI
End Property

Public Property Let CUIT(ByVal strValue As String)
    strCUI = strValue
End Property

Public Property Get Calle() As String
    Calle = strCal
End Property

Public Property Let Calle(ByVal strValue As String)
    strCal = strValue
End Property

Public Property Get Numero() As String
    Numero = strNum
End Property

Public Property Let Numero(ByVal strValue As String)
    strNum = strValue
End Property

Public Property Get Localidad() As String
    Localidad = strLoc
End Property

Public Property Let Localidad(ByVal strValue As String)
    strLoc = strValue
End Property

Public Property Get CodPos() As String
    CodPos = strCpos
End Property

Public Property Let CodPos(ByVal strValue As String)
    strCpos = strValue
End Property

Public Property Get Telefono() As String
    Telefono = strTel
End Property

Public Property Let Telefono(ByVal strValue As String)
    strTel = strValue
End Property

Public Property Get Modelo() As String
    Modelo = strMod
End Property

Public Property Let Modelo(ByVal strValue As String)
    strMod = strValue
End Property

Public Property Get Volumen() As Single
    Volumen = sngVol
End Property

Public Property Let Volumen(ByVal sngValue As Single)
    sngVol = sngValue
End Property

Public Property Get ID() As String
    ID = strID
End Property

Public Property Let ID(ByVal strValue As String)
    strID = strValue
End Property

Public Property Get CodAran() As String
    CodAran = strCod
End Property

Public Property Let CodAran(ByVal strValue As String)
    strCod = strValue
End Property

Public Function Codigo(strEnc As String) As String
    Select Case strEnc
        Case "EXT.VIDA UTIL CALDERA DE 1-10 m2 SUPERFICIE."
            Codigo = "1.1.1."
        Case "EXT.VIDA UTIL CALDERA DE 11-100 m2 SUPERFICIE."
            Codigo = "1.1.2."
        Case "EXT.VIDA UTIL CALDERA DE 101-300 m2 SUPERFICIE."
            Codigo = "1.1.3."
        Case "EXT.VIDA UTIL CALDERA DE 301-500 m2 SUPERFICIE."
            Codigo = "1.1.4."
        Case "EXT.VIDA UTIL CALDERA MAY. 500 m2 SUPERFICIE."
            Codigo = "1.1.5."
        Case "EXT.VIDA UTIL APARATO HASTA 500 LTS."
            Codigo = "1.2.1."
        Case "EXT.VIDA UTIL APARATO DE 501-2.000 LTS."
            Codigo = "1.2.2."
        Case "EXT.VIDA UTIL APARATO DE 2.001-10.000 LTS."
            Codigo = "1.2.3."
        Case "EXT.VIDA UTIL APARATO DE 10.001-50.000 LTS."
            Codigo = "1.2.4."
        Case "EXT.VIDA UTIL APARATO MAYOR DE 50.000 LTS."
            Codigo = "1.2.5."
        Case "HABILITACION O INSP. PERIOD. APTO. HASTA 500 LTS."
            Codigo = "1.4.1."
        Case "HABILITACION O INSP. PERIOD. APTO. DE 501-50.000 LTS."
            Codigo = "1.4.2."
        Case "HABILITACION O INSP. PERIOD. APTO. MAYOR 50.000 LTS."
            Codigo = "1.4.3."
        Case "HABILITACION O INSP. PERIOD. CALDERA. HASTA 20 m²."
            Codigo = "1.5.1."
        Case "HABILITACION O INSP. PERIOD. CALDERA. MAYOR 20 m²."
            Codigo = "1.5.2."
    End Select
End Function

Public Function Unitario(strCod As String) As String
    Select Case strCod
        Case "1.1.1"
            Unitario = 0.79
        Case "1.1.2"
            Unitario = 1.18
        Case "1.1.3"
            Unitario = 1.57
        Case "1.1.4"
            Unitario = 631.2
        Case "1.1.5"
            Unitario = 789
        Case "1.2.1."
            Unitario = 15.78
        Case "1.2.2."
            Unitario = 0.032
        Case "1.2.3."
            Unitario = 0.034
        Case "1.2.4."
            Unitario = 345
        Case "1.2.5."
            Unitario = 394.5
        Case "1.4.1."
            Unitario = 7.89
        Case "1.4.2."
            Unitario = 0.016
        Case "1.4.3."
            Unitario = 870
        Case "1.5.1."
            Unitario = 20
        Case "1.5.2."
            Unitario = 1
    End Select
End Function

Public Function Arancel(strCod As String, lngVol) As String
    Select Case strCod
        Case "1.1.1"
            Arancel = 0.79 * lngVol
        Case "1.1.2"
            Arancel = 1.18 * lngVol
        Case "1.1.3"
            Arancel = 1.57 * lngVol
        Case "1.1.4"
            Arancel = 631.2
        Case "1.1.5"
            Arancel = 789
        Case "1.2.1."
            Arancel = 15.78
        Case "1.2.2."
            Arancel = 0.032 * lngVol
        Case "1.2.3."
            Arancel = 0.034 * lngVol
        Case "1.2.4."
            Arancel = 345
        Case "1.2.5."
            Arancel = 394.5
        Case "1.4.1."
            Arancel = 7.89
        Case "1.4.2."
            Arancel = 0.016 * lngVol
        Case "1.4.3."
            Arancel = 870
        Case "1.5.1."
            Arancel = 20
        Case "1.5.2."
            Arancel = 1 * lngVol
    End Select
End Function

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function GetList() As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT * FROM Aranceles"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListAra" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListAra")
        Else
            Set qdfDummy = .CreateQueryDef("GetListAra", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetList = rst
End Function

Public Sub Save()
    Dim rst As DAO.Recordset
    Set rst = db.OpenRecordset("Aranceles")
    With rst
        .AddNew
        !Usuario = Empresa
        !Calle = Calle
        !Numero = Numero
        !CodPos = CodPos
        !Localidad = Localidad
        !Telefono = Telefono
        !CUIT = CUIT
        !Rubro = Rubro
        !Modelo = Modelo
        !Tipo = "2"
        !IDInterno = ID
        !Volumen = Volumen
        !Codigo = CodAran
        !Unitario = Unitario(CodAran)
        !Arancel = Arancel(CodAran, Volumen)
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub CleanFile()
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Set rst = db.OpenRecordset("Aranceles")
    With rst
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                .Delete
                .MoveNext
            Loop
        End If
    End With
End Sub

Public Sub Delone(strID As String)

    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [ID] String;"
    strSQL = strSQL & "SELECT * FROM Aranceles "
    strSQL = strSQL & "WHERE IDInterno=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "Delone" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("Delone")
        Else
            Set qdfDummy = .CreateQueryDef("Delone", strSQL)
        End If
    End With
    qdfDummy.Parameters("ID") = strID
    Set rst = qdfDummy.OpenRecordset()
    With rst
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                .Delete
                .MoveNext
            Loop
        End If
    End With
End Sub
