VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsJunta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strTip As String
Private sngEsp As Single
Private sngFac As Single
Private lngTen As Long

Public Property Get Tipo() As String
    Material = strTip
End Property

Public Property Let Tipo(ByVal strValue As String)
    strTip = strValue
End Property

Public Property Get Espesor() As Single
    Espesor = sngEsp
End Property

Public Property Let Espesor(ByVal sngValue As Single)
    sngEsp = sngValue
End Property

Public Property Get FactorM() As Single
    FactorM = sngFac
End Property

Public Property Let FactorM(ByVal sngValue As Single)
    sngFac = sngValue
End Property

Public Property Get Tension() As Long
    Tension = lngTen
End Property

Public Property Let Tension(ByVal lngValue As Long)
    lngTen = lngValue
End Property
Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetList() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Tipo FROM Juntas"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListJU" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListJU")
        Else
            Set qdfDummy = .CreateQueryDef("GetListJU", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
End Function

Public Function GetListEsp(ByVal strTip As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [TIP] String;"
    strSQL = strSQL & "SELECT EspJta FROM Juntas "
    strSQL = strSQL & "WHERE Tipo=[TIP]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListEJ" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListEJ")
        Else
            Set qdfDummy = .CreateQueryDef("GetListEJ", strSQL)
        End If
    End With
    qdfDummy.Parameters("TIP") = strTip
    Set rst = qdfDummy.OpenRecordset()
    Set GetListEsp = rst
End Function
Public Function GetData(ByVal strTip As String, ByVal sngEsp As Single) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [tip] String,[esp] Single;"
    strSQL = strSQL & "SELECT * FROM Juntas "
    strSQL = strSQL & "WHERE Tipo=[TIP] AND EspJta=[ESP]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataJD" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataJD")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataJD", strSQL)
        End If
    End With
    qdfDummy.Parameters("TIP") = strTip
    qdfDummy.Parameters("ESP") = sngEsp
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Sub Save(strAce As String)
'    Dim rst As Recordset
'    Set rst = GetData(strAce)
'    With rst
'        If .EOF And .BOF Then
'            .AddNew
'            !Acero = Acero
'        Else
'            .Edit
'        End If
'        !Temp100 = Temp100
'        !Temp150 = Temp100
'        !Temp200 = Temp100
'        !Temp250 = Temp100
'        !Temp300 = Temp100
'        !Temp400 = Temp100
'        !Temp500 = Temp100
'        !Temp600 = Temp100
'        !Temp650 = Temp100
'        !Temp700 = Temp100
'        !Temp750 = Temp100
'        !Temp800 = Temp100
'        !Temp850 = Temp100
'        !Temp900 = Temp900
'        .Update
'    End With
'    rst.Close
'    Set rst = Nothing
End Sub

Public Sub Delete(strUsu As String)
'    Dim rst As Recordset
'    Set rst = GetDataUS(strUsu)
'    With rst
'        If .EOF And .BOF Then
'            MsgBox "El registro no existe ", vbInformation
'        Else
'            .Delete
'        End If
'    End With
'    rst.Close
'    Set rst = Nothing
End Sub

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function GetSisDen(ByVal sngEsp As Single) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    If sngEsp <> 0 Then
        strSQL = "PARAMETERS [Esp] Single;"
        strSQL = strSQL & "SELECT * FROM Chapas "
        strSQL = strSQL & "WHERE EspStdmm=[Esp]"
        With db
            For Each qdfDummy In .QueryDefs
                If qdfDummy.Name = "GetDataDS" Then
                    blnQdExst = True
                End If
            Next
            If blnQdExst = True Then
                Set qdfDummy = .QueryDefs("GetDataDS")
            Else
                Set qdfDummy = .CreateQueryDef("GetDataDS", strSQL)
            End If
        End With
        qdfDummy.Parameters("Esp") = sngEsp
        Set rst = qdfDummy.OpenRecordset()
        Set GetSisDen = rst
    End If
End Function

Public Function EffectiveWidth(ByVal strSkt As String, ByVal sngN As Single, ByVal sngW As Single, ByVal sngT As Single, strCol As String) As Single
    Dim bo As Single
    Select Case strSkt
        Case "(1a)"
            bo = sngN / 2
        Case "(1b)"
            bo = sngN / 2
        Case "(1c)"
            If sngW <= sngN Then
                If (sngW + sngT) / 2 > (sngW + sngN) / 4 Then
                    bo = (sngW + sngT) / 2
                Else
                    bo = (sngW + sngN) / 4
                End If
            Else
                MsgBox "W debe ser menor o igual a N", vbExclamation + vbOKOnly, "Advertencia de Valores"
                Exit Function
            End If
        Case "(1d)"
            If sngW <= sngN Then
                If (sngW + sngT) / 2 > (sngW + sngN) / 4 Then
                    bo = (sngW + sngT) / 2
                Else
                    bo = (sngW + sngN) / 4
                End If
            Else
                MsgBox "W debe ser menor o igual a N", vbExclamation + vbOKOnly, "Advertencia de Valores"
                Exit Function
            End If
        Case "(2)"
            If sngW <= sngN / 2 Then
                If strCol = "I" Then
                    bo = (sngW + sngN) / 4
                Else
                    bo = (sngW + 3 * sngN) / 8
                End If
            Else
                MsgBox "W debe ser menor o igual a N/2", vbExclamation + vbOKOnly, "Advertencia de Valores"
                Exit Function
            End If
        Case "(3)"
            If sngW <= sngN / 2 Then
                If strCol = "I" Then
                    bo = sngN / 4
                Else
                    bo = 3 * sngN / 8
                End If
            Else
                MsgBox "W debe ser menor o igual a N/2", vbExclamation + vbOKOnly, "Advertencia de Valores"
                Exit Function
            End If
        Case "(4)"
            If strCol = "I" Then
                bo = 3 * sngN / 8
            Else
                bo = 7 * sngN / 16
            End If
        Case "(5)"
            If strCol = "I" Then
                bo = sngN / 4
            Else
                bo = 3 * sngN / 8
            End If
        Case "(6)"
            bo = sngW / 8
    End Select
    If bo <= 0.25 Then
        EffectiveWidth = bo
    Else
        EffectiveWidth = 0.5 * (bo) ^ 0.5
    End If
End Function
