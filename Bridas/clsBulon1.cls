VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsBulon1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strMat As String
Private strCls As String
Private sngFac As Single
Private lngTen As Long

Public Property Get Norma() As String
    Norma = strNor
End Property

Public Property Let Norma(ByVal strValue As String)
    strNor = strValue
End Property

Public Property Get Denominacion() As String
    Denominacion = strDen
End Property

Public Property Let Denominacion(ByVal strValue As String)
    strDen = strValue
End Property
Public Property Get DiaNom() As Single
    DiaNom = sngDiN
End Property

Public Property Let DiaNom(ByVal sngValue As Single)
    sngDiN = sngValue
End Property

Public Property Get DiaCore() As Single
    DiaCore = sngDiC
End Property

Public Property Let DiaCore(ByVal sngValue As Single)
    sngDiC = sngValue
End Property

Public Property Get HilosxPulg() As Single
    HilosxPulg = sngHil
End Property

Public Property Let HilosxPulg(ByVal sngValue As Single)
    sngHil = sngValue
End Property

Public Property Get RootArea() As Single
    RootArea = sngRot
End Property

Public Property Let RootArea(ByVal sngValue As Single)
    sngRot = sngValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetListNor() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Norma FROM BulonesUNC"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListBN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListBN")
        Else
            Set qdfDummy = .CreateQueryDef("GetListBN", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListNor = rst
End Function

Public Function GetListMat() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT Material From MatBulon"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListMat = rst
End Function


Public Function GetListDen(ByVal strNor As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    If strNor <> "" Then
        strSQL = "PARAMETERS [Nor] String;"
        strSQL = strSQL & "SELECT Denominacion FROM BulonesUNC "
        strSQL = strSQL & "WHERE Norma=[Nor]"
        With db
            For Each qdfDummy In .QueryDefs
                If qdfDummy.Name = "GetDataBD" Then
                    blnQdExst = True
                End If
            Next
            If blnQdExst = True Then
                Set qdfDummy = .QueryDefs("GetDataBD")
            Else
                Set qdfDummy = .CreateQueryDef("GetDataBD", strSQL)
            End If
        End With
        qdfDummy.Parameters("Nor") = strNor
        Set rst = qdfDummy.OpenRecordset()
        Set GetListDen = rst
    End If
End Function

Public Function GetData(ByVal strNor As String, ByVal strDen As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    If strNor <> "" And strDen <> "" Then
        strSQL = "PARAMETERS [Nor] String,[Den] String;"
        strSQL = strSQL & "SELECT * FROM BulonesUNC "
        strSQL = strSQL & "WHERE Norma=[Nor] AND Denominacion=[Den]"
        With db
            For Each qdfDummy In .QueryDefs
                If qdfDummy.Name = "GetDataBU" Then
                    blnQdExst = True
                End If
            Next
            If blnQdExst = True Then
                Set qdfDummy = .QueryDefs("GetDataBU")
            Else
                Set qdfDummy = .CreateQueryDef("GetDataBU", strSQL)
            End If
        End With
        qdfDummy.Parameters("Nor") = strNor
        qdfDummy.Parameters("Den") = strDen
        Set rst = qdfDummy.OpenRecordset()
        Set GetData = rst
    End If
End Function

Public Function GetDataSa(ByVal strAce As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [ACE] String;"
    strSQL = strSQL & "SELECT * FROM MatBulon "
    strSQL = strSQL & "WHERE Material=[ACE]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataSa" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataSa")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataSa", strSQL)
        End If
    End With
    qdfDummy.Parameters("Ace") = strAce
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataSa = rst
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
    If bo <= 6.35 Then
        EffectiveWidth = bo
    Else
        EffectiveWidth = 0.5 * (bo) ^ 0.5
    End If
End Function
