VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsHonor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private strID As String
Private dteFecha As Date
Private strItm As String
Private lngAño As Long
Private strEnc As String
Private sngPre As Single
Private sngVol As Single
Private sngSup As Single
Private sngHon As Single

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData, , False)
End Sub

Public Property Get Usuario() As String
    Usuario = strUsu
End Property

Public Property Let Usuario(ByVal strValue As String)
    strUsu = strValue
End Property

Public Property Get Modelo() As String
    Modelo = strMod
End Property

Public Property Let Modelo(ByVal strValue As String)
    strMod = strValue
End Property

Public Property Get ID() As String
    ID = strID
End Property

Public Property Let ID(ByVal strValue As String)
    strID = strValue
End Property

Public Property Get Fecha() As Date
    Fecha = dteFecha
End Property

Public Property Let Fecha(ByVal dteValue As Date)
    dteFecha = dteValue
End Property

Public Property Get Item() As String
    Item = strItm
End Property

Public Property Let Item(ByVal strValue As String)
    strItm = strValue
End Property

Public Property Get Año() As Long
    Año = lngAño
End Property

Public Property Let Año(ByVal lngValue As Long)
    lngAño = lngValue
End Property

Public Property Get Encuadre() As String
    Encuadre = strEnc
End Property

Public Property Let Encuadre(ByVal strValue As String)
    strEnc = strValue
End Property

Public Property Get Presion() As Single
    Presion = sngPre
End Property

Public Property Let Presion(ByVal sngValue As Single)
    sngPre = sngValue
End Property

Public Property Get Volumen() As Single
    Volumen = sngVol
End Property

Public Property Let Volumen(ByVal sngValue As Single)
    sngVol = sngValue
End Property

Public Property Get Superficie() As Single
    Superficie = sngSup
End Property

Public Property Let Superficie(ByVal sngValue As Single)
    sngSup = sngValue
End Property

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
    strSQL = "SELECT * FROM Honorarios"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListHon" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListHon")
        Else
            Set qdfDummy = .CreateQueryDef("GetListHon", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetList = rst
End Function

Public Function GetListTab(strItm As String) As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT * FROM TablaHonor "
    strSQL = strSQL & "WHERE Item=[ITM]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListTH" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListTH")
        Else
            Set qdfDummy = .CreateQueryDef("GetListTH", strSQL)
        End If
    End With
    qdfDummy.Parameters("Itm") = strItm
    Set rst = qdfDummy.OpenRecordset()
    Set GetListTab = rst
End Function

Public Function GetData() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = strSQL & "SELECT * "
    strSQL = strSQL & "FROM Honorarios"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataHon" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataHon")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataHon", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Sub Save(strUsu As String, strMod As String, strID As String, lngAño As Long)
    Dim lngN As Long
    Dim sngCoef As Single
    Dim rst As DAO.Recordset
    Set rst = GetList
    With rst
        If Not .EOF And Not .BOF Then
            lngN = 1
            Do Until .EOF
                lngN = lngN + 1
                .MoveNext
            Loop
        End If
        If lngN > 2 Then
            sngCoef = 1.12 / lngN ^ 0.125
        Else
            sngCoef = 1
        End If
    End With
    Set rst = db.OpenRecordset("Honorarios")
    With rst
        .AddNew
        !Usuario = Usuario
        !Modelo = Modelo
        !ID = ID
        !Volumen = Volumen
        !Presion = Presion
        !Superf = Superficie
        !Año = Año
        !Item = Item
        !Tarea = Encuadre
        !Honor = Honor(Item, Presion, Volumen)
        !N = lngN
        !Coef = sngCoef
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strUsu As String, strMod As String, strID As String, dteFec As Date)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod, strID, dteFec)
    With rst
        If .EOF And .BOF Then
            MsgBox "El registro no existe ", vbInformation
        Else
            .Delete
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Function Honor(strItm As String, sngPre As Single, sngVol As Single) As Single
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [ITM] String;"
    strSQL = strSQL & "SELECT * FROM TablaHonor "
    strSQL = strSQL & "WHERE Item=[ITM]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "Honor" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("Honor")
        Else
            Set qdfDummy = .CreateQueryDef("Honor", strSQL)
        End If
    End With
    qdfDummy.Parameters("Itm") = strItm
    Set rst = qdfDummy.OpenRecordset()
    With rst
        Honor = !K1 + !K2 * (sngPre * sngVol) ^ !Exp
    End With
End Function

Public Sub CleanFile()
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Set rst = db.OpenRecordset("Honorarios")
    With rst
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                .Delete
                .MoveNext
            Loop
        End If
    End With
End Sub

