VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsCaldera"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private strSerie As String
Private strTip As String
Private strFab As String
Private strRev As String
Private dteFec As Date
Private sngPre As Single
Private lngTem As Long
Private sngSup As Single
Private strCod As String
Private strSer As String
Private sngCap As Single
Private sngVol As Single
Private sngDes As Single
Private sngPes As Single
Private strMat As String
Private strCon As String
Private strDiS As String
Private strTipAp As String
Private strDimAp As String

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

Public Property Get Tipo() As String
    Tipo = strTip
End Property

Public Property Let Tipo(ByVal strValue As String)
    strTip = strValue
End Property

Public Property Get Fabricante() As String
    Fabricante = strFab
End Property

Public Property Let Fabricante(ByVal strValue As String)
    strFab = strValue
End Property

Public Property Get Serie() As String
    Serie = strSerie
End Property

Public Property Let Serie(ByVal strValue As String)
    strSerie = strValue
End Property

Public Property Get PresionMaxAdm() As Single
    PresionMaxAdm = sngPre
End Property

Public Property Let PresionMaxAdm(ByVal sngValue As Single)
    sngPre = sngValue
End Property

Public Property Get TempMaxAdm() As Long
    TempMaxAdm = lngTem
End Property

Public Property Let TempMaxAdm(ByVal lngValue As Long)
    lngTem = lngValue
End Property

Public Property Get Superficie() As Single
    Superficie = sngSup
End Property

Public Property Let Superficie(ByVal sngValue As Single)
    sngSup = sngValue
End Property

Public Property Get Codigo() As String
    Codigo = strCod
End Property

Public Property Let Codigo(ByVal strValue As String)
    strCod = strValue
End Property

Public Property Get Servicio() As String
    Servicio = strSer
End Property

Public Property Let Servicio(ByVal strValue As String)
    strSer = strValue
End Property

Public Property Get Desarrollo() As Single
    Desarrollo = sngDes
End Property

Public Property Let Desarrollo(ByVal sngValue As Single)
    sngDes = sngValue
End Property

Public Property Get Capacidad() As Single
    Capacidad = sngVol
End Property

Public Property Let Capacidad(ByVal sngValue As Single)
    sngVol = sngValue
End Property

Public Property Get CapacNom() As Single
    CapacNom = sngCap
End Property

Public Property Let CapacNom(ByVal sngValue As Single)
    sngCap = sngValue
End Property
Public Property Get Peso() As Single
    Peso = sngPes
End Property

Public Property Let Peso(ByVal sngValue As Single)
    sngPes = sngValue
End Property

Public Property Get Material() As String
    Material = strMat
End Property

Public Property Let Material(ByVal strValue As String)
    strMat = strValue
End Property

Public Property Get Config() As String
    Config = strCon
End Property

Public Property Let Config(ByVal strValue As String)
    strCon = strValue
End Property

Public Property Get Dispos() As String
    Dispos = strDiS
End Property

Public Property Let Dispos(ByVal strValue As String)
    strDiS = strValue
End Property

Public Property Get TipoAp() As String
    TipoAp = strTipAp
End Property

Public Property Let TipoAp(ByVal strValue As String)
    strTipAp = strValue
End Property

Public Property Get DimAp() As String
    DimAp = strDimAp
End Property

Public Property Let DimAp(ByVal strValue As String)
    strDimAp = strValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetList(strUsu As String) As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String;"
    strSQL = strSQL & "SELECT Modelo FROM Calderas "
    strSQL = strSQL & "WHERE Usuario=[Usu]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListModCald" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListModCald")
        Else
            Set qdfDummy = .CreateQueryDef("GetListModCald", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListMC(strUsu As String, strConfig As String) As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [USU] String,[CON] String;"
    strSQL = strSQL & "SELECT Modelo FROM Modelos "
    strSQL = strSQL & "WHERE Usuario=[USU] AND Config=[CON]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMMC" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMMC")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMMC", strSQL)
        End If
    End With
    qdfDummy.Parameters("USU") = strUsu
    qdfDummy.Parameters("CON") = strConfig
    Set GetListMC = qdfDummy.OpenRecordset()
End Function

Public Function GetListFab() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT Fabricante From Calderas"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListFab = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListSerie() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT Serie From Calderas"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListSerie = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListVersion() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT Codigo From Calderas"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListVersion = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTipoAp() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoAp From Calderas"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTipoAp = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListDimAp() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT DimAp From Calderas"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListDimAp = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetData(strUsu As String, strMod As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String, [Mod] String;"
    strSQL = strSQL & "SELECT * FROM Calderas "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataMOCALD" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataMOCALD")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataMOCALD", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Sub Save(strUsu As String, strMod As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !Usuario = Usuario
            !Modelo = Modelo
        Else
            .Edit
        End If
        !Tipo = Tipo
        !Fabricante = Fabricante
        !Serie = Serie
        !PresionMaxAdm = PresionMaxAdm
        !TempMaxAdm = TempMaxAdm
        !Superficie = Superficie
        !Codigo = Codigo
        !CapacNom = CapacNom
        !Capacidad = Capacidad
        !Desarrollo = Desarrollo
        !Peso = Peso
        !Material = Material
        !Config = Config
        !Dispos = Dispos
        !TipoAp = TipoAp
        !DimAp = DimAp
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strUsu As String, strMod As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod)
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

Public Function CleanFile() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT * FROM Calderas1"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetPrintMO" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetPrintMO")
        Else
            Set qdfDummy = .CreateQueryDef("GetPrintMO", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    With rst
        Do Until .EOF
            .Delete
            .MoveNext
        Loop
    End With
    Set CleanFile = rst
End Function

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub


