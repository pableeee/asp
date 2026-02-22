VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsAparato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private strID As String
Private strSer As String
Private strAño As String
Private strDes As String
Private strTSd As String
Private strMSd As String
Private strRef As String
Private strTAT As String
Private strMat As String
Private strCba As String
Private strTba As String
Private strDba As String
Private strTjt As String
Private strMjt As String
Private strCon As String
Private strTcx As String
Private strMcx As String
Private strMecx As String
Private strDmn As String
Private strRmn As String
Private strDtr As String
Private strTtr As String
Private strRtr As String
Private strCnv As String
Private strTnv As String
Private strTpr As String
Private strCpr As String
Private strCnpr As String
Private strTVS As String
Private strCVS As String
Private strDVS As String
Private strTall As String
Private strTpg As String
Private strCpg As String
Private strDpg As String
Private strTay As String
Private strDay As String
Private strTas As String
Private strMas As String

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

Public Property Get NoSerie() As String
    NoSerie = strSer
End Property

Public Property Let NoSerie(ByVal strValue As String)
    strSer = strValue
End Property

Public Property Get AñoFab() As String
    AñoFab = strAño
End Property

Public Property Let AñoFab(ByVal strValue As String)
    strAño = strValue
End Property

Public Property Get Descrip() As String
    Descrip = strDes
End Property

Public Property Let Descrip(ByVal strValue As String)
    strDes = strValue
End Property

Public Property Get TipoSold() As String
    TipoSold = strTSd
End Property

Public Property Let TipoSold(ByVal strValue As String)
    strTSd = strValue
End Property

Public Property Get MetSold() As String
    MetSold = strMSd
End Property

Public Property Let MetSold(ByVal strValue As String)
    strMSd = strValue
End Property

Public Property Get Refuerz() As String
    Refuerz = strRef
End Property

Public Property Let Refuerz(ByVal strValue As String)
    strRef = strValue
End Property

Public Property Get TipoAlivTens() As String
    TipoAlivTens = strTAT
End Property

Public Property Let TipoAlivTens(ByVal strValue As String)
    strTAT = strValue
End Property

Public Property Get MetAlivTens() As String
    MetAlivTens = strMat
End Property

Public Property Let MetAlivTens(ByVal strValue As String)
    strMat = strValue
End Property

Public Property Get CanBocAcc() As String
    CanBocAcc = strCba
End Property

Public Property Let CanBocAcc(ByVal strValue As String)
    strCba = strValue
End Property

Public Property Get TipoBocAcc() As String
    TipoBocAcc = strTba
End Property

Public Property Let TipoBocAcc(ByVal strValue As String)
    strTba = strValue
End Property

Public Property Get DimBocAcc() As String
    DimBocAcc = strDba
End Property

Public Property Let DimBocAcc(ByVal strValue As String)
    strDba = strValue
End Property

Public Property Get TipoJta() As String
    TipoJta = strTjt
End Property

Public Property Let TipoJta(ByVal strValue As String)
    strTjt = strValue
End Property

Public Property Get MatJta() As String
    MatJta = strMjt
End Property

Public Property Let MatJta(ByVal strValue As String)
    strMjt = strValue
End Property

Public Property Get Conex() As String
    Conex = strCon
End Property

Public Property Let Conex(ByVal strValue As String)
    strCon = strValue
End Property

Public Property Get TipoConex() As String
    TipoConex = strTcx
End Property

Public Property Let TipoConex(ByVal strValue As String)
    strTcx = strValue
End Property
Public Property Get MatConex() As String
    MatConex = strMcx
End Property

Public Property Let MatConex(ByVal strValue As String)
    strMcx = strValue
End Property

Public Property Get MedConex() As String
    MedConex = strMecx
End Property

Public Property Let MedConex(ByVal strValue As String)
    strMecx = strValue
End Property

Public Property Get DiaMan() As String
    DiaMan = strDmn
End Property

Public Property Let DiaMan(ByVal strValue As String)
    strDmn = strValue
End Property

Public Property Get RangMan() As String
    RangMan = strRmn
End Property

Public Property Let RangMan(ByVal strValue As String)
    strRmn = strValue
End Property

Public Property Get DiaTerm() As String
    DiaTerm = strDtr
End Property

Public Property Let DiaTerm(ByVal strValue As String)
    strDtr = strValue
End Property

Public Property Get TipoTerm() As String
    TipoTerm = strTtr
End Property

Public Property Let TipoTerm(ByVal strValue As String)
    strTtr = strValue
End Property

Public Property Get RangTerm() As String
    RangTerm = strRtr
End Property

Public Property Let RangTerm(ByVal strValue As String)
    strRtr = strValue
End Property

Public Property Get CanNiv() As String
    CanNiv = strCnv
End Property

Public Property Let CanNiv(ByVal strValue As String)
    strCnv = strValue
End Property

Public Property Get TipoNiv() As String
    TipoNiv = strTnv
End Property

Public Property Let TipoNiv(ByVal strValue As String)
    strTnv = strValue
End Property

Public Property Get TipoPres() As String
    TipoPres = strTpr
End Property

Public Property Let TipoPres(ByVal strValue As String)
    strTpr = strValue
End Property

Public Property Get CalibPres() As String
    CalibPres = strCpr
End Property

Public Property Let CalibPres(ByVal strValue As String)
    strCpr = strValue
End Property

Public Property Get CanPres() As String
    CanPres = strCnpr
End Property

Public Property Let CanPres(ByVal strValue As String)
    strCnpr = strValue
End Property

Public Property Get TipoVS() As String
    TipoVS = strTVS
End Property

Public Property Let TipoVS(ByVal strValue As String)
    strTVS = strValue
End Property

Public Property Get CanVS() As String
    CanVS = strCVS
End Property

Public Property Let CanVS(ByVal strValue As String)
    strCVS = strValue
End Property

Public Property Get DiaVS() As String
    DiaVS = strDVS
End Property

Public Property Let DiaVS(ByVal strValue As String)
    strDVS = strValue
End Property

Public Property Get TallerVS() As String
    TallerVS = strTall
End Property

Public Property Let TallerVS(ByVal strValue As String)
    strTall = strValue
End Property

Public Property Get TipPurg() As String
    TipPurg = strTpg
End Property

Public Property Let TipPurg(ByVal strValue As String)
    strTpg = strValue
End Property

Public Property Get CanPurg() As String
    CanPurg = strCpg
End Property

Public Property Let CanPurg(ByVal strValue As String)
    strCpg = strValue
End Property

Public Property Get DiaPurg() As String
    DiaPurg = strDpg
End Property

Public Property Let DiaPurg(ByVal strValue As String)
    strDpg = strValue
End Property

Public Property Get TipoAis() As String
    TipoAis = strTas
End Property

Public Property Let TipoAis(ByVal strValue As String)
    strTas = strValue
End Property

Public Property Get MatAis() As String
    MatAis = strMas
End Property

Public Property Let MatAis(ByVal strValue As String)
    strMas = strValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function GetListMod(str As String) As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String;"
    strSQL = strSQL & "SELECT Modelo FROM Modelos "
    strSQL = strSQL & "WHERE Usuario=[Usu]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMod" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMod")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMod", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = str
    Set rst = qdfDummy.OpenRecordset()
    Set GetListMod = rst
End Function

Public Function GetListID(strUsu As String, strMod As String) As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String,[Mod] String;"
    strSQL = strSQL & "SELECT IDInterno FROM Aparatos "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListID" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListID")
        Else
            Set qdfDummy = .CreateQueryDef("GetListID", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Set GetListID = rst
End Function

Public Function GetListSerie() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT NoSerie From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListSerie = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListAño() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT AñoFab From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListAño = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTSOL() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoSold From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTSOL = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListMSOL() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT MetSold From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListMSOL = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListRef() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT Refuerz From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListRef = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListTAT() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoAlivTens From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTAT = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListMAT() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT MetAlivTens From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListMAT = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListCBA() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT CanBocAcc From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListCBA = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListTBA() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoBocAcc From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTBA = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListDBA() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT DimBocAcc From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListDBA = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListTJTA() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoJta From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTJTA = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListMJTA() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT MatJta From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListMJTA = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListCOX() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT Conex From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListCOX = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListTCX() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoConex From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTCX = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListMCX() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT MatConex From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListMCX = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListMDCX() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT MedConex From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListMDCX = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListDMN() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT DiaMan From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListDMN = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListRMN() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT RangMan From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListRMN = rst
    Debug.Print rst.RecordCount
End Function
 
'******
Public Function GetListDTR() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT DiaTerm From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListDTR = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListTTR() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoTerm From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTTR = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListRTR() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT RangTerm From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListRTR = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListCNI() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT CanNiv From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListCNI = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetListTNI() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoNiv From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTNI = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTPR() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoPres From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTPR = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListCPR() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT CalibPres From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListCPR = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListCNPR() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT CanPres From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListCNPR = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTVS() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoVS From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTVS = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListCVS() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT CanVS From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListCVS = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListDVS() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT DiaVS From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListDVS = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTall() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TallerVS From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTall = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTPG() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipPurg From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTPG = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListCPG() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT CanPurg From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListCPG = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListDPG() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT DiaPurg From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListDPG = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTAI() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TipoAis From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTAI = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListMAI() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT MatAis From Aparatos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListMAI = rst
    Debug.Print rst.RecordCount
End Function
 
Public Function GetData(strUsu As String, strMod As String, strID As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [USU] String,[MOD] String,[ID] String;"
    strSQL = strSQL & "SELECT * FROM Aparatos "
    strSQL = strSQL & "WHERE Usuario=[USU] AND Modelo=[MOD] AND IDInterno=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAP" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAP")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAP", strSQL)
        End If
    End With
    qdfDummy.Parameters("USU") = strUsu
    qdfDummy.Parameters("MOD") = strMod
    qdfDummy.Parameters("ID") = strID
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetData = rst
End Function

Public Sub Save(strUsu As String, strMod As String, strID As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod, strID)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !Usuario = Usuario
            !Modelo = Modelo
            !IDInterno = ID
        Else
            .Edit
        End If
        !NoSerie = NoSerie
        !AñoFab = AñoFab
        !Descrip = Descrip
        !TipoSold = TipoSold
        !MetSold = MetSold
        !Refuerz = Refuerz
        !TipoAlivTens = TipoAlivTens
        !MetAlivTens = MetAlivTens
        !CanBocAcc = CanBocAcc
        !TipoBocAcc = TipoBocAcc
        !DimBocAcc = DimBocAcc
        !TipoJta = TipoJta
        !MatJta = MatJta
        !Conex = Conex
        !TipoConex = TipoConex
        !MatConex = MatConex
        !MedConex = MedConex
        !DiaMan = DiaMan
        !RangMan = RangMan
        !DiaTerm = DiaTerm
        !TipoTerm = TipoTerm
        !RangTerm = RangTerm
        !CanNiv = CanNiv
        !TipoNiv = TipoNiv
        !TipoPres = TipoPres
        !CalibPres = CalibPres
        !CanPres = CanPres
        !TipoVS = TipoVS
        !CanVS = CanVS
        !DiaVS = DiaVS
        !TallerVS = TallerVS
        !CanPurg = CanPurg
        !TipPurg = TipPurg
        !DiaPurg = DiaPurg
        !TipoAis = TipoAis
        !MatAis = MatAis
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strNro As String)
'    Dim rstModelo As Recordset
'    Set rstModelo = GetDataME(strUsu, strMod, strID)
'    With rstModelo
'        If .EOF And .BOF Then
'            MsgBox "El registro no existe ", vbInformation
'        Else
'            .Delete
'        End If
'    End With
'    rstModelo.Close
'    Set rstModelo = Nothing
End Sub

