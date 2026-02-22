VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsBrida1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private strBri As String
Private strTiB As String
Private strSkt As String
Private strFun As String
Private sngP As Single
Private lngTem As Long
Private sngA As Single
Private sngB As Single
Private sngC As Single
Private sngG As Single
Private snggo As Single
Private sngg1 As Single
Private sngh As Single
Private sngcf As Single
Private strMaF As String
Private lngSf As Long
Private strMan As String
Private lngSn As Long
Private strMaB As String
Private lngSba As Long
Private lngSbd As Long
Private strMaJ As String
Private strCls As String
Private sngM As Single
Private lngyo As Long
Private strCol As String
Private strFsk As String
Private sngN As Single
Private sngWo As Single
Private sngTn As Single
Private sngbo As Single
Private sngb1 As Single
Private lngWm1 As Long
Private lngWm2 As Long
Private lngW As Long
Private sngAm1 As Single
Private sngAm2 As Single
Private sngAm As Single
Private strNoB As String
Private strMed As String
Private sngAbu As Single
Private lngNb As Long
Private lngHDo As Long
Private lngHGo As Long
Private lngHTo As Long
Private snghD As Single
Private snghG As Single
Private snghT As Single
Private sngMo1 As Single
Private sngMo2 As Single
Private sngMo As Single
Private sngho As Single
Private sngf As Single
Private snge As Single
Private sngFL As Single
Private sngVL As Single
Private sngd As Single
Private sngtmin As Single
Private sngtnom As Single
Private sngtc As Single
Private sngL As Single
Private lngSH As Long
Private lngSR As Long
Private lngST As Long
Private lngST2 As Long
Private Const Pi = 3.141592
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

Public Property Get BridaNro() As String
    BridaNro = strBri
End Property

Public Property Let BridaNro(ByVal strValue As String)
    strBri = strValue
End Property

Public Property Get TipoBrida() As String
    TipoBrida = strTiB
End Property

Public Property Let TipoBrida(ByVal strValue As String)
    strTiB = strValue
End Property

Public Property Get Sketch() As String
    Sketch = strSkt
End Property

Public Property Let Sketch(ByVal strValue As String)
    strSkt = strValue
End Property

Public Property Get Funcion() As String
    Funcion = strFun
End Property

Public Property Let Funcion(ByVal strValue As String)
    strFun = strValue
End Property

Public Property Get P() As Single
    P = sngP
End Property

Public Property Let P(ByVal sngValue As Single)
    sngP = sngValue
End Property

Public Property Get Temp() As Long
    Temp = lngTem
End Property

Public Property Let Temp(ByVal lngValue As Long)
    lngTem = lngValue
End Property

Public Property Get A() As Single
    A = sngA
End Property

Public Property Let A(ByVal sngValue As Single)
    sngA = sngValue
End Property

Public Property Get B() As Single
    B = sngB
End Property

Public Property Let B(ByVal sngValue As Single)
    sngB = sngValue
End Property

Public Property Get C() As Single
    C = sngC
End Property

Public Property Let C(ByVal sngValue As Single)
    sngC = sngValue
End Property

Public Property Get G() As Single
    G = sngG
End Property

Public Property Let G(ByVal sngValue As Single)
    sngG = sngValue
End Property

Public Property Get go() As Single
    go = snggo
End Property

Public Property Let go(ByVal sngValue As Single)
    snggo = sngValue
End Property

Public Property Get g1() As Single
    g1 = sngg1
End Property

Public Property Let g1(ByVal sngValue As Single)
    sngg1 = sngValue
End Property

Public Property Get h() As Single
    h = sngh
End Property

Public Property Let h(ByVal sngValue As Single)
    sngh = sngValue
End Property

Public Property Get cf() As Single
    cf = sngcf
End Property

Public Property Let cf(ByVal sngValue As Single)
    sngcf = sngValue
End Property

Public Property Get MaterBrida() As String
    MaterBrida = strMaF
End Property

Public Property Let MaterBrida(ByVal strValue As String)
    strMaF = strValue
End Property

Public Property Get Sf() As Long
    Sf = lngSf
End Property

Public Property Let Sf(ByVal lngValue As Long)
    lngSf = lngValue
End Property

Public Property Get MaterCuello() As String
    MaterCuello = strMan
End Property

Public Property Let MaterCuello(ByVal strValue As String)
    strMan = strValue
End Property

Public Property Get Sn() As Long
    Sn = lngSn
End Property

Public Property Let Sn(ByVal lngValue As Long)
    lngSn = lngValue
End Property

Public Property Get MaterBulon() As String
    MaterBulon = strMaB
End Property

Public Property Let MaterBulon(ByVal strValue As String)
    strMaB = strValue
End Property

Public Property Get Sba() As Long
    Sba = lngSba
End Property

Public Property Let Sba(ByVal lngValue As Long)
    lngSba = lngValue
End Property

Public Property Get Sbd() As Long
    Sbd = lngSbd
End Property

Public Property Let Sbd(ByVal lngValue As Long)
    lngSbd = lngValue
End Property

Public Property Get MaterJta() As String
    MaterJta = strMaJ
End Property

Public Property Let MaterJta(ByVal strValue As String)
    strMaJ = strValue
End Property

Public Property Get ClaseJta() As String
    ClaseJta = strCls
End Property

Public Property Let ClaseJta(ByVal strValue As String)
    strCls = strValue
End Property

Public Property Get FacingSketch() As String
    FacingSketch = strFsk
End Property

Public Property Let FacingSketch(ByVal strValue As String)
    strFsk = strValue
End Property

Public Property Get m() As Single
    m = sngM
End Property

Public Property Let m(ByVal sngValue As Single)
    sngM = sngValue
End Property

Public Property Get yo() As Long
    yo = lngyo
End Property

Public Property Let yo(ByVal lngValue As Long)
    lngyo = lngValue
End Property

Public Property Get Columna() As String
    Columna = strCol
End Property

Public Property Let Columna(ByVal strValue As String)
    strCol = strValue
End Property

Public Property Get N() As Single
    N = sngN
End Property

Public Property Let N(ByVal sngValue As Single)
    sngN = sngValue
End Property

Public Property Get Wo() As Single
    Wo = sngWo
End Property

Public Property Let Wo(ByVal sngValue As Single)
    sngWo = sngValue
End Property

Public Property Get Tn() As Single
    Tn = sngTn
End Property

Public Property Let Tn(ByVal sngValue As Single)
    sngTn = sngValue
End Property

Public Property Get bo() As Single
    bo = sngbo
End Property

Public Property Let bo(ByVal sngValue As Single)
    sngbo = sngValue
End Property

Public Property Get b1() As Single
    b1 = sngb1
End Property

Public Property Let b1(ByVal sngValue As Single)
    sngb1 = sngValue
End Property

Public Property Get Wm1() As Long
    Wm1 = lngWm1
End Property

Public Property Let Wm1(ByVal lngValue As Long)
    lngWm1 = lngValue
End Property

Public Property Get Wm2() As Long
    Wm2 = lngWm2
End Property

Public Property Let Wm2(ByVal lngValue As Long)
    lngWm2 = lngValue
End Property

Public Property Get W() As Long
    W = lngW
End Property

Public Property Let W(ByVal lngValue As Long)
    lngW = lngValue
End Property

Public Property Get Am1() As Single
    Am1 = sngAm1
End Property

Public Property Let Am1(ByVal sngValue As Single)
    sngAm1 = sngValue
End Property

Public Property Get Am2() As Single
    Am2 = sngAm2
End Property

Public Property Let Am2(ByVal sngValue As Single)
    sngAm2 = sngValue
End Property

Public Property Get Am() As Single
    Am = sngAm
End Property

Public Property Let Am(ByVal sngValue As Single)
    sngAm = sngValue
End Property


Public Property Get NormaBulon() As String
    NormaBulon = strNoB
End Property

Public Property Let NormaBulon(ByVal strValue As String)
    strNoB = strValue
End Property

Public Property Get Medida() As String
    Medida = strMed
End Property

Public Property Let Medida(ByVal strValue As String)
    strMed = strValue
End Property

Public Property Get Abu() As Single
    Abu = sngAbu
End Property

Public Property Let Abu(ByVal sngValue As Single)
    sngAbu = sngValue
End Property

Public Property Get Nb() As Long
    Nb = lngNb
End Property

Public Property Let Nb(ByVal lngValue As Long)
    lngNb = lngValue
End Property

Public Property Get HDo() As Long
    HDo = lngHDo
End Property

Public Property Let HDo(ByVal lngValue As Long)
    lngHDo = lngValue
End Property

Public Property Get HGo() As Long
    HGo = lngHGo
End Property

Public Property Let HGo(ByVal lngValue As Long)
    lngHGo = lngValue
End Property

Public Property Get HTo() As Long
    HTo = lngHTo
End Property

Public Property Let HTo(ByVal lngValue As Long)
    lngHTo = lngValue
End Property

Public Property Get hD() As Single
    hD = snghD
End Property

Public Property Let hD(ByVal sngValue As Single)
    snghD = sngValue
End Property

Public Property Get hG() As Single
    hG = snghG
End Property

Public Property Let hG(ByVal sngValue As Single)
    snghG = sngValue
End Property

Public Property Get hT() As Single
    hT = snghT
End Property

Public Property Let hT(ByVal sngValue As Single)
    snghT = sngValue
End Property

Public Property Get Mo1() As Single
    Mo1 = sngMo1
End Property

Public Property Let Mo1(ByVal sngValue As Single)
    sngMo1 = sngValue
End Property

Public Property Get Mo2() As Single
    Mo2 = sngMo2
End Property

Public Property Let Mo2(ByVal sngValue As Single)
    sngMo2 = sngValue
End Property

Public Property Get Mo() As Single
    Mo = sngMo
End Property

Public Property Let Mo(ByVal sngValue As Single)
    sngMo = sngValue
End Property

Public Property Get ho() As Single
    ho = sngho
End Property

Public Property Let ho(ByVal sngValue As Single)
    sngho = sngValue
End Property

Public Property Get tmin() As Single
    tmin = sngtmin
End Property

Public Property Let tmin(ByVal sngValue As Single)
    sngtmin = sngValue
End Property

Public Property Get tc() As Single
    tc = sngtc
End Property

Public Property Let tc(ByVal sngValue As Single)
    sngtc = sngValue
End Property
Public Property Get SH() As Long
    SH = lngSH
End Property

Public Property Let SH(ByVal lngValue As Long)
    lngSH = lngValue
End Property

Public Property Get SR() As Long
    SR = lngSR
End Property

Public Property Let SR(ByVal lngValue As Long)
    lngSR = lngValue
End Property

Public Property Get ST() As Long
    ST = lngST
End Property

Public Property Let ST(ByVal lngValue As Long)
    lngST = lngValue
End Property

Public Property Get tnom() As Single
    tnom = sngtnom
End Property

Public Property Let tnom(ByVal sngValue As Single)
    sngtnom = sngValue
End Property

Public Property Get f() As Single
    f = sngf
End Property

Public Property Let f(ByVal sngValue As Single)
    sngf = sngValue
End Property

Public Property Get e() As Single
    e = snge
End Property

Public Property Let e(ByVal sngValue As Single)
    snge = sngValue
End Property
Public Property Get d() As Single
    d = sngd
End Property

Public Property Let d(ByVal sngValue As Single)
    sngd = sngValue
End Property

Public Property Get FL() As Single
    FL = sngFL
End Property

Public Property Let FL(ByVal sngValue As Single)
    sngFL = sngValue
End Property

Public Property Get VL() As Single
    VL = sngVL
End Property

Public Property Let VL(ByVal sngValue As Single)
    sngVL = sngValue
End Property

Public Property Get L() As Single
    L = sngL
End Property

Public Property Let L(ByVal sngValue As Single)
    sngL = sngValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetList(ByVal strUsu As String, ByVal strMod As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String,[Mod] String;"
    strSQL = strSQL & "SELECT BridaNro FROM Bridas "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListBR" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListBR")
        Else
            Set qdfDummy = .CreateQueryDef("GetListBR", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetList = rst
End Function

Public Function GetListFun(strUsu As String, strMod As String, strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [USU] String,[MOD] String,[NRO] String;"
    strSQL = strSQL & "SELECT Funcion FROM Bridas "
    strSQL = strSQL & "WHERE Usuario=[USU] AND Modelo=[MOD] AND BridaNro=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListFun" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListFun")
        Else
            Set qdfDummy = .CreateQueryDef("GetListFun", strSQL)
        End If
    End With
    qdfDummy.Parameters("USU") = strUsu
    qdfDummy.Parameters("MOD") = strMod
    qdfDummy.Parameters("NRO") = strNro
    Set GetListFun = qdfDummy.OpenRecordset()
End Function

Public Function GetData(ByVal strUsu As String, ByVal strMod As String, ByVal strBri As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String,[Mod] String,[Bri] String;"
    strSQL = strSQL & "SELECT * FROM Bridas "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND BridaNro=[Bri]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataBR" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataBR")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataBR", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    qdfDummy.Parameters("Bri") = strBri
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Function CleanFile() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT * FROM Bridas1"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetPrintBR" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetPrintBR")
        Else
            Set qdfDummy = .CreateQueryDef("GetPrintBR", strSQL)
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

Public Sub Save(strUsu As String, strMod As String, strBri As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod, strBri)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !Usuario = Usuario
            !Modelo = Modelo
            !BridaNro = BridaNro
        Else
            .Edit
        End If
        !TipoBrida = TipoBrida
        !Sketch = Sketch
        !LOI = LOIº(Sketch)
        !Funcion = Funcion
        !P = P
        !Temp = Temp
        !A = A
        !B = B
        !C = C
        !G = G
        !go = go
        !g1 = g1
        !h = h
        !cf = cf
        !MaterBrida = MaterBrida
        !Sf = Sf
        !MaterCuello = MaterCuello
        !Sn = Sn
        !MaterBulon = MaterBulon
        !Sba = Sba
        !Sbd = Sbd
        !MaterJta = MaterJta
        !ClaseJta = ClaseJta
        !FacingSketch = FacingSketch
        !m = m
        !yo = yo
        !Columna = Columna
        !N = N
        !Wo = Wo
        !Tn = Tn
        !bo = bo
        !b1 = b1
        !Wm1 = Wm1
        !Wm2 = Wm2
        !W = W
        !Am1 = Am1
        !Am2 = Am2
        !Am = Am
        !NormaBulon = NormaBulon
        !Medida = Medida
        !Abu = Abu
        !Nb = Nb
        !HDo = HDo
        !HGo = HGo
        !HTo = HTo
        !hD = hD
        !hG = hG
        !hT = hT
        !Mo1 = Mo1
        !Mo2 = Mo2
        !Mo = Mo
        !ho = (B * go) ^ (0.5)
        !f = f
        !e = e
        !FL_F = FL
        !VL_V = VL
        !d = d
        !T = Tº(A / B)
        !Y = Yº(A / B)
        !Z = Zº(A / B)
        !U = Uº(A / B)
        !tmin = tmin
        !tnom = tnom
        !tc = tc
        !L = L
        !SH = SH
        !SR = SR
        !ST = ST
'        !ST2 = ST2
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Imprimir(strUsu As String, strMod As String, lngBri As Long)
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst1 = GetData(strUsu, strMod, lngBri)
    Set rst2 = CleanFile
    With rst2
'        If .EOF And .BOF Then
            .AddNew
            !Usuario = rst1!Usuario
            !Modelo = rst1!Modelo
            !BridaNro = rst1!BridaNro
            !TipoBrida = rst1!TipoBrida
            !Sketch = rst1!Sketch
            !LOI = rst1!LOI
            !Funcion = rst1!Funcion
            !Plano = rst1!Plano
            !Revision = rst1!Revision
            !Fecha = rst1!Fecha
            !P = rst1!P
            !Temp = rst1!Temp
            !A = rst1!A
            !B = rst1!B
            !C = rst1!C
            !G = rst1!G
            !go = rst1!go
            !g1 = rst1!g1
            !h = rst1!h
            !cf = rst1!cf
            !MaterBrida = rst1!MaterBrida
            !Sfa = rst1!Sfa
            !Sfd = rst1!Sfd
            !MaterCuello = rst1!MaterCuello
            !Sna = rst1!Sna
            !Snd = rst1!Snd
            !MaterBulon = rst1!MaterBulon
            !Sba = rst1!Sba
            !Sbd = rst1!Sbd
            !MaterJta = rst1!MaterJta
            !ClaseJta = rst1!ClaseJta
            !FacingSketch = rst1!FacingSketch
            !m = rst1!m
            !yo = rst1!yo
            !Columna = rst1!Columna
            !N = rst1!N
            !Wo = rst1!Wo
            !Tn = rst1!Tn
            !bo = rst1!bo
            !b1 = rst1!b1
            !Wm1 = rst1!Wm1
            !Wm2 = rst1!Wm2
            !W = rst1!W
            !Am1 = rst1!Am1
            !Am2 = rst1!Am2
            If rst1!Am1 > rst1!Am2 Then
                !Am = rst1!Am1
            Else
                !Am = rst1!Am2
            End If
            !NormaBulon = rst1!NormaBulon
            !Medida = rst1!Medida
            !Abu = rst1!Abu
            !Nb = rst1!Nb
            !Ad = rst1!Nb * rst1!Abu
            !HDo = rst1!HDo
            !HGo = rst1!HGo
            !HTo = rst1!HTo
            !hD = rst1!hD
            !hG = rst1!hG
            !hT = rst1!hT
            !MD = rst1!HDo * rst1!hD
            !MG = rst1!HGo * rst1!hG
            !MT = rst1!HTo * rst1!hT
            !Mo1 = rst1!Mo1
            !Mo2 = rst1!Mo2
            !Mo = rst1!Mo
            !ho = rst1!ho
            !f = rst1!f
            !e = rst1!e
            !FL_F = rst1!FL_F
            !VL_V = rst1!VL_V
            !d = rst1!d
            !T = rst1!T
            !Y = rst1!Y
            !Z = rst1!Z
            !U = rst1!U
            !tc = rst1!tc
            !tnom = rst1!tnom
            !tmr = rst1!tc + rst1!cf
            !L = rst1!L
            !SH = rst1!SH
            !SR = rst1!SR
            !ST = rst1!ST
    '        !ST2 = rst1!ST2
            .Update
'        Else
'            MsgBox "No debería aparecer este cartel"
'        End If
    End With
    rst1.Close
    Set rst1 = Nothing
    rst2.Close
    Set rst2 = Nothing
End Sub

Public Sub Delete(strUsu As String, strMod As String)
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

Private Function C36º(ByVal go As Single, _
    ByVal g1 As Single, ByVal h As Single, _
    ByVal ho As Single, ByRef E4 As Single, _
    ByRef E6 As Single, ByRef C18 As Single, _
    ByRef C21 As Single, ByRef C24 As Single) As Single
    Dim A As Single, C As Single
    Dim E1 As Single, E2 As Single, E3 As Single, E5 As Single
    Dim C1 As Single, C2 As Single, C3 As Single, C4 As Single
    Dim C5 As Single, C6 As Single, C7 As Single, C8 As Single
    Dim C9 As Single, C10 As Single, C11 As Single, C12 As Single
    Dim C13 As Single, C14 As Single, C15 As Single, C16 As Single
    Dim C17 As Single, C19 As Single, C20 As Single, C22 As Single
    Dim C23 As Single, C25 As Single, C26 As Single, C27 As Single
    Dim C28 As Single, C29 As Single, C30 As Single, C31 As Single
    Dim C32 As Single, C33 As Single, C34 As Single, C35 As Single
    Dim C37 As Single
    'Calcula variables
    A = (g1 / go) - 1
    C = 43.68 * (h / ho) ^ 4
    C1 = 1 / 3 + A / 12
    C2 = 5 / 42 + 17 * A / 336
    C3 = 1 / 210 + A / 360
    C4 = 11 / 360 + 59 * A / 5040 + (1 + 3 * A) / C
    C5 = 1 / 90 + 5 * A / 1008 - (1 + A) ^ 3 / C
    C6 = 1 / 120 + 17 * A / 5040 + 1 / C
    C7 = 215 / 2772 + 51 * A / 1232 + (60 / 7 + 225 * A / 14 + 75 * A ^ 2 / 7 + 5 * A ^ 3 / 2) / C
    C8 = 31 / 6930 + 128 * A / 45045 + (6 / 7 + 15 * A / 7 + 12 * A ^ 2 / 7 + 5 * A ^ 3 / 11) / C
    C9 = 533 / 30240 + 653 * A / 73920 + (1 / 2 + 33 * A / 14 + 39 * A ^ 2 / 28 + 25 * A ^ 3 / 84) / C
    C10 = 29 / 3780 + 3 * A / 704 - (1 / 2 + 33 * A / 14 + 81 * A ^ 2 / 28 + 13 * A ^ 3 / 12) / C
    C11 = 31 / 6048 + 1763 * A / 665280 + (1 / 2 + 6 * A / 7 + 15 * A ^ 2 / 28 + 5 * A ^ 3 / 42) / C
    C12 = 1 / 2925 + 71 * A / 300300 + (8 / 35 + 18 * A / 35 + 156 * A ^ 2 / 385 + 6 * A ^ 3 / 55) / C
    C13 = 761 / 831600 + 937 * A / 1663200 + (1 / 35 + 6 * A / 35 + 11 * A ^ 2 / 70 + 3 * A ^ 3 / 70) / C
    C14 = 197 / 415800 + 103 * A / 332640 - (1 / 35 + 6 * A / 35 + 17 * A ^ 2 / 70 + A ^ 3 / 10) / C
    C15 = 233 / 831600 + 97 * A / 554400 + (1 / 35 + 3 * A / 35 + A ^ 2 / 14 + 2 * A ^ 3 / 105) / C
    C16 = C1 * C7 * C12 + C2 * C8 * C3 + C3 * C8 * C2 - (C3 ^ 2 * C7 + C8 ^ 2 * C1 + C2 ^ 2 * C12)
    C17 = (C4 * C7 * C12 + C2 * C8 * C13 + C3 * C8 * C9 - (C13 * C7 * C3 + C8 ^ 2 * C4 + C12 * C2 * C9)) / C16
    C18 = (C5 * C7 * C12 + C2 * C8 * C14 + C3 * C8 * C10 - (C14 * C7 * C3 + C8 ^ 2 * C5 + C12 * C2 * C10)) / C16
    C19 = (C6 * C7 * C12 + C2 * C8 * C15 + C3 * C8 * C11 - (C15 * C7 * C3 + C8 ^ 2 * C6 + C12 * C2 * C11)) / C16
    C20 = (C1 * C9 * C12 + C4 * C8 * C3 + C3 * C13 * C2 - (C3 ^ 2 * C9 + C13 * C8 * C1 + C12 * C4 * C2)) / C16
    C21 = (C1 * C10 * C12 + C5 * C8 * C3 + C3 * C14 * C2 - (C3 ^ 2 * C10 + C14 * C8 * C1 + C12 * C5 * C2)) / C16
    C22 = (C1 * C11 * C12 + C6 * C8 * C3 + C3 * C15 * C2 - (C3 ^ 2 * C11 + C15 * C8 * C1 + C12 * C6 * C2)) / C16
    C23 = (C1 * C7 * C13 + C2 * C9 * C3 + C4 * C8 * C2 - (C3 * C7 * C4 + C8 * C9 * C1 + C2 ^ 2 * C13)) / C16
    C24 = (C1 * C7 * C14 + C2 * C10 * C3 + C5 * C8 * C2 - (C3 * C7 * C5 + C8 * C10 * C1 + C2 ^ 2 * C14)) / C16
    C25 = (C1 * C7 * C15 + C2 * C11 * C3 + C6 * C8 * C2 - (C3 * C7 * C6 + C8 * C11 * C1 + C2 ^ 2 * C15)) / C16
    C26 = -(C / 4) ^ (1 / 4)
    C27 = C20 - C17 - 5 / 12 + C17 * C26
    C28 = C22 - C19 - 1 / 12 + C19 * C26
    C29 = -(C / 4) ^ (1 / 2)
    C30 = -(C / 4) ^ (3 / 4)
    C31 = 3 * A / 2 - C17 * C30
    C32 = 1 / 2 - C19 * C30
    C33 = 0.5 * C26 * C32 + C28 * C31 * C29 - (0.5 * C30 * C28 + C32 * C27 * C29)
    C34 = 1 / 12 + C18 - C21 - C18 * C26
    C35 = -C18 * (C / 4) ^ (3 / 4)
    C36º = (C28 * C35 * C29 - C32 * C34 * C29) / C33
    C37 = (0.5 * C26 * C35 + C34 * C31 * C29 - (0.5 * C30 * C34 + C35 * C27 * C29)) / C33
    E1 = C17 * C36º + C18 + C19 * C37
    E2 = C20 * C36º + C21 + C22 * C37
    E3 = C23 * C36º + C24 + C25 * C37
    E4 = 1 / 4 + C37 / 12 + C36º / 4 - E3 / 5 - 3 * E2 / 2 - E1
    E5 = E1 * (1 / 2 + A / 6) + E2 * (1 / 4 + 11 * A / 84) + E3 * (1 / 70 + A / 105)
    E6 = E5 - C36º * (7 / 120 + A / 36 + 3 * A / C) - 1 / 40 - A / 72 - C37 * (1 / 60 + A / 120 + 1 / C)
End Function

Private Function Tº(ByVal K As Single) As Single
    Tº = (K ^ 2 * (1 + 8.55246 * Log10(K)) - 1) / ((1.0472 + 1.9448 * K ^ 2) * (K - 1))
End Function

Private Function Uº(ByVal K As Single) As Single
    Uº = (K ^ 2 * (1 + 8.55246 * Log10(K)) - 1) / (1.36136 * (K ^ 2 - 1) * (K - 1))
End Function

Private Function Yº(ByVal K As Single) As Single
    Yº = 1 / (K - 1) * (0.66845 + 5.7169 * K ^ 2 * Log10(K) / (K ^ 2 - 1))
End Function

Private Function Zº(ByVal K As Single) As Single
    Zº = (K ^ 2 + 1) / (K ^ 2 - 1)
End Function

Static Function Log10(ByVal X As Single) As Single
    Log10 = Log(X) / Log(10#)
End Function

Public Function Mo1º(ByVal strTipo As String, _
    ByVal W As Long, ByVal P As Single, _
    ByVal G As Single, ByVal B As Single, _
    ByVal C As Single, ByVal go As Single, _
    ByVal g1 As Single, ByRef hD As Single, _
    ByRef hT As Single, ByRef hG As Single, _
    ByRef HDo As Long, ByRef HTo As Long, _
    ByRef HGo As Long, ByVal A As Single) As Single
    Dim R As Single
    R = (C - B) / 2 - g1
    Select Case strTipo
        Case "LOOSE NORMAL"
            hD = (C - B) / 2
            hG = (C - G) / 2
            hT = (hD + hG) / 2
            HDo = Pi / 4 * (B) ^ 2 * P
            HTo = Pi / 4 * ((G) ^ 2 - (B) ^ 2) * P
        Case "INTEGRAL NORMAL"
            hD = (R + 0.5 * g1)
            hG = (C - G) / 2
            hT = (R + g1 + hG) / 2
            HDo = Pi / 4 * (B) ^ 2 * P
            HTo = Pi / 4 * ((G) ^ 2 - (B) ^ 2) * P
        Case "OPTIONAL NORMAL"
            hD = (R + 0.5 * g1)
            hG = (C - G) / 2
            hT = (R + g1 + hG) / 2
            HDo = Pi / 4 * (B) ^ 2 * P
            HTo = Pi / 4 * ((G) ^ 2 - (B) ^ 2) * P
        Case "INTEGRAL REVERSA"
'            hD = (C + g1 - 2 * go - A) / 2
'            hG = (C - G) / 2
'            hT = (C - (A - 2 * go + G) / 2) / 2
'            HDo = Pi / 4 * (A - 2 * go) ^ 2 * P
'            HTo = Pi / 4 * ((G) ^ 2 - (A - 2 * go) ^ 2) * P
        Case "LOOSE REVERSA"
            hD = (C - (A - 2 * go)) / 2
            hG = (C - G) / 2
            hT = (C - (A - 2 * go + G) / 2) / 2
            HDo = Pi / 4 * (A - 2 * go) ^ 2 * P
            HTo = Pi / 4 * ((G) ^ 2 - (A - 2 * go) ^ 2) * P
        Case "LAP"
            hD = (C - B) / 2
            hT = (C - G) / 2
            hG = (C - G) / 2
    End Select
    HGo = W - Pi / 4 * (G) ^ 2 * P
    Mo1º = (HDo * hD + HGo * hG + HTo * hT)
End Function

Public Function Mo2º(ByVal W As Single, _
    ByVal G As Single, ByVal C As Single) As Single
    Mo2º = W * (C - G) / 2
End Function

Public Function Wm1º(ByVal G As Single, ByVal P As Single, _
    ByVal bo As Single, ByVal m As Single) As Single
    Wm1º = Pi / 4 * G ^ 2 * P + (2 * bo * Pi * G * m * P)
End Function

Public Function Wm2º(ByVal G As Single, ByVal bo As Single, _
    ByVal yo As Single) As Single
    Wm2º = Pi * bo * G * yo
End Function

Public Function Am1º(ByVal Wm1 As Long, ByVal Sb As Long) As Single
    Am1º = Wm1 / Sb
End Function

Public Function Am2º(ByVal Wm2 As Long, ByVal Sa As Long) As Single
    Am2º = Wm2 / Sa
End Function

Public Function FarenACenti(ByVal sngTempFar As Single) As Single
    FarenACenti = 5 / 9 * (sngTempFar - 32)
End Function

Public Function CentiAFaren(ByVal sngTempCen As Single) As Single
    CentiAFaren = 9 / 5 * sngTempCen + 32
End Function
Public Function psiAkgcm2(ByVal sngpsi As Single) As Single
    psiAkgcm2 = sngpsi / 14.2233
End Function

Public Function kgcm2Apsi(ByVal sngkgcm2 As Single) As Single
    kgcm2Apsi = 14.2233 * sngkgcm2
End Function

Public Function LOIº(strSkt As String)
    Select Case strSkt
        Case "1", "1a", "2", "2a", "3", "3a", "4", "4a"
            LOIº = "LOOSE"
        Case "1", "5", "6", "6a", "6b", "7"
            LOIº = "INTEGRAL"
        Case "8", "8a", "9", "9a", "10", "10a", "11"
            LOIº = "OPTIONAL"
        Case "Rev-Int"
            LOIº = "INTEGRAL"
        Case "Rev-Loos"
            LOIº = "LOOSE"
    End Select
End Function

Public Function tminº(ByVal strTipo As String, _
    ByVal A As Single, ByVal B As Single, _
    ByVal go As Single, ByVal g1 As Single, _
    ByVal h As Single, ByVal Mo As Single, _
    ByVal Sf As Long, ByVal tnom As Single) As Single
    Dim K As Single
    Dim ho As Single
    Dim tmin As Single
    Dim L As Single
    Dim Y As Single
    ho = (B * go) ^ (1 / 2)
    Select Case strTipo
        Case "LOOSE NORMAL"
            K = A / B
            Y = Yº(K)
            tminº = (Y * Mo / (Sf * B)) ^ 0.5
            tc = tminº
            ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tc)
        Case "LOOSE REVERSA"
            K = (A - 2 * go) / B
            Y = Yº(K)
            tminº = (Y * Mo / (Sf * B)) ^ 0.5
            tmin = tminº
            ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tnom)
        Case "OPTIONAL NORMAL"
            K = A / B
            f = fº(strTipo, go, g1, h, ho)
            e = eº(ho)
            d = dº(ho, K, go)
            tc = 0.5
            ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tc)
            Do While SH >= 1.5 * Sf Or SR >= Sf Or ST >= Sf
                tc = tc + 0.001
                L = Lº(tc, K)
                ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tc)
            Loop
            tminº = tc
        Case "INTEGRAL NORMAL"
            K = A / B
            f = fº(strTipo, go, g1, h, ho)
            e = eº(ho)
            d = dº(ho, K, go)
            tc = 0.5
            ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tc)
            Do While SH >= 1.5 * Sf Or SR >= Sf Or ST >= Sf
                tc = tc + 0.001
                L = Lº(tc, K)
                ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tc)
            Loop
            tminº = tc
        Case "INTEGRAL REVERSA"
            K = (A - 2 * go) / B
            f = fº(strTipo, go, g1, h, ho)
            e = eº(ho)
            d = dº(ho, K, go)
            tc = 0.5
            ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tc)
            Do While SH >= 1.5 * Sf Or SR >= Sf Or ST >= Sf
                tc = tc + 0.001
                L = Lº(tc, K)
                ST = STº(strTipo, A, B, go, g1, h, ho, Mo, tc)
            Loop
            tminº = tc
    End Select
End Function

Private Function fº(ByVal strTipo As String, _
    ByVal go As Single, ByVal g1 As Single, _
    ByVal h As Single, ByVal ho As Single) As Single
    Dim A As Single
    Dim C As Single
    Dim E4 As Single
    Dim E6 As Single
    Dim C18 As Single
    Dim C21 As Single
    Dim C24 As Single
    Dim C36 As Single
    Select Case strTipo
        Case "INTEGRAL NORMAL", "INTEGRAL REVERSA"
            If go = g1 Then
                fº = 1
                FL = 0.90892
                VL = 0.550103
            Else
                A = (g1 / go) - 1
                C = 43.68 * (h / ho) ^ 4
                fº = C36º(go, g1, h, ho, E4, E6, C18, C21, C24) / (1 + A)
                FL = -E6 / ((C / 2.73) ^ (1 / 4) * (1 + A) ^ 3 / C)
                VL = E4 / ((2.73 / C) ^ (1 / 4) * (1 + A) ^ 3)
            End If
        Case "OPTIONAL NORMAL"
            A = (g1 / go) - 1
            C = 43.68 * (h / ho) ^ 4
            fº = C36º(go, g1, h, ho, E4, E6, C18, C21, C24) / (1 + A)
            fº = 1
            FL = -((C18 * (0.5 + A / 6) + C21 * (0.25 + 11 * A / 84) + C24 * (0.014286 + A / 105) - (0.025 + A / 72)) / ((C / 2.73) ^ (1 / 4) * (1 + A) ^ 3 / C))
            VL = (0.25 - C24 / 5 - 3 * C21 / 2 - C18) / ((2.73 / C) ^ (1 / 4) * (1 + A) ^ 3)
        Case Else
            MsgBox "Debe seleccionar el modo de cálculo", vbInformation + vbOKOnly, ProgTitle
            Exit Function
    End Select
End Function

Private Function eº(ByVal ho As Single) As Single
    eº = FL / ho
End Function

Private Function dº(ByVal ho As Single, _
                K As Single, go As Single) As Single
    Dim U As Single
    U = Uº(K)
    dº = U / VL * ho * go ^ 2
End Function

Public Function Lº(ByVal tc As Single, _
    ByVal K As Single) As Single
    Dim T As Single
    T = Tº(K)
    Lº = (tc * e + 1) / T + tc ^ 3 / d
End Function

Public Function STº(strTipo As String, _
    ByVal A As Single, ByVal B As Single, _
    ByVal go As Single, ByVal g1 As Single, _
    ByVal h As Single, ByVal ho As Single, _
    ByVal Mo As Single, ByVal tc As Single) As Long
    Dim K As Single
    Dim Y As Single
    Dim Z As Single
    Select Case strTipo
        Case "LOOSE NORMAL"
            K = A / B
            Y = Yº(K)
            STº = Abs(Y * Mo / (tc ^ 2 * B))
            SR = 0
            SH = 0
        Case "LOOSE REVERSA"
            K = (A - 2 * go) / B
            Y = Yº(K)
            STº = Abs(Y * Mo / (tc ^ 2 * B))
            SR = 0
            SH = 0
        Case "OPTIONAL NORMAL"
            K = A / B
            Z = Zº(K)
            Y = Yº(K)
            Dim Term1 As Single
            Dim Term2 As Single
            f = fº(strTipo, go, g1, h, ho)
            e = eº(ho)
            d = dº(ho, K, go)
            L = Lº(tc, K)
            SH = SHº(Mo, g1, B)
            SR = SRº(tc, Mo, B)
            Term1 = Y * Mo / (tc ^ 2 * B)
            Term2 = Z * SR
            STº = Abs(Y * Mo / (tc ^ 2 * B) - Z * SR)
        Case "INTEGRAL NORMAL"
            K = A / B
            Z = Zº(K)
            Y = Yº(K)
            f = fº(strTipo, go, g1, h, ho)
            e = eº(ho)
            d = dº(ho, K, go)
            L = Lº(tc, K)
            SH = SHº(Mo, g1, B)
            SR = SRº(tc, Mo, B)
            STº = Abs(Y * Mo / (tc ^ 2 * B) - Z * SR)
        Case "INTEGRAL REVERSA"
            K = (A - 2 * go) / B
            Z = Zº(K)
            Y = Yº(K)
            f = fº(strTipo, go, g1, h, ho)
            e = eº(ho)
            d = dº(ho, K, go)
            L = Lº(tc, K)
            SH = SHº(Mo, g1, B)
            SR = SRº(tc, Mo, B)
            STº = Abs(Y * Mo / (tc ^ 2 * B) - Z * SR)
    End Select
End Function

Private Function SHº(ByVal Mo As Single, ByVal g1 As Single, ByVal B As Single) As Long
    SHº = f * Mo / (L * g1 ^ 2 * B)
End Function

Private Function SRº(ByVal tc As Single, ByVal Mo As Single, ByVal B As Single) As Long
    SRº = (1.33 * tc * e + 1) * Mo / (L * tc ^ 2 * B)
End Function

Public Function ST2º()

End Function

Public Function AFDSº() ' Allowable Flange Desing Stresses

End Function
