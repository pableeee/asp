VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsValSeg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private strUsu As String
Private strModApa As String
Private strIDApa As String
Private strMar As String
Private strMod As String
Private strTip As String
Private strTag As String
Private strNro As String
Private strAcVer As String
Private dteFec As Date
Private strMatCpo As String
Private strMatInt As String
Private strMatRes As String
Private strRanPre As String
Private strRanTmp As String
Private strCnx As String
Private strDiE As String
Private strDiS As String
Private strSeE As String
Private strSeS As String
Private strNOf As String
Private strOrf As String
Private sngDiO As Single
Private sngAre As Single
Private sngKd As Single
Private strFlu As String
Private lngC As String
Private sngM As Single
Private sngSGG As Single
Private sngZ As Single
Private sngP As Single
Private sngPc As Single
Private lngT As String
Private sngP1 As Single
Private strConex As String
Private strSerEnt As String
Private strSerSal As String
Private strDiaEnt As String
Private strDiaSal As String
Private sngk As Single
Private sngV As Single
Private sngW As Single
Private strFluCal As String
Private strNorCal As String
Private strManCal As String
Private strRanCal As String
Private strTalVS As String
Private strOtrVS As String
Private strLimp As String
Private strRObt As String
Private strRRes As String
Private strMAto As String
Private strMObt As String
Private strORep As String

Public Property Get Usuario() As String
    Usuario = strUsu
End Property

Public Property Let Usuario(ByVal strValue As String)
    strUsu = strValue
End Property

Public Property Get ModApa() As String
    ModApa = strModApa
End Property

Public Property Let ModApa(ByVal strValue As String)
    strModApa = strValue
End Property

Public Property Get IDApa() As String
    IDApa = strIDApa
End Property

Public Property Let IDApa(ByVal strValue As String)
    strIDApa = strValue
End Property

Public Property Get Marca() As String
    Marca = strMar
End Property

Public Property Let Marca(ByVal strValue As String)
    strMar = strValue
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

Public Property Get Tag() As String
    Tag = strTag
End Property

Public Property Let Tag(ByVal strValue As String)
    strTag = strValue
End Property

Public Property Get NroActa() As String
    NroActa = strNro
End Property

Public Property Let NroActa(ByVal strValue As String)
    strNro = strValue
End Property

Public Property Get NroAcVer() As String
    NroAcVer = strAcVer
End Property

Public Property Let NroAcVer(ByVal strValue As String)
    strAcVer = strValue
End Property

Public Property Get Fecha() As Date
    Fecha = dteFec
End Property

Public Property Let Fecha(ByVal dteValue As Date)
    dteFec = dteValue
End Property

Public Property Get MatCpo() As String
    MatCpo = strMatCpo
End Property

Public Property Let MatCpo(ByVal strValue As String)
    strMatCpo = strValue
End Property

Public Property Get MatInt() As String
    MatInt = strMatInt
End Property

Public Property Let MatInt(ByVal strValue As String)
    strMatInt = strValue
End Property

Public Property Get MatRes() As String
    MatRes = strMatRes
End Property

Public Property Let MatRes(ByVal strValue As String)
    strMatRes = strValue
End Property

Public Property Get RanPre() As String
    RanPre = strRanPre
End Property

Public Property Let RanPre(ByVal strValue As String)
    strRanPre = strValue
End Property

Public Property Get RanTmp() As String
    RanTmp = strRanTmp
End Property

Public Property Let RanTmp(ByVal strValue As String)
    strRanTmp = strValue
End Property

Public Property Get Conex() As String
    Conex = strCnx
End Property

Public Property Let Conex(ByVal strValue As String)
    strCnx = strValue
End Property

Public Property Get DiaEnt() As String
    DiaEnt = strDiE
End Property

Public Property Let DiaEnt(ByVal strValue As String)
    strDiE = strValue
End Property

Public Property Get DiaSal() As String
    DiaSal = strDiS
End Property

Public Property Let DiaSal(ByVal strValue As String)
    strDiS = strValue
End Property

Public Property Get SerEnt() As String
    SerEnt = strSeE
End Property

Public Property Let SerEnt(ByVal strValue As String)
    strSeE = strValue
End Property

Public Property Get SerSal() As String
    SerSal = strSeS
End Property

Public Property Let SerSal(ByVal strValue As String)
    strSeS = strValue
End Property

Public Property Get NormaOrf() As String
    NormaOrf = strNOf
End Property

Public Property Let NormaOrf(ByVal strValue As String)
    strNOf = strValue
End Property

Public Property Get Orificio() As String
    Orificio = strOrf
End Property

Public Property Let Orificio(ByVal strValue As String)
    strOrf = strValue
End Property

Public Property Get DiaOrf() As Single
    DiaOrf = sngDiO
End Property

Public Property Let DiaOrf(ByVal sngValue As Single)
    sngDiO = sngValue
End Property

Public Property Get Area() As Single
    Area = sngAre
End Property

Public Property Let Area(ByVal sngValue As Single)
    sngAre = sngValue
End Property

Public Property Get Kd() As Single
    Kd = sngKd
End Property

Public Property Let Kd(ByVal sngValue As Single)
    sngKd = sngValue
End Property

Public Property Get Fluido() As String
    Fluido = strFlu
End Property

Public Property Let Fluido(ByVal strValue As String)
    strFlu = strValue
End Property

Public Property Get m() As Single
    m = sngM
End Property

Public Property Let m(ByVal sngValue As Single)
    sngM = sngValue
End Property

Public Property Get SGG() As Single
    SGG = sngSGG
End Property

Public Property Let SGG(ByVal sngValue As Single)
    sngSGG = sngValue
End Property

Public Property Get Z() As Single
    Z = sngZ
End Property

Public Property Let Z(ByVal sngValue As Single)
    sngZ = sngValue
End Property

Public Property Get C() As Long
    C = lngC
End Property

Public Property Let C(ByVal lngValue As Long)
    lngC = lngValue
End Property

Public Property Get P() As Single
    P = sngP
End Property

Public Property Let P(ByVal sngValue As Single)
    sngP = sngValue
End Property

Public Property Get Pc() As Single
    Pc = sngPc
End Property

Public Property Let Pc(ByVal sngValue As Single)
    sngPc = sngValue
End Property

Public Property Get T() As Long
    T = lngT
End Property

Public Property Let T(ByVal lngValue As Long)
    lngT = lngValue
End Property

Public Property Get P1() As Single
    P1 = sngP1
End Property

Public Property Let P1(ByVal sngValue As Single)
    sngP1 = sngValue
End Property

Public Property Get V() As Single
    V = sngV
End Property

Public Property Let V(ByVal sngValue As Single)
    sngV = sngValue
End Property

Public Property Get W() As Single
    W = sngW
End Property

Public Property Let W(ByVal sngValue As Single)
    sngW = sngValue
End Property

Public Property Get FluidCal() As String
    FluidCal = strFluCal
End Property

Public Property Let FluidCal(ByVal strValue As String)
    strFluCal = strValue
End Property

Public Property Get NorCal() As String
    NorCal = strNorCal
End Property

Public Property Let NorCal(ByVal strValue As String)
    strNorCal = strValue
End Property

Public Property Get ManoCal() As String
    ManoCal = strManCal
End Property

Public Property Let ManoCal(ByVal strValue As String)
    strManCal = strValue
End Property

Public Property Get RangCal() As String
    RangCal = strRanCal
End Property

Public Property Let RangCal(ByVal strValue As String)
    strRanCal = strValue
End Property



Public Property Get TalVS() As String
    TalVS = strTalVS
End Property

Public Property Let TalVS(ByVal strValue As String)
    strTalVS = strValue
End Property

Public Property Get OtrVS() As String
    OtrVS = strOtrVS
End Property

Public Property Let OtrVS(ByVal strValue As String)
    strOtrVS = strValue
End Property

Public Property Get Limpiez() As String
    Limpiez = strLimp
End Property

Public Property Let Limpiez(ByVal strValue As String)
    strLimp = strValue
End Property

Public Property Get ReemObt() As String
    ReemObt = strRObt
End Property

Public Property Let ReemObt(ByVal strValue As String)
    strRObt = strValue
End Property

Public Property Get ReemRes() As String
    ReemRes = strRRes
End Property

Public Property Let ReemRes(ByVal strValue As String)
    strRRes = strValue
End Property

Public Property Get MecAto() As String
    MecAto = strMAto
End Property

Public Property Let MecAto(ByVal strValue As String)
    strMAto = strValue
End Property

Public Property Get MecObt() As String
    MecObt = strMObt
End Property

Public Property Let MecObt(ByVal strValue As String)
    strMObt = strValue
End Property

Public Property Get OtrasRep() As String
    OtrasRep = strORep
End Property

Public Property Let OtrasRep(ByVal strValue As String)
    strORep = strValue
End Property


Public Function GetData(strMarca As String, strModelo As String, strTipo As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [MAR] String, [MOD] String,[TIP] String;"
    strSQL = strSQL & "SELECT ValSegMod.*"
    strSQL = strSQL & "FROM ValSegMod "
    strSQL = strSQL & "WHERE Marca=[Mar] AND Modelo=[MOD] AND Tipo=[TIP]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataVS")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataVS", strSQL)
        End If
    End With
    qdfDummy.Parameters("Mar") = strMarca
    qdfDummy.Parameters("Mod") = strModelo
    qdfDummy.Parameters("Tip") = strTipo
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Function GetDataDesAc(strActa As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT ValSeg.* FROM ValSeg "
    strSQL = strSQL & "WHERE NroActa=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataDesVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataDesVS")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataDesVS", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nro") = strActa
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetDataDesAc = rst
End Function

Public Function GetDataDes(strNom As String, strMod As String, strID As String, strTag As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NOM] String,[MOD] String,[ID] String,[TAG] String;"
    strSQL = strSQL & "SELECT ValSeg.* FROM ValSeg "
    strSQL = strSQL & "WHERE Usuario=[Nom] AND ModApa=[MOD] AND IDApa=[ID] AND Tag=[TAG]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataDesVS1" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataDesVS1")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataDesVS1", strSQL)
        End If
    End With
    qdfDummy.Parameters("NOM") = strNom
    qdfDummy.Parameters("MOD") = strMod
    qdfDummy.Parameters("ID") = strID
    qdfDummy.Parameters("TAG") = strTag
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetDataDes = rst
End Function

Public Function GetDataCal(strNroActa As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM ValSeg "
    strSQL = strSQL & "WHERE NroActa=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataCal" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataCal")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataCal", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nro") = strNroActa
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetDataCal = rst
End Function

Public Sub Save(strMarca As String, strModelo As String, strTipo As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strMarca, strModelo, strTipo)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !Marca = Marca
            !Modelo = Modelo
            !Tipo = Tipo
        Else
            .Edit
        End If
        !MatCpo = MatCpo
        !MatInt = MatInt
        !MatRes = MatRes
        !RanPre = RanPre
        !RanTmp = RanTmp
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub SaveDes(strActa As String)
    Dim rst As DAO.Recordset
    Set rst = GetDataDesAc(strActa)
    Debug.Print rst.RecordCount
    With rst
        If .EOF And .BOF Then
        
        Else
            .Edit
        End If
        !Usuario = Usuario
        !ModApa = ModApa
        !IDApa = IDApa
        !Tag = Tag
        !Marca = Marca
        !Modelo = Modelo
        !Tipo = Tipo
        !Conex = Conex
        !DiaEnt = DiaEnt
        !DiaSal = DiaSal
        !SerEnt = SerEnt
        !SerSal = SerSal
        !NormaOrf = NormaOrf
        !Orificio = Orificio
        !DiaOrf = DiaOrf
        !Area = Area
        !Fluido = Fluido
        !Kd = Kd
        !m = m
        !SGG = SGG
        !Z = Z
        !C = lngC
        !P = P
        !Pc = Pc
        !T = T
        !P1 = P1
        !V = V
        !W = W
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub SaveCal(strNroActa As String)
    Dim strDia As String
    Dim strMes As String
    Dim strAño As String
    Dim rst As DAO.Recordset
    Set rst = GetDataCal(strNroActa)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !NroActa = strNroActa
        Else
            .Edit
        End If
        !Usuario = Usuario
        !ModApa = ModApa
        !IDApa = IDApa
        !Tag = Tag
        !NroAcVer = NroAcVer
        !Fecha = Fecha
        !P = P
        !FluidCal = FluidCal
        !NorCal = NorCal
        !ManoCal = ManoCal
        !RangCal = RangCal
        !TalVS = TalVS
        !OtrVS = OtrVS
        !Limpiez = Limpiez
        !ReemObt = ReemObt
        !ReemRes = ReemRes
        !MecAto = MecAto
        !MecObt = MecObt
        !OtrasRep = OtrasRep
        strDia = CStr(Day(Fecha))
        strMes = CStr(Month(Fecha))
        strAño = CStr(Year(Fecha) + 1)
        !ProxCal = CDate(strDia & "/" & strMes & "/" & strAño)
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strNroActa As String)
    Dim rst As DAO.Recordset
    Set rst = GetDataCal(strNroActa)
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

Public Function GetList()
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT DISTINCT Marca FROM ValSegMod"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListVS")
        Else
            Set qdfDummy = .CreateQueryDef("GetListVS", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
    Debug.Print rst.RecordCount

End Function

Public Function GetListMod(strMarca As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [MRK] String;"
    strSQL = strSQL & "SELECT DISTINCT Modelo FROM ValSegMod "
    strSQL = strSQL & "WHERE Marca=[MRK]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMVS")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMVS", strSQL)
        End If
    End With
    qdfDummy.Parameters("MRK") = strMarca
    Set rst = qdfDummy.OpenRecordset()
    Set GetListMod = rst
End Function

Public Function GetListNorOrf() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Norma FROM ValSegNor "
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListNorOrf" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListNorOrf")
        Else
            Set qdfDummy = .CreateQueryDef("GetListNorOrf", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetListNorOrf = rst
End Function

Public Function GetListOrf(strNorma As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NOR] String;"
    strSQL = strSQL & "SELECT DISTINCT Orificio FROM ValSegNor "
    strSQL = strSQL & "WHERE Norma=[NOR]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListOrf" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListOrf")
        Else
            Set qdfDummy = .CreateQueryDef("GetListOrf", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nor") = strNorma
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetListOrf = rst
End Function

Public Function GetListTip(strMarca As String, strModelo As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [MRK] String, [MOD] String;"
    strSQL = strSQL & "SELECT DISTINCT Tipo FROM ValSegMod "
    strSQL = strSQL & "WHERE Marca=[MRK] AND Modelo=[MOD]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListTIPVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListTIPVS")
        Else
            Set qdfDummy = .CreateQueryDef("GetListTIPVS", strSQL)
        End If
    End With
    qdfDummy.Parameters("Mrk") = strMarca
    qdfDummy.Parameters("Mod") = strModelo
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetListTip = rst
End Function

Public Function GetListTag(strUsuario As String, strModelo As String, strIDTK As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [USU] String,[MOD] String,[ID] String;"
    strSQL = strSQL & "SELECT DISTINCT Tag FROM ValSeg "
    strSQL = strSQL & "WHERE Usuario=[USU] AND ModApa=[MOD] AND IDApa=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListTagVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListTagVS")
        Else
            Set qdfDummy = .CreateQueryDef("GetListTagVS", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsuario
    qdfDummy.Parameters("Mod") = strModelo
    qdfDummy.Parameters("ID") = strIDTK
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetListTag = rst
End Function

Public Sub CleanFile()
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Set rst = db.OpenRecordset("ValSegDesImp")
    With rst
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                .Delete
                .MoveNext
            Loop
        End If
    End With
End Sub

Public Function GetListNorCal() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT NorCal From ValSeg"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListNorCal = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListManoCal() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT ManoCal From ValSeg"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListManoCal = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListRangCal() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT RangCal From ValSeg"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListRangCal = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListOtrasRep() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT OtrasRep From ValSeg"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListOtrasRep = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListTalVS() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT TalVS From ValSeg"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListTalVS = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListOtrVS() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT DISTINCT OtrVS From ValSeg"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListOtrVS = rst
    Debug.Print rst.RecordCount
End Function


Public Function GetNext() As String
    Dim lngLast As Long
    Dim lngLong As Long
    Dim strVal As String
    Dim tblCred As Recordset
    Set tblCred = db.OpenRecordset("ValSeg", dbOpenTable)
    With tblCred
        .Index = "PrimaryKey"
        If Not .EOF Then
            .MoveLast
            lngLast = CLng(Mid(!NroActa, 1, 4))
            lngLast = lngLast + 1
            
        Else
            lngLast = 1
        End If
    End With
    strVal = CStr(lngLast)
    lngLong = Len(strVal)
    Select Case lngLong
        Case 1
            GetNext = "000" & strVal
        Case 2
            GetNext = "00" & strVal
        Case 3
            GetNext = "0" & strVal
        Case 4
            GetNext = strVal
        Case Else
            MsgBox "Error de Programa", vbExclamation + vbOKOnly, "Función Numerar"
    End Select

End Function

Public Function CoefC(sngk As Single)
    If sngk <> 0 Then
        CoefC = 520 * (sngk * (2 / (sngk + 1)) ^ ((sngk + 1) / (sngk - 1))) ^ (1 / 2)
    End If
End Function


Public Function GetDataOrf(strNorma As String, strOrf As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NOR] String, [ORF] String;"
    strSQL = strSQL & "SELECT DiaOrf,Kd FROM ValSegNor "
    strSQL = strSQL & "WHERE Norma=[NOR] AND Orificio=[ORF]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataOrf" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataOrf")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataOrf", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nor") = strNorma
    qdfDummy.Parameters("Orf") = strOrf
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataOrf = rst
End Function

Public Function GetDataAcVer(strNroAcVer As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM ValSeg "
    strSQL = strSQL & "WHERE NroAcVer=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAVVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAVVS")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAVVS", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strNroAcVer
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetDataAcVer = rst
End Function

Public Function CaudalV(lngC As Long, sngk As Single, sngP1 As Single, sngA As Single, sngM As Single, lngT As Long, sngZ As Single) As Single
    CaudalV = 17.36 * lngC * sngk * sngP1 * sngA / (sngM * lngT * sngZ) ^ (1 / 2)
End Function

Public Function GetListRep() As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT * FROM ValSegDesImp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListDesImp" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListDesImp")
        Else
            Set qdfDummy = .CreateQueryDef("GetListDesImp", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRep = rst
End Function

Public Function PrintRep(strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim strTipCab As String
    Dim strErr As String
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst2 = db.OpenRecordset("ValSegDesImp")
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strErr = ""
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT ValSeg.*,ValSegMod.* "
    strSQL = strSQL & "FROM ValSeg,ValSegMod "
    strSQL = strSQL & "WHERE ValSeg.NroActa=[NRO] "
    strSQL = strSQL & "AND ValSegMod.Marca=ValSeg.Marca AND ValSegMod.Modelo=ValSeg.Modelo AND ValSegMod.Tipo=ValSeg.Tipo"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "PrintRepDesVS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("PrintRepDesVS")
        Else
            Set qdfDummy = .CreateQueryDef("PrintRepDesVS", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nro") = strNro
    Set rst1 = qdfDummy.OpenRecordset()
    Debug.Print rst1.RecordCount
    If strErr <> "Error" Then
        With rst2
            .AddNew
            !NroActa = rst1!NroActa
            !Usuario = rst1!Usuario
            !ModApa = rst1!ModApa
            !IDApa = rst1!IDApa
            !Tag = rst1!Tag
            !Fecha = rst1!Fecha
            !Marca = rst1![ValSeg.Marca]
            !Modelo = rst1![ValSeg.Modelo]
            !Tipo = rst1![ValSeg.Tipo]
            !RanPre = rst1!RanPre
            !RanTmp = rst1!RanTmp
            !MatCpo = rst1!MatCpo
            !MatInt = rst1!MatInt
            !MatRes = rst1!MatRes
            !Conex = rst1!Conex
            !DiaEnt = rst1!DiaEnt
            !DiaSal = rst1!DiaSal
            !SerEnt = rst1!SerEnt
            !SerSal = rst1!SerSal
            !FluidCal = rst1!FluidCal
            !NorCal = rst1!NorCal
            !ManoCal = rst1!ManoCal
            !RangCal = rst1!RangCal
            !L = rst1!Limpiez
            !O = rst1!ReemObt
            !R = rst1!ReemRes
            !A = rst1!MecAto
            !d = rst1!MecObt
            !OtrasRep = rst1!OtrasRep
            !ProxCal = rst1!ProxCal
            !NormaOrf = rst1!NormaOrf
            !Orificio = rst1!Orificio
            !DiaOrf = rst1!DiaOrf
            !Area = rst1!Area
            !Kd = rst1!Kd
            !Fluido = rst1!Fluido
            !m = rst1!m
            !SGG = rst1!SGG
            !Z = rst1!Z
            !C = rst1!C
            !P = rst1!P
            !Pc = rst1!Pc
            !Ps = 0.1 * rst1!P
            !T = rst1!T
            !P1 = rst1!P1
            !V = rst1!V
            !W = rst1!W
            .Update
        End With
        Set PrintRep = rst2
    End If
    rst1.Close
    Set rst1 = Nothing
    rst2.Close
    Set rst2 = Nothing
End Function
