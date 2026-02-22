VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsEnvol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private sngDia As Single
Private sngLng As Single
Private strTipS As String
Private strMetS As String
Private strRad As String
Private sngEfi As Single
Private strAce As String
Private lngDur As Long
Private lngTen As Long
Private lngRe As Long
Private lngRg As Long
Private sngf As Single
Private sngEsp As Single
Private sngEsN As Single
Private sngDes As Single
Private sngLDes As Single
Private sngCap As Single
Private sngPes As Single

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

Public Property Get Diametro() As Single
    Diametro = sngDia
End Property

Public Property Let Diametro(ByVal sngValue As Single)
    sngDia = sngValue
End Property

Public Property Get Longitud() As Single
    Longitud = sngLng
End Property

Public Property Let Longitud(ByVal sngValue As Single)
    sngLng = sngValue
End Property

Public Property Get TipSev() As String
    TipSev = strTipS
End Property

Public Property Let TipSev(ByVal strValue As String)
    strTipS = strValue
End Property

Public Property Get MetSev() As String
    MetSev = strMetS
End Property

Public Property Let MetSev(ByVal strValue As String)
    strMetS = strValue
End Property

Public Property Get RadSev() As String
    RadSev = strRad
End Property

Public Property Let RadSev(ByVal strValue As String)
    strRad = strValue
End Property

Public Property Get Eficiencia() As Single
    Eficiencia = sngEfi
End Property

Public Property Let Eficiencia(ByVal sngValue As Single)
    sngEfi = sngValue
End Property

Public Property Get Acero() As String
    Acero = strAce
End Property

Public Property Let Acero(ByVal strValue As String)
    strAce = strValue
End Property

Public Property Get TensAdm() As Long
    TensAdm = lngTen
End Property

Public Property Let TensAdm(ByVal lngValue As Long)
    lngTen = lngValue
End Property

Public Property Get Re() As Long
    Re = lngRe
End Property

Public Property Let Re(ByVal lngValue As Long)
    lngRe = lngValue
End Property

Public Property Get Rg() As Long
    Rg = lngRg
End Property

Public Property Let Rg(ByVal lngValue As Long)
    lngRg = lngValue
End Property

Public Property Get f() As Single
    f = sngf
End Property

Public Property Let f(ByVal sngValue As Single)
    sngf = sngValue
End Property

Public Property Get Espesor() As Single
    Espesor = sngEsp
End Property

Public Property Let Espesor(ByVal sngValue As Single)
    sngEsp = sngValue
End Property

Public Property Get EspNom() As Single
    EspNom = sngEsN
End Property

Public Property Let EspNom(ByVal sngValue As Single)
    sngEsN = sngValue
End Property

Public Property Get Desarrollo() As Single
    Desarrollo = sngDes
End Property

Public Property Let Desarrollo(ByVal sngValue As Single)
    sngDes = sngValue
End Property

Public Property Get LongDesar() As Single
    LongDesar = sngLDes
End Property

Public Property Let LongDesar(ByVal sngValue As Single)
    sngLDes = sngValue
End Property

Public Property Get Capacidad() As Single
    Capacidad = sngCap
End Property

Public Property Let Capacidad(ByVal sngValue As Single)
    sngCap = sngValue
End Property

Public Property Get Peso() As Single
    Peso = sngPes
End Property

Public Property Let Peso(ByVal sngValue As Single)
    sngPes = sngValue
End Property


Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetData(strUsu As String, strMod As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String,[Mod] String;"
    strSQL = strSQL & "SELECT * FROM Envolvente "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataEV" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataEV")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataEV", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Sub Save(strUsu As String, strMod As String, strCod As String)
    Dim Des As Single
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
        !DiamEnvol = Diametro
        !LongEnvol = Longitud
        !AceroEnv = Acero
        If strCod = "ASME VIII-DIV.1" Then
            !TipSev = TipSev
            !MetSev = MetSev
            !RadSev = RadSev
            !EficJtaEnv = Eficiencia
            !TenAdmEnv = TensAdm
        ElseIf strCod = "IRAM 2526/97" Then
            !Re = Re
            !Rg = Rg
            !f = f
        End If
        !EspCalEnv = Espesor
        !EspNomEnv = EspNom
        !DesarEnv = Desarrollo
        !LongDes = LongDesar
        !VolumEnv = Capacidad
        !PesoEnv = Peso
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strUsu As String, strMod As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod)
    Debug.Print rst.RecordCount
    With rst
        If .EOF And .BOF Then
            Exit Sub
        Else
            .Delete
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Function EspASME(ByVal sngPresMax As Single, ByVal sngRadEv As Single, ByVal lngTenAdm As Long, ByVal sngEfJun As Single) As Single
    If sngPresMax = 0 Or sngRadEv = 0 Or lngTenAdm = 0 Or sngEfJun = 0 Then
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, ProgTitle
        Exit Function
    End If
    EspASME = sngPresMax * sngRadEv / (lngTenAdm * sngEfJun + 0.4 * sngPresMax)
End Function

Public Function EspIRAM(ByVal sngPresMax As Single, ByVal sngDo As Single, ByVal lngRe As Long, ByVal lngRg As Long) As Single
    Dim sngf As Single
    If sngPresMax = 0 Or sngDo = 0 Or lngRe = 0 Or lngRg = 0 Then
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, ProgTitle
        Exit Function
    End If
    sngf = 0.65 * lngRg / lngRe
    EspIRAM = sngDo / 2 * (1 - (1 - 1.73205 * sngPresMax / sngf / lngRe) ^ (0.5))
End Function

Public Function Des(sngDia As Single, sngLng As Single) As Single
    Des = Pi * sngDia * sngLng / 1000000
End Function

Public Function LonDes(sngDia As Single) As Single
    LonDes = Pi * sngDia
End Function

Public Function Cap(sngDia As Single, sngLng As Single, sngEsp As Single) As Single
    Cap = Pi / 4 * sngLng * (sngDia - sngEsp) ^ 2 * 10 ^ (-9)
End Function

Public Function Pes(sngEsp As Single, sngd As Single) As Long
    Pes = sngEsp * sngd * 7.9
End Function

Public Function CleanFile() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT * FROM Envolvente1"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetPrintEN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetPrintEN")
        Else
            Set qdfDummy = .CreateQueryDef("GetPrintEN", strSQL)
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


