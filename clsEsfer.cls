VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsEsfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private sngDia As Single
Private lngCan As Long
Private sngPol As Single
Private sngEfi As Single
Private strSolDisc As String
Private strRadDisc As String
Private strTip As String
Private strMet As String
Private strRad As String
Private strAce As String
Private lngTen As Long
Private sngEsp As Single
Private sngEsN As Single
Private sngDes As Single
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


Public Property Get Cantidad() As Long
    Cantidad = lngCan
End Property

Public Property Let Cantidad(ByVal lngValue As Long)
    lngCan = lngValue
End Property

Public Property Get Pollera() As Single
    Pollera = sngPol
End Property

Public Property Let Pollera(ByVal sngValue As Single)
    sngPol = sngValue
End Property
Public Property Get SolDisc() As String
    SolDisc = strSolDisc
End Property

Public Property Let SolDisc(ByVal strValue As String)
    strSolDisc = strValue
End Property

Public Property Get RadDisc() As String
    RadDisc = strRadDisc
End Property

Public Property Let RadDisc(ByVal strValue As String)
    strRadDisc = strValue
End Property

Public Property Get Eficiencia() As Single
    Eficiencia = sngEfi
End Property

Public Property Let Eficiencia(ByVal sngValue As Single)
    sngEfi = sngValue
End Property

Public Property Get TipSef() As String
    TipSef = strTip
End Property

Public Property Let TipSef(ByVal strValue As String)
    strTip = strValue
End Property

Public Property Get MetSef() As String
    MetSef = strMet
End Property

Public Property Let MetSef(ByVal strValue As String)
    strMet = strValue
End Property

Public Property Get RadSef() As String
    RadSef = strRad
End Property

Public Property Let RadSef(ByVal strValue As String)
    strRad = strValue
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
    strSQL = strSQL & "SELECT * FROM Esferico "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataESF" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataESF")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataESF", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Sub Save(strUsu As String, strMod As String)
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
        !Diametro = Diametro
        !Cantidad = Cantidad
        !Pollera = Pollera
        !SolDisc = SolDisc
        !RadDisc = RadDisc
        !EficJtaEsf = Eficiencia
        !TipSef = TipSef
        !MetSef = MetSef
        !RadSef = RadSef
        !Acero = Acero
        !TenAdmEsf = TensAdm
        !EspCalEsf = Espesor
        !EspNomEsf = EspNom
        !DesarEsf = Desarrollo
        !VolumEsf = Capacidad
        !PesoEsf = Peso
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

Public Function EspCalEsf(ByVal sngPresMax As Single, ByVal sngDia As Single, ByVal lngTen As Long, ByVal sngEf As Single) As Single
    If sngPresMax = 0 Or sngDia = 0 Or lngTen = 0 Or sngEf = 0 Then
        EspCalEsf = 0
        Exit Function
    End If
    EspCalEsf = sngPresMax * sngDia / 2 / (2 * lngTen * sngEf + 0.8 * sngPresMax)
End Function

Public Function Des(sngDia As Single, sngPoll As Single) As Single
    Des = (Pi / 2 * sngDia ^ 2 + Pi * sngDia * sngPoll) / 1000000
End Function

Public Function Cap(sngDia As Single, sngPoll As Single) As Single
    Cap = (Pi / 12 * sngDia ^ 3 + Pi / 4 * sngDia ^ 2 * sngPoll) * 10 ^ (-9)
End Function

Public Function Pes(sngDes As Single, sngEsp As Single) As Long
    Pes = sngDes * sngEsp * 7.9
End Function

Public Sub Imprimir(strUsu As String, strMod As String, sngPres As Single, lngTemp As Long, dteFec As Date)
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst1 = GetData(strUsu, strMod)
    Set rst2 = CleanFile
    With rst2
        .AddNew
        !Usuario = rst1!Usuario
        !Modelo = rst1!Modelo
        !Presion = sngPres
        !Temp = lngTemp
        !Fecha = dteFec
        !RadioEnvol = (rst1!DiamEnvol) / 2
        !TipoSoldad = rst1!TipoSoldad
        !Radiografia = rst1!Radiografia
        !EficJtaEnv = rst1!EficJtaEnv
        !Acero = rst1!Acero
        !TenAdmEnv = rst1!TenAdmEnv
        !EspCalEnv = rst1!EspCalEnv
        !EspNomEnv = rst1!EspNomEnv
        .Update
    End With
    rst1.Close
    Set rst1 = Nothing
    rst2.Close
    Set rst2 = Nothing
End Sub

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
