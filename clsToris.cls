VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsToris"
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
Private sngLo As Single
Private sngRmy As Single
Private sngRmn As Single
Private strSolDisc As String
Private strRadDisc As String
Private sngEfi As Single
Private strTipS As String
Private strMetS As String
Private strRad As String
Private strCns As String
Private strAce As String
Private strTiD As String
Private lngDur As Long
Private lngTen As Long
Private sngEsp As Single
Private sngEsN As Single
Private sngDes As Single
Private sngCap As Single
Private sngPes As Single
Const Pi = 3.141592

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

Public Property Get Lo() As Single
    Lo = sngLo
End Property

Public Property Let Lo(ByVal sngValue As Single)
    sngLo = sngValue
End Property

Public Property Get RadioMayor() As Single
    RadioMayor = sngRmy
End Property

Public Property Let RadioMayor(ByVal sngValue As Single)
    sngRmy = sngValue
End Property

Public Property Get RadioMenor() As Single
    RadioMenor = sngRmn
End Property

Public Property Let RadioMenor(ByVal sngValue As Single)
    sngRmn = sngValue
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

Public Property Get TipStr() As String
    TipStr = strTipS
End Property

Public Property Let TipStr(ByVal strValue As String)
    strTipS = strValue
End Property

Public Property Get MetStr() As String
    MetStr = strMetS
End Property

Public Property Let MetStr(ByVal strValue As String)
    strMetS = strValue
End Property

Public Property Get RadStr() As String
    RadStr = strRad
End Property

Public Property Let RadStr(ByVal strValue As String)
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
    strSQL = strSQL & "SELECT * FROM Torisferico "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataTO" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataTO")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataTO", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
    Debug.Print rst.RecordCount
End Function

Public Sub Save(strUsu As String, strMod As String)
    Dim rst As DAO.Recordset
    Dim Des As Single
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
        !Lo = Lo
        !RadMay = RadioMayor
        !RadMen = RadioMenor
        !m = m(RadioMayor, RadioMenor)
        !SolDisc = SolDisc
        !RadDisc = RadDisc
        !EficJtaTor = Eficiencia
        !TipStr = TipStr
        !MetStr = MetStr
        !RadStr = RadStr
        !AceroTor = Acero
        !TenAdmTor = TensAdm
        !EspCalTor = Espesor
        !EspNomTor = EspNom
        !Desarrollo = Desarrollo
        !Capacidad = Capacidad
        !Peso = Peso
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

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function EspCalTor(ByVal sngP As Single, ByVal sngLo As Single, ByVal sngL As Single, ByVal sngR As Single, ByVal lngS As Long, ByVal snge As Single) As Single
    Dim sngM As Single
    If sngP = 0 Or sngLo = 0 Or lngS = 0 Or snge = 0 Or sngL = 0 Or sngR = 0 Then
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Validadción de Datos"
        Exit Function
    Else
        sngM = m(sngL, sngR)
        EspCalTor = (sngP * sngLo * sngM) / (2 * lngS * snge + sngP * (sngM - 0.2))
    End If
End Function

Public Function Des(ByVal d As Single, ByVal L As Single, ByVal R As Single, Pol As Single) As Single
    Dim Alfa As Double
    Dim DiaDes As Single
    Alfa = Atn((d - 2 * R) / (2 * ((L - R) ^ 2 - (d / 2 - R) ^ 2) ^ (1 / 2)))
    DiaDes = 2 * (L * Alfa + R * (Pi / 2 - Alfa) + Pol)
    Des = Pi / 4000000 * DiaDes ^ 2
End Function

Public Function Cap(ByVal d As Single, ByVal L As Single, ByVal R As Single, Pol As Single) As Single
    Dim Alfa As Double
    Dim V1 As Single
    Dim V2 As Single
    Dim V3 As Single
    Dim V4 As Single
    Alfa = Atn((d - 2 * R) / (2 * ((L - R) ^ 2 - (d / 2 - R) ^ 2) ^ (1 / 2)))
    'Volumen del sector toroidal
    V1 = R ^ 2 * (d / 2 - R + 2 / 3 * R * Cos((Pi / 2 - Alfa) / 2)) * (Pi / 2 - Alfa) / 2
    ' Volumen del sector esferico
    V2 = Pi / 3 * (L - L * Cos(Alfa)) ^ 2 * (2 * L + L * Cos(Alfa))
    'Volumen del troco de cono
    V3 = Pi * R / 12 * Cos(Alfa) * Sin(Alfa) ^ 2 * (3 * L ^ 2 - 3 * L * R + R ^ 2)
    ' Volumen de cilindro de la pollera
    V4 = Pi * d ^ 2 / 4 * Pol
    ' Capacidad total del casquete en m³
    Cap = (V1 + V2 + V3 + V4) * 10 ^ (-9)
End Function

Public Function Pes(ByVal Esp As Single, ByVal Des As Single) As Single
    Pes = Esp * Des * 7.9
End Function


Private Function m(sngL As Single, sngR As Single)
    m = (3 + (sngL / sngR) ^ (0.5)) / 4
End Function
