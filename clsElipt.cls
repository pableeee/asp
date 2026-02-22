VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsElipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private sngDo As Single
Private lngCan As Long
Private sngPol As Single
Private sngDiaM As Single
Private sngd As Single
Private sngh As Single
Private strSolDisc As String
Private strRadDisc As String
Private strTsol As String
Private strMsol As String
Private strRsol As String
Private sngEfi As Single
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
    Diametro = sngDo
End Property

Public Property Let Diametro(ByVal sngValue As Single)
    sngDo = sngValue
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

Public Property Get DiaMay() As Single
    DiaMay = sngDiaM
End Property

Public Property Let DiaMay(ByVal sngValue As Single)
    sngDiaM = sngValue
End Property

Public Property Get Altura() As Single
    Altura = sngh
End Property

Public Property Let Altura(ByVal sngValue As Single)
    sngh = sngValue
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

Public Property Get TipSep() As String
    TipSep = strTsol
End Property

Public Property Let TipSep(ByVal strValue As String)
    strTsol = strValue
End Property

Public Property Get MetSep() As String
    MetSep = strMsol
End Property

Public Property Let MetSep(ByVal strValue As String)
    strMsol = strValue
End Property

Public Property Get RadSep() As String
    RadSep = strRsol
End Property

Public Property Let RadSep(ByVal strValue As String)
    strRsol = strValue
End Property

Public Property Get Eficiencia() As Single
    Eficiencia = sngEfi
End Property

Public Property Let Eficiencia(ByVal sngValue As Single)
    sngEfi = sngValue
End Property

Public Property Get Consider() As String
    Consider = strCns
End Property

Public Property Let Consider(ByVal strValue As String)
    strCns = strValue
End Property

Public Property Get Acero() As String
    Acero = strAce
End Property

Public Property Let Acero(ByVal strValue As String)
    strAce = strValue
End Property

Public Property Get TipoDur() As String
    TipoDur = strTiD
End Property

Public Property Let TipoDur(ByVal strValue As String)
    strTiD = strValue
End Property

Public Property Get Dureza() As Long
    Dureza = lngDur
End Property

Public Property Let Dureza(ByVal lngValue As Long)
    lngDur = lngValue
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
    strSQL = strSQL & "SELECT * FROM Eliptico "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataEL" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataEL")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataEL", strSQL)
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
        !Diametro = Diametro
        !Cantidad = Cantidad
        !Pollera = Pollera
        !DiaMay = DiaMay
        !Altura = Altura
        !K = K(DiaMay, Altura)
        !SolDisc = SolDisc
        !RadDisc = RadDisc
        !EficJtaElp = Eficiencia
        !TipSep = TipSep
        !MetSep = MetSep
        !RadSep = RadSep
        !AceroElp = Acero
        !TenAdmElp = TensAdm
        !EspCalElp = Espesor
        !EspNomElp = EspNom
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

Public Function EspCalElp(ByVal sngP As Single, ByVal sngDo As Single, ByVal sngd, ByVal sngh As Single, ByVal lngS As Long, ByVal snge As Single) As Single
    Dim sngK As Single
    If sngP = 0 Or sngDo = 0 Or sngd = 0 Or sngh = 0 Or lngS = 0 Or snge = 0 Then
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Validadción de Datos"
        Exit Function
    Else
        sngK = K(sngd, sngh)
        EspCalElp = (sngP * sngDo * sngK) / (2 * lngS * snge + 2 * sngP * (sngK - 0.1))
    End If
End Function


Public Function Des(sngDia As Single) As Single
    Des = Pi * (sngDia * 1.2) ^ 2 / 4000000
End Function
'
Public Function Cap(ByVal sngDia As Single, ByVal sngAlt As Single, ByVal sngPoll As Single) As Single
    Cap = Pi / 6000000000# * (sngAlt * sngDia ^ 2) + (Pi * sngDia ^ 2 * sngPoll) / 4000000000#
End Function
'

Public Function Pes(sngDesar As Single, sngEsp As Single)
    Pes = sngDesar * sngEsp * 7.9
End Function

Private Function K(ByVal sngd As Single, ByVal sngh As Single)
    K = (2 + (sngd / 2 / sngh) ^ 2) / 6
End Function

