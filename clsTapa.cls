VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTapa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private blnCir As Boolean
Private sngD0 As Single
Private sngd As Single
Private lngCan As Long
Private strTipStap As String
Private strMetStap As String
Private strRadStap As String
Private sngEfi As Single
Private strAce As String
Private lngTen As Long
Private sngEsp As Single
Private sngEsN As Single
Private sngEsE As Single
Private lngIdx As Long
Private lngW As Long
Private snghG As Single
Private sngC As Single
Private sngDes As Single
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

Public Property Get Circular() As Boolean ' Diametro o Lado mayor de la Tapa
    Circular = blnCir
End Property

Public Property Let Circular(ByVal blnValue As Boolean) ' Diametro o Lado mayor de la Tapa
    blnCir = blnValue
End Property

Public Property Get D0() As Single ' Diametro o Lado mayor de la Tapa
    D0 = sngD0
End Property

Public Property Let D0(ByVal sngValue As Single) ' Diametro o Lado mayor de la Tapa
    sngD0 = sngValue
End Property


Public Property Get d() As Single ' Lado menor de la Tapa
    d = sngd
End Property

Public Property Let d(ByVal sngValue As Single) ' Lado menor de la Tapa
    sngd = sngValue
End Property


Public Property Get Cantidad() As Long
    Cantidad = lngCan
End Property

Public Property Let Cantidad(ByVal lngValue As Long)
    lngCan = lngValue
End Property

Public Property Get TipStap() As String
    TipStap = strTipStap
End Property

Public Property Let TipStap(ByVal strValue As String)
    strTipStap = strValue
End Property

Public Property Get MetStap() As String
    MetStap = strMetStap
End Property

Public Property Let MetStap(ByVal strValue As String)
    strMetStap = strValue
End Property

Public Property Get RadStap() As String
    RadStap = strRadStap
End Property

Public Property Let RadStap(ByVal strValue As String)
    strRadStap = strValue
End Property

Public Property Get Eficiencia() As Single
    Eficiencia = sngEfi
End Property

Public Property Let Eficiencia(ByVal sngValue As Single)
    sngEfi = sngValue
End Property

Public Property Get AceroTap() As String
    AceroTap = strAce
End Property

Public Property Let AceroTap(ByVal strValue As String)
    strAce = strValue
End Property

Public Property Get TensAdm() As Long
    TensAdm = lngTen
End Property

Public Property Let TensAdm(ByVal lngValue As Long)
    lngTen = lngValue
End Property

Public Property Get FactorC() As Single
    FactorC = sngC
End Property

Public Property Let FactorC(ByVal sngValue As Single)
    sngC = sngValue
End Property

Public Property Get DesarTap() As Single
    DesarTap = sngDes
End Property

Public Property Let DesarTap(ByVal sngValue As Single)
    sngDes = sngValue
End Property

Public Property Get PesoTap() As Single
    PesoTap = sngPes
End Property

Public Property Let PesoTap(ByVal sngValue As Single)
    sngPes = sngValue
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

Public Property Get EspEnv() As Single
    EspEnv = sngEsE
End Property

Public Property Let EspEnv(ByVal sngValue As Single)
    sngEsE = sngValue
End Property

Public Property Get ListIdx() As Long
    ListIdx = lngIdx
End Property

Public Property Let ListIdx(ByVal lngValue As Long)
    lngIdx = lngValue
End Property
Public Property Get W() As Long
    W = lngW
End Property

Public Property Let W(ByVal lngValue As Long)
    lngW = lngValue
End Property

Public Property Get hG() As Single
    hG = snghG
End Property

Public Property Let hG(ByVal sngValue As Single)
    snghG = sngValue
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
    strSQL = strSQL & "SELECT * FROM Tapas "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataTA" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataTA")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataTA", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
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
        !D0 = D0
        !d = d
        !Cantidad = Cantidad
        !TipStap = TipStap
        !MetStap = MetStap
        !RadStap = RadStap
        !EficJtaTap = Eficiencia
        !AceroTap = AceroTap
        !TenAdmTap = TensAdm
        !EspCalTap = Espesor
        !EspNomTap = EspNom
        !DesarTap = DesarTap
        !PesoTap = PesoTap
        !ListIdx = ListIdx
        !C = FactorC
        !W = W
        !hG = hG
'        !Z = Z
'        !Y = Y
        !EspEnv = EspEnv
'        !rmin = rmin
        .Update
    End With
    rst.Close
    Set rst = Nothing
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

Public Function EspCalTap(ByVal sngP As Single, ByVal sngC As Single, ByVal sngd As Single, ByVal lngS As Long, ByVal snge As Single, Optional lngW As Long, Optional snghG As Single) As Single
    If sngP = 0 Or sngd = 0 Or lngS = 0 Or snge = 0 Then
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Validadción de Datos"
        Exit Function
    Else
    blnCir = True
        If blnCir Then ' Tapa circular
            'sngC = C(strTiT, True)
            If lngIdx = 10 Or lngIdx = 11 Then
                EspCalTap = sngd * ((sngP * sngC / lngS / snge) + (1.9 * lngW * snghG / lngS / snge / sngd ^ 3)) ^ (1 / 2)
                sngd = sngd
            Else
                EspCalTap = sngd * (sngP * sngC / lngS / snge) ^ (1 / 2)
            End If
        Else
        
        End If
    End If
End Function

Public Function Y(ByVal ts As Single, ByVal th As Single, ByVal d As Single) As Single
    Y = (1.1 - 0.8 * (ts / th) ^ 2) * (d * th) ^ (0.5)
End Function

Public Function C(ByVal strTipTap As String, ByVal blnCirc As Boolean, Optional ts As Single, Optional tr As Single, Optional rmin As Single) As Single
    Dim m As Single
    Select Case strTipTap
        Case "a"
            If blnCir Then ' Ojo que se estima para evitar introducir _
                    variables como tr ts. En el futuro habrá que _
                    completar estos calculos.
'                If Y > (1.1 - 0.8 * ts ^ 2 / th ^ 2) * (d * th) ^ (1 / 2) Then
'                    C = 0.1
'                Else
                    C = 0.17
'                End If
            Else
                C = 0.17
            End If
        Case "b-1"
            C = 0.17
        Case "b-2"
'            m = tr / ts
            m = 0.8 ' Ojo que se estima m para evitar introducir _
                    variables como tr ts. En el futuro habrá que _
                    completar estos calculos.
            C = 0.33 * m
            If C * m < 0.2 Then
                C = 0.2
            End If
        Case "c" ' Ojo revisar otras alternatinas
'            C = 0.13
            C = 0.2
'            C = 0.3
        Case "d"
            C = 0.13
        Case "e"
'            m = tr / ts
            m = 0.8 ' Ojo que se estima m para evitar introducir _
                    variables como tr ts. En el futuro habrá que _
                    completar estos calculos.
            C = 0.33 * m
            If C * m < 0.2 Then
                C = 0.2
            End If
        Case "f"
            m = tr / ts
            C = 0.33 * m
            If C < 0.2 Then
                C = 0.2
            End If
        Case "g"
'            m = tr / ts
            m = 0.8 ' Ojo que se estima m para evitar introducir _
                    variables como tr ts. En el futuro habrá que _
                    completar estos calculos.
            C = 0.33 * m
            If C * m < 0.2 Then
                C = 0.2
            End If
        Case "h"
            C = 0.33
        Case "i"
'            m = tr / ts
            m = 0.8 ' Ojo que se estima m para evitar introducir _
                    variables como tr ts. En el futuro habrá que _
                    completar estos calculos.
            C = 0.33 * m
            If C * m < 0.2 Then
                C = 0.2
            End If
        Case "j"
            C = 0.3
        Case "k"
            C = 0.3
        Case "m"
            C = 0.3
        Case "n"
            C = 0.3
        Case "o"
            C = 0.3
        Case "p"
            C = 0.25
        Case "q"
            C = 0.75
        Case "r"
            C = 0.33
        Case "s"
            C = 0.33
    End Select
End Function

Public Function Desar(sngDo As Single) As Single
    Desar = Pi * sngDo ^ 2 / 4000000
End Function

Public Function Pes(sngDo As Single, sngEsN As Single) As Single
    Pes = Pi * sngEsN * sngDo ^ 2 / 4000000 * 7.9
End Function
