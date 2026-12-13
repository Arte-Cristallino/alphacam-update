Option Explicit

Public Sub Run()

  'percorso cartella in StartUp
  Dim MyDir As String: MyDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup"
  Dim pathEST As String: pathEST = MyDir + "/EST/utensili/UTENSILI.DAT"
  Dim pathCNC As String: pathCNC = MyDir + "/CNC/utensili/UTENSILI.DAT"
  Dim pathVIS As String: pathVIS = MyDir + "/VIS/utensili/UTENSILI.DAT"
  
  'INIZIO PROGRAMMA
  Dim P_update As Integer: P_update = FreeFile() 'file aggiornato
  Dim UT() As String 'array dove leggo utensili
  
  'apro file nuovo
  Open MyDir + "/swap/FPPANT.DAT" For Input As #P_update
      UT = Split(Input$(LOF(P_update), #P_update), vbNewLine)
  Close #P_update
  
  'aggiorno tutti i file
  esporta pathEST, UT
  esporta pathCNC, UT
  esporta pathVIS, UT
  
  'aggiorno utensili in Alphacam
  updateAlphacam UT
  MsgBox ("Utensili aggiornati")
  
End Sub

'leggo nuova lunghezza e diametro frese mie
Public Function updateAlphacam(ByRef utensili() As String)
    Dim D As Double: D = -1
    Dim L As Double: L = -1
    Dim NOMUT As String: NOMUT = ""
    Dim i As Long
    For i = 0 To UBound(utensili()) - 10
        If (utensili(i) = "PPANT") Then
            D = Round(str2dou(extractAfter(utensili(i + 2), " D=")) / 100) / 100
            L = Round(str2dou(extractBetween(utensili(i + 3), "S=", " TIPO=")) / 100) / 100
            NOMUT = extractBetween(utensili(i + 7), "NOME=" & Chr(34), Chr(34))
            'modifico in alphacam
            If Not (D < 0 Or L < 0 Or NOMUT = "") Then
                editTool NOMUT, D, L
            End If
        End If
    Next i
End Function

'aggiorno le frese in alphacam
Public Function editTool(TNM As String, D As Double, L As Double)
    TNM = App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\" + TNM + ".art"
    Dim Tool As MillTool
    'modifico solo se se ce gia'
    If Dir(TNM) <> "" Then
        Set Tool = App.OpenTool(TNM)
        If Not (Tool Is Nothing) Then
            Tool.Diameter = D
            Tool.Length = L
            Tool.SaveAs (TNM)
        End If
    End If
End Function

'------- creo utensili aggiornati ---------------------------'
Public Function esporta(apri As String, B() As String)
    Dim i As Long
    Dim Pout As Integer: Pout = FreeFile()
    Open apri For Output As #Pout
    For i = 0 To UBound(B)
        Print #Pout, B(i)
    Next
    Close #Pout
End Function
