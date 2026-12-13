Option Explicit
Function InitAlphacamAddIn(AcamVersion As Long) As Integer
    Dim frm As Frame
    Set frm = App.Frame
    frm.AddMenuItem2 "Aggiorna frese", "launcher", acamMenuNEW, "NASCONDI" 'creo nuovo menu e metto li la funzione'
    frm.AddButton frm.CreateButtonBar("Aggiorna frese"), "update.bmp", frm.LastMenuCommandID 'creo bottone con icona'
    InitAlphacamAddIn = 1
End Function
Function launcher() 'funzione chiamata dal bottone che apre userform base'
    Main.Run
End Function
