Attribute VB_Name = "ImpressaoCheque"
Option Explicit

Global XValorCheque As Double

Function funCalculaMes(Xmes As String) As String

'Essa função retorna o mês por extenso

   If Xmes = "01" Then
        funCalculaMes = "JANEIRO"
   ElseIf Xmes = "02" Then
        funCalculaMes = "FEVEREIRO"
   ElseIf Xmes = "03" Then
        funCalculaMes = "MARÇO"
   ElseIf Xmes = "04" Then
        funCalculaMes = "ABRIL"
   ElseIf Xmes = "05" Then
        funCalculaMes = "MAIO"
   ElseIf Xmes = "06" Then
        funCalculaMes = "JUNHO"
   ElseIf Xmes = "07" Then
        funCalculaMes = "JULHO"
   ElseIf Xmes = "08" Then
        funCalculaMes = "AGOSTO"
   ElseIf Xmes = "09" Then
        funCalculaMes = "SETEMBRO"
   ElseIf Xmes = "10" Then
        funCalculaMes = "OUTUBRO"
   ElseIf Xmes = "11" Then
        funCalculaMes = "NOVEMBRO"
   ElseIf Xmes = "12" Then
        funCalculaMes = "DEZEMBRO"
   End If
End Function



Sub funImprimeCheque(XForm As Form, Valor As Double, CodBanco As Integer, Cidade As String, Nominal As String, Data As String)

'Rotina de impressão do cheque e da cópia de cheque

    Dim RecebeCampo As String
    Dim LargPapel As Single, AltPapel As Single
    Dim ResPadrao As Object
    Dim GuardaY, GuardaX As Single
    
    SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos WHERE banc_cd_codigo=" & CodBanco, "Estatico"
    
    If ResPadrao.EOF And ResPadrao.BOF Then
        If MsgBox("O banco deve estar cadastrado!", vbInformation + vbOK, "ATENÇÃO") = vbOK Then
            Exit Sub
        End If
    End If
    
    'Valor do cheque
    Printer.CurrentY = ResPadrao!banc_vl_linvalor - 0.5
    RecebeCampo = FunNulo(Format$(Valor, "standard"))
    subQuebraTexto RecebeCampo, ResPadrao!banc_vl_colvalor, 4, 9, "ARIAL", False, False

    'Valor do cheque por extenso
    Printer.CurrentY = ResPadrao!banc_vl_linext - 0.5
    GuardaY = Printer.CurrentY
    RecebeCampo = funExtenso(Valor)

    Dim XFim As Single, final As Integer, x As Integer
    Dim linha1 As String
    Dim linha2 As String
    
    XFim = 17 - ResPadrao!banc_vl_colext 'em centimetros
    final = Len(RecebeCampo)
    If Printer.TextWidth(RecebeCampo) > XFim Then
       Do While Mid(RecebeCampo, final, 1) <> " " And (Printer.TextWidth(Left(RecebeCampo, (Len(RecebeCampo) - final))) > XFim)
          final = final - 1
       Loop
       linha1 = Mid(RecebeCampo, 1, final)
       linha2 = Mid(RecebeCampo, final + 1, Len(RecebeCampo) - final)
    Else
       linha1 = RecebeCampo
       linha2 = ""
    End If
    linha1 = Trim(linha1)
    linha2 = Trim(linha2)
    If Printer.TextWidth(linha1) < XFim And linha2 = "" Then
        While Printer.TextWidth(linha1) < XFim
            linha1 = linha1 + "*"
        Wend
    End If
    If Printer.TextWidth(linha2) < (XFim + 2) Then
        While Printer.TextWidth(linha2) < (XFim + 2)
            linha2 = linha2 + "*"
        Wend
    End If
    
    subImprimeTexto linha1, ResPadrao!banc_vl_colext, Printer.CurrentY, 9, "arial", False, False
    
    'Continuacao do cheque
    Printer.CurrentY = GuardaY + 0.7
    GuardaY = Printer.CurrentY
    subImprimeTexto linha2, ResPadrao!banc_vl_colext - 2, Printer.CurrentY, 9, "arial", False, False

    
    'Texto para cheque nominal
    Printer.CurrentY = GuardaY + 0.5 '= 2.4
    RecebeCampo = FunNulo(UCase(Nominal))
    subQuebraTexto RecebeCampo, 0.6, 15, 9, "ARIAL", False, False
    
    'CidadeDia
    Printer.CurrentY = ResPadrao!banc_vl_lindata - 0.5
    GuardaY = Printer.CurrentY
    Printer.CurrentX = ResPadrao!banc_vl_coldata
    GuardaX = Printer.CurrentX
    RecebeCampo = FunNulo(UCase(Cidade))
    subQuebraTexto RecebeCampo, GuardaX, 2.8, 9, "Arial", False, False
    
    'Dia
    Printer.CurrentY = GuardaY
    GuardaX = GuardaX + 3
    RecebeCampo = Format$(Data, "DD")
    subQuebraTexto RecebeCampo, GuardaX, 1, 9, "Arial", False, False
    
    'Mes
    Printer.CurrentY = GuardaY
    GuardaX = GuardaX + 1.5
    RecebeCampo = funCalculaMes(Format$(Data, "MM"))
    subQuebraTexto RecebeCampo, GuardaX, 3.3, 9, "Arial", False, False
    
    'Ano
    Printer.CurrentY = GuardaY
    GuardaY = Printer.CurrentY
    GuardaX = GuardaX + 3.7
    RecebeCampo = Format$(Data, "YYYY")
    subQuebraTexto RecebeCampo, GuardaX, 1.2, 9, "ARIAL", False, False
  
    'Verso
    If XForm.TxtVerso.Text <> "" Then
        Printer.EndDoc
        If MsgBox("Confirma impressão do verso do cheque?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
            'Printer.NewPage
            Printer.CurrentY = Printer.CurrentY + 0.5
            RecebeCampo = XForm.TxtVerso.Text
            subQuebraTexto RecebeCampo, 4, 13.5, 9, "ARIAL", False, False
            Printer.EndDoc
        End If
    Else
        Printer.EndDoc
    End If
    
    ResPadrao.Close
End Sub

