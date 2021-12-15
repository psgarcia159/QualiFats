VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmGridRelatorio 
   Caption         =   "Detalhe"
   ClientHeight    =   7470
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   20925
   LinkTopic       =   "Form1"
   ScaleHeight     =   7470
   ScaleWidth      =   20925
   StartUpPosition =   3  'Windows Default
   Begin MSDataGridLib.DataGrid GrdTotais 
      Height          =   1575
      Left            =   120
      TabIndex        =   9
      Top             =   8160
      Width           =   20535
      _ExtentX        =   36221
      _ExtentY        =   2778
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox PictureLogo 
      BorderStyle     =   0  'None
      Height          =   2175
      Left            =   120
      Picture         =   "FrmGridRelatorio.frx":0000
      ScaleHeight     =   2175
      ScaleWidth      =   2175
      TabIndex        =   2
      Top             =   120
      Width           =   2175
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "Exportar para excel"
      Height          =   375
      Left            =   8280
      TabIndex        =   1
      Top             =   6960
      Width           =   3135
   End
   Begin MSDataGridLib.DataGrid GrdDados 
      Height          =   3735
      Left            =   120
      TabIndex        =   0
      Top             =   3000
      Width           =   20535
      _ExtentX        =   36221
      _ExtentY        =   6588
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   120
      Top             =   6960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblFiltro04 
      Caption         =   "Filtro"
      Height          =   495
      Left            =   9840
      TabIndex        =   8
      Top             =   1800
      Width           =   6855
   End
   Begin VB.Label lblQualidados 
      Caption         =   "QUALIDADOS C. E SISTEMAS LTDA SALVADOR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2640
      TabIndex        =   7
      Top             =   120
      Width           =   13815
   End
   Begin VB.Label lblFiltro03 
      Caption         =   "Filtro"
      Height          =   495
      Left            =   2640
      TabIndex        =   6
      Top             =   2160
      Width           =   6615
   End
   Begin VB.Label lblTitulo 
      Caption         =   "Titulo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2640
      TabIndex        =   5
      Top             =   840
      Width           =   13935
   End
   Begin VB.Label lblFiltro01 
      Caption         =   "Filtro"
      Height          =   255
      Left            =   2640
      TabIndex        =   4
      Top             =   1440
      Width           =   6615
   End
   Begin VB.Label lblFiltro02 
      Caption         =   "Filtro"
      Height          =   375
      Left            =   2640
      TabIndex        =   3
      Top             =   1800
      Width           =   6615
   End
End
Attribute VB_Name = "FrmGridRelatorio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim objExcel As Object
Dim ObjPasta As Object
Dim objFolha As Object

Dim tipoRelatorioRecebido As String

Dim RsResultado As New ADODB.Recordset


Private Sub CmdExportar_Click()
'tipoRelatorio = RelFaturamentoComp
'tipoRelatorio = RelFaturamentoEmissao

    If tipoRelatorioRecebido = "RelFaturamentoEmissao" Then
        Call Exportar_DatagridFaturamentoEmissao(GrdDados, GrdDados.ApproxCount)
    End If
    If tipoRelatorioRecebido = "RelFaturamentoComp" Then
        Call Exportar_DatagridFaturamentoComp(GrdDados, GrdDados.ApproxCount)
    End If
    
End Sub
Private Sub Exportar_DatagridFaturamentoEmissao(Datagrid As Datagrid, TotalLinhas As Long)
    Set XGR_RELATORIO = Nothing
    Dim XLO_COMANDO As New ADODB.Command
    Dim oXLApp As Object
    Dim oXLBook As Object
    Dim oXLSheet As Object
    Dim fld As ADODB.Field
    Dim camposExibidos As Integer
    
    camposExibidos = 28
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação Excel"
    DlgSalvar.Filter = "Arquivo de Exportação (*.xls)|*.xls"
    DlgSalvar.DefaultExt = ".xls"
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
        
    Set oXLApp = CreateObject("Excel.Application")
    If Dir(DlgSalvar.FileName) = "" Then
        Set oXLBook = oXLApp.Workbooks.Add
    Else
        Set oXLBook = oXLApp.Workbooks.Open(DlgSalvar.FileName)
    End If

    Screen.MousePointer = vbHourglass
    
    Set oXLSheet = oXLBook.Worksheets(1)
    
    oXLSheet.UsedRange.Clear
    
    oXLSheet.Range("A7:B7").MergeCells = True
    oXLSheet.Cells(7, 1).Value = "BOLETIM DE MEDIÇÃO"
    oXLSheet.Range("A7:B7").Font.Bold = True
    oXLSheet.Range("A7:B7").Interior.Color = RGB(255, 127, 0)
    oXLSheet.Range("A7:B7").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("A7:B7").Font.Size = 12
    oXLSheet.Range("A7:B7").Font.Color = RGB(255, 255, 255)
    
    oXLSheet.Range("C7:I7").MergeCells = True
    
    oXLSheet.Cells(7, 10).Value = "RETENÇÃO IMPOSTOS"
    oXLSheet.Cells(7, 22).Value = "PROVISÃO IMPOSTOS S/ NF"
    
    oXLSheet.Range("J7:O7").Font.Bold = True
    oXLSheet.Range("J7:O7").Interior.Color = RGB(153, 51, 102)
    oXLSheet.Range("J7:O7").MergeCells = True
    oXLSheet.Range("J7:O7").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("J7:O7").Font.Size = 12
    oXLSheet.Range("J7:O7").Font.Color = RGB(255, 255, 255)

    oXLSheet.Range("P7:U7").MergeCells = True

    oXLSheet.Range("AA7:V7").Font.Bold = True
    oXLSheet.Range("AA7:V7").Interior.Color = RGB(77, 220, 227)
    oXLSheet.Range("AA7:V7").MergeCells = True
    oXLSheet.Range("AA7:V7").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("AA7:V7").Font.Size = 12
    oXLSheet.Range("AA7:V7").Font.Color = RGB(255, 255, 255)


    ' *************** CELULA PARA IMAGEM *****************************************************
    Dim msotrue
    With oXLBook.ActiveSheet.Pictures.Insert(App.Path & "\qualidados144x144.jpg")
        With .ShapeRange
            .LockAspectRatio = msotrue
            .Width = 45
            .Height = 20
        End With
        .Left = oXLBook.ActiveSheet.Range("a1").Left
        .Top = oXLBook.ActiveSheet.Range("a1").Top
        .Placement = 1
    End With
    oXLSheet.Range("A1:A6").MergeCells = True
    ' ****************************************************************************************
    ' ************** FIXO NOME DA QUALIDADOS ***********************************************
    oXLSheet.Cells(1, 2).Value = "QUALIDADOS C. E SISTEMAS LTDA SALVADOR"  ' LINHA,COLUNA
    oXLSheet.Range("B1:P1").Font.Size = 24
    oXLSheet.Range("B1:P1").MergeCells = True
    ' **************************************************************************************
    ' ************** TITULO DO RELATORIO ***************************************************
    oXLSheet.Cells(2, 2).Value = FrmGridRelatorio.lblTitulo.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B2:P2").Font.Size = 18
    oXLSheet.Range("B2:P2").Font.Bold = True
    oXLSheet.Range("B2:P2").MergeCells = True
    ' **************************************************************************************
    ' ************* FILTRO DO RELATORIO ****************************************************
    oXLSheet.Cells(3, 2).Value = FrmGridRelatorio.lblFiltro01.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B3:P3").Font.Size = 10
    oXLSheet.Range("B3:P3").MergeCells = True
    
    oXLSheet.Cells(4, 2).Value = FrmGridRelatorio.lblFiltro02.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B4:P4").Font.Size = 10
    oXLSheet.Range("B4:P4").MergeCells = True
    
    oXLSheet.Cells(5, 2).Value = FrmGridRelatorio.lblFiltro03.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B5:P5").Font.Size = 10
    oXLSheet.Range("B5:P5").MergeCells = True

    oXLSheet.Cells(6, 2).Value = FrmGridRelatorio.lblFiltro04.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B6:P6").Font.Size = 10
    oXLSheet.Range("B6:P6").MergeCells = True
    ' **************************************************************************************


'    oXLSheet.Range("O1:U1").Font.Bold = True
'    oXLSheet.Range("O1:U1").Interior.Color = RGB(247, 212, 165)
'    oXLSheet.Range("O1:U1").MergeCells = True
'    oXLSheet.Range("O1:U1").HorizontalAlignment = Excel.Constants.xlCenter
'    oXLSheet.Range("O1:U1").Font.Size = 12

    oXLSheet.Cells(8, 1).Value = "N° DOC / BM"
    oXLSheet.Cells(8, 2).Value = "MÊS EXECUÇÃO SERVIÇO"
    oXLSheet.Cells(8, 3).Value = "N° DOC"
    oXLSheet.Cells(8, 4).Value = "DATA EMISSÃO"
    oXLSheet.Cells(8, 5).Value = "RAZÃO SOCIAL"
    oXLSheet.Cells(8, 6).Value = "CENTRO DE CUSTO"
    oXLSheet.Cells(8, 7).Value = "HISTÓRICO"
    oXLSheet.Cells(8, 8).Value = "STATUS"
    oXLSheet.Cells(8, 9).Value = "VALOR R$"
    oXLSheet.Cells(8, 10).Value = "ISS RETIDO"
    oXLSheet.Cells(8, 11).Value = "PIS RETIDO"
    oXLSheet.Cells(8, 12).Value = "COFINS RETIDO"
    oXLSheet.Cells(8, 13).Value = "IR RETIDO"
    oXLSheet.Cells(8, 14).Value = "CSLL RETIDO"
    oXLSheet.Cells(8, 15).Value = "INSS RETIDO"
    oXLSheet.Cells(8, 16).Value = "TOTAL RETENÇÕES IMPOSTOS"
    oXLSheet.Cells(8, 17).Value = "OUTROS DESCONTOS"
    oXLSheet.Cells(8, 18).Value = "RETENÇÃO GARANTIA CONTRATUAL"
    oXLSheet.Cells(8, 19).Value = "VALOR LÍQUIDO"
    oXLSheet.Cells(8, 20).Value = "VENCIMENTO DA NF"
    oXLSheet.Cells(8, 21).Value = "DATA RECEBIMENTO"
    oXLSheet.Cells(8, 22).Value = "PROVISÃO ISS"
    oXLSheet.Cells(8, 23).Value = "PROVISÃO PIS"
    oXLSheet.Cells(8, 24).Value = "PROVISÃO COFINS"
    oXLSheet.Cells(8, 25).Value = "PROVISÃO IR"
    oXLSheet.Cells(8, 26).Value = "PROVISÃO CSLL"
    oXLSheet.Cells(8, 27).Value = "PROVISÃO INSS"
    oXLSheet.Cells(8, 28).Value = "RECEITA LÍQUIDA"
    oXLSheet.Cells(8, 29).Value = ""
    
    
    oXLSheet.Range("A8:AB8").Font.Bold = True
    oXLSheet.Range("A8:AB8").Interior.Color = RGB(235, 229, 229)
    
    Dim item As Integer
    Dim row As Integer

    Dim totValor As Double
    Dim totIssRetido As Double
    Dim totPisRetido As Double
    Dim totCofinsRetido As Double
    Dim totIrpfRetido As Double
    Dim totCsllRetido As Double
    Dim totInssRetido As Double
    
    Dim totOutroRetido As Double
    
    Dim totLiquidoRecebido As Double
    Dim totRetencao As Double
    Dim totRetencaoGarantia As Double
        
    Dim totIssProvisao As Double
    Dim totPisProvisao As Double
    Dim totCofinsProvisao As Double
    Dim totIrpfProvisao As Double
    Dim totCsllProvisao As Double
    Dim totInssProvisao As Double
        
    Dim totReceitaLiquida As Double
        
        
    totValor = 0
    totIssRetido = 0
    totInssRetido = 0
    totPisRetido = 0
    totCofinsRetido = 0
    totCsllRetido = 0
    totIrpfRetido = 0
    totRetencao = 0
    totOutroRetido = 0
    totRetencaoGarantia = 0
    totLiquidoRecebido = 0
    
    totIssProvisao = 0
    totInssProvisao = 0
    totPisProvisao = 0
    totCofinsProvisao = 0
    totCsllProvisao = 0
    totIrpfProvisao = 0
    totReceitaLiquida = 0

    item = 1
    row = 9
    RsResultado.MoveFirst   'Posiciona no primeiro registro do recordset
    While Not RsResultado.EOF
        For Each fld In RsResultado.Fields ' Para cada registro do recordset Carregar item do XML
            If item = 9 Then
                totValor = totValor + fld.Value
            End If
            If item = 10 Then
                totIssRetido = totIssRetido + fld.Value
            End If
            If item = 11 Then
                totPisRetido = totPisRetido + fld.Value
            End If
            If item = 12 Then
                totCofinsRetido = totCofinsRetido + fld.Value
            End If
            If item = 13 Then
                totIrpfRetido = totIrpfRetido + fld.Value
            End If
            If item = 14 Then
                totCsllRetido = totCsllRetido + fld.Value
            End If
            If item = 15 Then
                totInssRetido = totInssRetido + fld.Value
            End If
            If item = 16 Then
                totRetencao = totRetencao + fld.Value
            End If
            
            
            If item = 17 Then
                totOutroRetido = totOutroRetido + fld.Value
            End If
            If item = 18 Then
                totRetencaoGarantia = totRetencaoGarantia + fld.Value
            End If
            If item = 19 Then
                totLiquidoRecebido = totLiquidoRecebido + fld.Value
            End If
            
            If item = 22 Then
                totIssProvisao = totIssProvisao + fld.Value
            End If
            If item = 23 Then
                totPisProvisao = totPisProvisao + fld.Value
            End If
            If item = 24 Then
                totCofinsProvisao = totCofinsProvisao + fld.Value
            End If
            If item = 25 Then
                totIrpfProvisao = totIrpfProvisao + fld.Value
            End If
            If item = 26 Then
                totCsllProvisao = totCsllProvisao + fld.Value
            End If
            If item = 27 Then
                totInssProvisao = totInssProvisao + fld.Value
            End If
            If item = 28 Then
                totReceitaLiquida = totReceitaLiquida + fld.Value
            End If
            
            If item <= camposExibidos Then  '  Ultimo campo do registro foi utilizado apenas para executar Order By
                If item = 6 Then ' EVITAR QUE EXCEL TRATE CENTRO DE CUSTO COMO NUMERICO
                    Dim aux As String
                    aux = fld.Value
                    strTest = Mid$(aux, 1, 2) & " " & Mid$(aux, 4, 5)
                    oXLSheet.Cells(row, item).Value = strTest
                Else
                    oXLSheet.Cells(row, item).Value = fld.Value
                End If
            End If
            item = item + 1
        Next
        item = 1
        row = row + 1
        RsResultado.MoveNext 'Move-se para o próximo registro do recordset
    Wend
    ' Totais
    row = row + 1
    oXLSheet.Cells(row, 8).Value = "Total Geral"
    oXLSheet.Cells(row, 9).Value = totValor
    oXLSheet.Cells(row, 10).Value = totIssRetido
    oXLSheet.Cells(row, 11).Value = totPisRetido
    oXLSheet.Cells(row, 12).Value = totCofinsRetido
    oXLSheet.Cells(row, 13).Value = totIrpfRetido
    oXLSheet.Cells(row, 14).Value = totCsllRetido
    oXLSheet.Cells(row, 15).Value = totInssRetido
    oXLSheet.Cells(row, 16).Value = totRetencao
    oXLSheet.Cells(row, 17).Value = totOutroRetido
    oXLSheet.Cells(row, 18).Value = totRetencaoGarantia
    oXLSheet.Cells(row, 19).Value = totLiquidoRecebido
    oXLSheet.Cells(row, 22).Value = totIssProvisao
    oXLSheet.Cells(row, 23).Value = totPisProvisao
    oXLSheet.Cells(row, 24).Value = totCofinsProvisao
    oXLSheet.Cells(row, 25).Value = totIrpfProvisao
    oXLSheet.Cells(row, 26).Value = totCsllProvisao
    oXLSheet.Cells(row, 27).Value = totInssProvisao
    oXLSheet.Cells(row, 28).Value = totReceitaLiquida

    RsResultado.Close

'    oXLSheet.Range("A2:U2").HorizontalAlignment = Excel.Constants.xlCenter
'    oXLSheet.Range("D" & row & ":D3").HorizontalAlignment = Excel.Constants.xlCenter
    'oXLSheet.Range("F" & row & ":F8").NumberFormat = "@" ' Formatar casas decimais e ponto de milhar da coluna F ate coluna N na linha 3
    oXLSheet.Range("S" & row & ":I8").NumberFormat = "###,##0.00" ' Formatar casas decimais e ponto de milhar da coluna F ate coluna N na linha 3
    oXLSheet.Range("AB" & row & ":V8").NumberFormat = "###,##0.00" ' Formatar casas decimais e ponto de milhar da coluna F ate coluna N na linha 3
    oXLSheet.Range("AB" & row - 1 & ":A1").Borders.LineStyle = xlContinuous
    oXLSheet.Range("AB" & row - 1 & ":A1").Font.Name = "Arial"
    oXLSheet.Range("A:AB").Columns.AutoFit ' Corrigir tamanho das colunas pelos campos apenas das colunas com valores
    'oXLSheet.Cells(1, 1).ColumnWidth = 300
    oXLBook.SaveAs DlgSalvar.FileName
    oXLBook.Close SaveChanges:=False
    oXLApp.Quit
  
    Screen.MousePointer = Default
    
    MsgBox "Exportação Realizada com Sucesso!", vbInformation, "Informação"
    
    Unload Me
    
End Sub
Private Sub Exportar_DatagridFaturamentoComp(Datagrid As Datagrid, TotalLinhas As Long)
    Set XGR_RELATORIO = Nothing
    Dim XLO_COMANDO As New ADODB.Command
    Dim oXLApp As Object
    Dim oXLBook As Object
    Dim oXLSheet As Object
    Dim fld As ADODB.Field
    Dim camposExibidos As Integer
    
    camposExibidos = 28
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação Excel"
    DlgSalvar.Filter = "Arquivo de Exportação (*.xls)|*.xls"
    DlgSalvar.DefaultExt = ".xls"
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
        
    Set oXLApp = CreateObject("Excel.Application")
    If Dir(DlgSalvar.FileName) = "" Then
        Set oXLBook = oXLApp.Workbooks.Add
    Else
        Set oXLBook = oXLApp.Workbooks.Open(DlgSalvar.FileName)
    End If

    Screen.MousePointer = vbHourglass
    
    Set oXLSheet = oXLBook.Worksheets(1)
    
    oXLSheet.UsedRange.Clear
    
    oXLSheet.Range("A7:B7").MergeCells = True
    oXLSheet.Cells(7, 1).Value = "BOLETIM DE MEDIÇÃO"
    oXLSheet.Range("A7:B7").Font.Bold = True
    oXLSheet.Range("A7:B7").Interior.Color = RGB(255, 127, 0)
    oXLSheet.Range("A7:B7").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("A7:B7").Font.Size = 12
    oXLSheet.Range("A7:B7").Font.Color = RGB(255, 255, 255)
    
    oXLSheet.Range("C7:I7").MergeCells = True
    
    oXLSheet.Cells(7, 10).Value = "RETENÇÃO IMPOSTOS"
    oXLSheet.Cells(7, 22).Value = "PROVISÃO IMPOSTOS S/ NF"
    
    oXLSheet.Range("J7:O7").Font.Bold = True
    oXLSheet.Range("J7:O7").Interior.Color = RGB(153, 51, 102)
    oXLSheet.Range("J7:O7").MergeCells = True
    oXLSheet.Range("J7:O7").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("J7:O7").Font.Size = 12
    oXLSheet.Range("J7:O7").Font.Color = RGB(255, 255, 255)

    oXLSheet.Range("P7:U7").MergeCells = True

    oXLSheet.Range("AA7:V7").Font.Bold = True
    oXLSheet.Range("AA7:V7").Interior.Color = RGB(77, 220, 227)
    oXLSheet.Range("AA7:V7").MergeCells = True
    oXLSheet.Range("AA7:V7").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("AA7:V7").Font.Size = 12
    oXLSheet.Range("AA7:V7").Font.Color = RGB(255, 255, 255)


    ' *************** CELULA PARA IMAGEM *****************************************************
    Dim msotrue
    With oXLBook.ActiveSheet.Pictures.Insert(App.Path & "\qualidados144x144.jpg")
        With .ShapeRange
            .LockAspectRatio = msotrue
            .Width = 45
            .Height = 20
        End With
        .Left = oXLBook.ActiveSheet.Range("a1").Left
        .Top = oXLBook.ActiveSheet.Range("a1").Top
        .Placement = 1
    End With
    oXLSheet.Range("A1:A6").MergeCells = True
    ' ****************************************************************************************
    ' ************** FIXO NOME DA QUALIDADOS ***********************************************
    oXLSheet.Cells(1, 2).Value = "QUALIDADOS C. E SISTEMAS LTDA SALVADOR"  ' LINHA,COLUNA
    oXLSheet.Range("B1:P1").Font.Size = 24
    oXLSheet.Range("B1:P1").MergeCells = True
    ' **************************************************************************************
    ' ************** TITULO DO RELATORIO ***************************************************
    oXLSheet.Cells(2, 2).Value = FrmGridRelatorio.lblTitulo.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B2:P2").Font.Size = 18
    oXLSheet.Range("B2:P2").Font.Bold = True
    oXLSheet.Range("B2:P2").MergeCells = True
    ' **************************************************************************************
    ' ************* FILTRO DO RELATORIO ****************************************************
    oXLSheet.Cells(3, 2).Value = FrmGridRelatorio.lblFiltro01.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B3:P3").Font.Size = 10
    oXLSheet.Range("B3:P3").MergeCells = True
    
    oXLSheet.Cells(4, 2).Value = FrmGridRelatorio.lblFiltro02.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B4:P4").Font.Size = 10
    oXLSheet.Range("B4:P4").MergeCells = True
    
    oXLSheet.Cells(5, 2).Value = FrmGridRelatorio.lblFiltro03.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B5:P5").Font.Size = 10
    oXLSheet.Range("B5:P5").MergeCells = True

    oXLSheet.Cells(6, 2).Value = FrmGridRelatorio.lblFiltro04.Caption  ' LINHA,COLUNA
    oXLSheet.Range("B6:P6").Font.Size = 10
    oXLSheet.Range("B6:P6").MergeCells = True
    ' **************************************************************************************


'    oXLSheet.Range("O1:U1").Font.Bold = True
'    oXLSheet.Range("O1:U1").Interior.Color = RGB(247, 212, 165)
'    oXLSheet.Range("O1:U1").MergeCells = True
'    oXLSheet.Range("O1:U1").HorizontalAlignment = Excel.Constants.xlCenter
'    oXLSheet.Range("O1:U1").Font.Size = 12

    oXLSheet.Cells(8, 1).Value = "N° DOC / BM"
    oXLSheet.Cells(8, 2).Value = "MÊS EXECUÇÃO SERVIÇO"
    oXLSheet.Cells(8, 3).Value = "N° DOC"
    oXLSheet.Cells(8, 4).Value = "DATA COMPETÊNCIA"
    oXLSheet.Cells(8, 5).Value = "RAZÃO SOCIAL"
    oXLSheet.Cells(8, 6).Value = "CENTRO DE CUSTO"
    oXLSheet.Cells(8, 7).Value = "HISTÓRICO"
    oXLSheet.Cells(8, 8).Value = "STATUS"
    oXLSheet.Cells(8, 9).Value = "VALOR R$"
    oXLSheet.Cells(8, 10).Value = "ISS RETIDO"
    oXLSheet.Cells(8, 11).Value = "PIS RETIDO"
    oXLSheet.Cells(8, 12).Value = "COFINS RETIDO"
    oXLSheet.Cells(8, 13).Value = "IR RETIDO"
    oXLSheet.Cells(8, 14).Value = "CSLL RETIDO"
    oXLSheet.Cells(8, 15).Value = "INSS RETIDO"
    oXLSheet.Cells(8, 16).Value = "TOTAL RETENÇÕES IMPOSTOS"
    oXLSheet.Cells(8, 17).Value = "OUTROS DESCONTOS"
    oXLSheet.Cells(8, 18).Value = "RETENÇÃO GARANTIA CONTRATUAL"
    oXLSheet.Cells(8, 19).Value = "VALOR LÍQUIDO"
    oXLSheet.Cells(8, 20).Value = "VENCIMENTO DA NF"
    oXLSheet.Cells(8, 21).Value = "DATA RECEBIMENTO"
    oXLSheet.Cells(8, 22).Value = "PROVISÃO ISS"
    oXLSheet.Cells(8, 23).Value = "PROVISÃO PIS"
    oXLSheet.Cells(8, 24).Value = "PROVISÃO COFINS"
    oXLSheet.Cells(8, 25).Value = "PROVISÃO IR"
    oXLSheet.Cells(8, 26).Value = "PROVISÃO CSLL"
    oXLSheet.Cells(8, 27).Value = "PROVISÃO INSS"
    oXLSheet.Cells(8, 28).Value = "RECEITA LÍQUIDA"
    oXLSheet.Cells(8, 29).Value = ""
    
    
    oXLSheet.Range("A8:AB8").Font.Bold = True
    oXLSheet.Range("A8:AB8").Interior.Color = RGB(235, 229, 229)
    
    Dim item As Integer
    Dim row As Integer

    Dim totValor As Double
    Dim totIssRetido As Double
    Dim totPisRetido As Double
    Dim totCofinsRetido As Double
    Dim totIrpfRetido As Double
    Dim totCsllRetido As Double
    Dim totInssRetido As Double
    
    Dim totOutroRetido As Double
    
    Dim totLiquidoRecebido As Double
    Dim totRetencao As Double
    Dim totRetencaoGarantia As Double
        
    Dim totIssProvisao As Double
    Dim totPisProvisao As Double
    Dim totCofinsProvisao As Double
    Dim totIrpfProvisao As Double
    Dim totCsllProvisao As Double
    Dim totInssProvisao As Double
        
    Dim totReceitaLiquida As Double
        
        
    totValor = 0
    totIssRetido = 0
    totInssRetido = 0
    totPisRetido = 0
    totCofinsRetido = 0
    totCsllRetido = 0
    totIrpfRetido = 0
    totRetencao = 0
    totOutroRetido = 0
    totRetencaoGarantia = 0
    totLiquidoRecebido = 0
    
    totIssProvisao = 0
    totInssProvisao = 0
    totPisProvisao = 0
    totCofinsProvisao = 0
    totCsllProvisao = 0
    totIrpfProvisao = 0
    totReceitaLiquida = 0

    item = 1
    row = 9
    RsResultado.MoveFirst   'Posiciona no primeiro registro do recordset
    While Not RsResultado.EOF
        For Each fld In RsResultado.Fields ' Para cada registro do recordset Carregar item do XML
            If item = 9 Then
                totValor = totValor + fld.Value
            End If
            If item = 10 Then
                totIssRetido = totIssRetido + fld.Value
            End If
            If item = 11 Then
                totPisRetido = totPisRetido + fld.Value
            End If
            If item = 12 Then
                totCofinsRetido = totCofinsRetido + fld.Value
            End If
            If item = 13 Then
                totIrpfRetido = totIrpfRetido + fld.Value
            End If
            If item = 14 Then
                totCsllRetido = totCsllRetido + fld.Value
            End If
            If item = 15 Then
                totInssRetido = totInssRetido + fld.Value
            End If
            If item = 16 Then
                totRetencao = totRetencao + fld.Value
            End If
            
            
            If item = 17 Then
                totOutroRetido = totOutroRetido + fld.Value
            End If
            If item = 18 Then
                totRetencaoGarantia = totRetencaoGarantia + fld.Value
            End If
            If item = 19 Then
                totLiquidoRecebido = totLiquidoRecebido + fld.Value
            End If
            
            If item = 22 Then
                totIssProvisao = totIssProvisao + fld.Value
            End If
            If item = 23 Then
                totPisProvisao = totPisProvisao + fld.Value
            End If
            If item = 24 Then
                totCofinsProvisao = totCofinsProvisao + fld.Value
            End If
            If item = 25 Then
                totIrpfProvisao = totIrpfProvisao + fld.Value
            End If
            If item = 26 Then
                totCsllProvisao = totCsllProvisao + fld.Value
            End If
            If item = 27 Then
                totInssProvisao = totInssProvisao + fld.Value
            End If
            If item = 28 Then
                totReceitaLiquida = totReceitaLiquida + fld.Value
            End If

            If item <= camposExibidos Then  '  Ultimo campo do registro foi utilizado apenas para executar Order By
                If item = 6 Then ' EVITAR QUE EXCEL TRATE CENTRO DE CUSTO COMO NUMERICO
                    Dim aux As String
                    aux = fld.Value
                    strTest = Mid$(aux, 1, 2) & " " & Mid$(aux, 4, 5)
                    oXLSheet.Cells(row, item).Value = strTest
                Else
                    oXLSheet.Cells(row, item).Value = fld.Value
                End If
            End If
            item = item + 1
        Next
        item = 1
        row = row + 1
        RsResultado.MoveNext 'Move-se para o próximo registro do recordset
    Wend
    ' Totais
    row = row + 1
    oXLSheet.Cells(row, 8).Value = "Total Geral"
    oXLSheet.Cells(row, 9).Value = totValor
    oXLSheet.Cells(row, 10).Value = totIssRetido
    oXLSheet.Cells(row, 11).Value = totPisRetido
    oXLSheet.Cells(row, 12).Value = totCofinsRetido
    oXLSheet.Cells(row, 13).Value = totIrpfRetido
    oXLSheet.Cells(row, 14).Value = totCsllRetido
    oXLSheet.Cells(row, 15).Value = totInssRetido
    oXLSheet.Cells(row, 16).Value = totRetencao
    oXLSheet.Cells(row, 17).Value = totOutroRetido
    oXLSheet.Cells(row, 18).Value = totRetencaoGarantia
    oXLSheet.Cells(row, 19).Value = totLiquidoRecebido
    oXLSheet.Cells(row, 22).Value = totIssProvisao
    oXLSheet.Cells(row, 23).Value = totPisProvisao
    oXLSheet.Cells(row, 24).Value = totCofinsProvisao
    oXLSheet.Cells(row, 25).Value = totIrpfProvisao
    oXLSheet.Cells(row, 26).Value = totCsllProvisao
    oXLSheet.Cells(row, 27).Value = totInssProvisao
    oXLSheet.Cells(row, 28).Value = totReceitaLiquida

    RsResultado.Close

'    oXLSheet.Range("A2:U2").HorizontalAlignment = Excel.Constants.xlCenter
'    oXLSheet.Range("D" & row & ":D3").HorizontalAlignment = Excel.Constants.xlCenter
    oXLSheet.Range("S" & row & ":I8").NumberFormat = "###,##0.00" ' Formatar casas decimais e ponto de milhar da coluna F ate coluna N na linha 3
    oXLSheet.Range("AB" & row & ":V8").NumberFormat = "###,##0.00" ' Formatar casas decimais e ponto de milhar da coluna F ate coluna N na linha 3
    oXLSheet.Range("AB" & row - 1 & ":A1").Borders.LineStyle = xlContinuous
    oXLSheet.Range("AB" & row - 1 & ":A1").Font.Name = "Arial"
    oXLSheet.Range("A:AB").Columns.AutoFit ' Corrigir tamanho das colunas pelos campos apenas das colunas com valores
    'oXLSheet.Cells(1, 1).ColumnWidth = 300
    oXLBook.SaveAs DlgSalvar.FileName
    oXLBook.Close SaveChanges:=False
    oXLApp.Quit
  
    Screen.MousePointer = Default
    
    MsgBox "Exportação Realizada com Sucesso!", vbInformation, "Informação"
    
    Unload Me
End Sub


Public Sub SubGridDataSource_Subrelatorios(XLO_RSRELATORIO As ADODB.Recordset, tipoRelatorio As String)
   Dim xmlAuxiliar As ADODB.Stream

    tipoRelatorioRecebido = tipoRelatorio

   ' Carrega Recordset em um ADO Stream
   Set xmlAuxiliar = New ADODB.Stream
   xmlAuxiliar.Open
   XLO_RSRELATORIO.Save xmlAuxiliar, adPersistXML
   ' Carrega o Recordset Local baseado no recordset inicial(via Stream)
   Set RsResultado = New ADODB.Recordset
   RsResultado.Open xmlAuxiliar
   ' Atribuir recordset pata Grid da tela
   Set GrdDados.DataSource = RsResultado
   ' Formatar cabeçalho do Grid
    If tipoRelatorioRecebido = "RelFaturamentoEmissao" Then
        FormatoGrid_FaturamentoEmissao RsResultado
    End If
    If tipoRelatorioRecebido = "RelFaturamentoComp" Then
        FormatoGrid_FaturamentoComp RsResultado
    End If
   ' Exibir  Grid
   FrmGridRelatorio.Show
   
End Sub

Sub FormatoGrid_FaturamentoEmissao(XLO_RSRELATORIO As ADODB.Recordset)
    With XLO_RSRELATORIO
        If .BOF Or .EOF Then Exit Sub
        GrdDados.Columns(0).Width = 2500
        GrdDados.Columns(1).Width = 2500
        GrdDados.Columns(2).Width = 2500
        GrdDados.Columns(3).Width = 2500
        GrdDados.Columns(4).Width = 6150
        GrdDados.Columns(5).Width = 2500
        GrdDados.Columns(6).Width = 6150
        GrdDados.Columns(7).Width = 2500
        GrdDados.Columns(8).Width = 2500
        GrdDados.Columns(9).Width = 2500
        GrdDados.Columns(10).Width = 2500
        GrdDados.Columns(11).Width = 2500
        GrdDados.Columns(12).Width = 2500
        GrdDados.Columns(13).Width = 2500
        GrdDados.Columns(14).Width = 2500
        GrdDados.Columns(15).Width = 2500
        GrdDados.Columns(16).Width = 2500
        GrdDados.Columns(17).Width = 3000
        GrdDados.Columns(18).Width = 2500
        GrdDados.Columns(19).Width = 2500
        GrdDados.Columns(20).Width = 2500
        GrdDados.Columns(21).Width = 2500
        GrdDados.Columns(22).Width = 2500
        GrdDados.Columns(23).Width = 2500
        GrdDados.Columns(24).Width = 2500
        GrdDados.Columns(25).Width = 2500
        GrdDados.Columns(26).Width = 2500
        GrdDados.Columns(27).Width = 2500
        GrdDados.Columns(28).Width = 0
        
        GrdDados.Columns(0).Caption = "N° DOC / BM"
        GrdDados.Columns(1).Caption = "MÊS EXECUÇÃO SERVIÇO"
        GrdDados.Columns(2).Caption = "N° DOC"
        GrdDados.Columns(3).Caption = "DATA EMISSÃO"
        GrdDados.Columns(4).Caption = "RAZÃO SOCIAL"
        GrdDados.Columns(5).Caption = "CENTRO DE CUSTO"
        GrdDados.Columns(6).Caption = "HISTÓRICO"
        GrdDados.Columns(7).Caption = "STATUS"
        GrdDados.Columns(8).Caption = "VALOR R$"
        GrdDados.Columns(9).Caption = "ISS RETIDO"
        GrdDados.Columns(10).Caption = "PIS RETIDO"
        GrdDados.Columns(11).Caption = "COFINS RETIDO"
        GrdDados.Columns(12).Caption = "IR RETIDO"
        GrdDados.Columns(13).Caption = "CSLL RETIDO"
        GrdDados.Columns(14).Caption = "INSS RETIDO"
        GrdDados.Columns(15).Caption = "TOTAL RETENÇÕES IMPOSTOS"
        GrdDados.Columns(16).Caption = "OUTROS DESCONTOS"
        GrdDados.Columns(17).Caption = "RETENÇÃO GARANTIA CONTRATUAL"
        GrdDados.Columns(18).Caption = "VALOR LÍQUIDO"
        GrdDados.Columns(19).Caption = "VENCIMENTO DA NF"
        GrdDados.Columns(20).Caption = "DATA RECEBIMENTO"
        GrdDados.Columns(21).Caption = "PROVISÃO ISS"
        GrdDados.Columns(22).Caption = "PROVISÃO PIS"
        GrdDados.Columns(23).Caption = "PROVISÃO COFINS"
        GrdDados.Columns(24).Caption = "PROVISÃO IR"
        GrdDados.Columns(25).Caption = "PROVISÃO CSLL"
        GrdDados.Columns(26).Caption = "PROVISÃO INSS"
        GrdDados.Columns(27).Caption = "RECEITA LÍQUIDA"
    End With
End Sub
Sub FormatoGrid_FaturamentoComp(XLO_RSRELATORIO As ADODB.Recordset)
    With XLO_RSRELATORIO
        If .BOF Or .EOF Then Exit Sub
        GrdDados.Columns(0).Width = 2500
        GrdDados.Columns(1).Width = 2500
        GrdDados.Columns(2).Width = 2500
        GrdDados.Columns(3).Width = 2500
        GrdDados.Columns(4).Width = 6150
        GrdDados.Columns(5).Width = 2500
        GrdDados.Columns(6).Width = 6150
        GrdDados.Columns(7).Width = 2500
        GrdDados.Columns(8).Width = 2500
        GrdDados.Columns(9).Width = 2500
        GrdDados.Columns(10).Width = 2500
        GrdDados.Columns(11).Width = 2500
        GrdDados.Columns(12).Width = 2500
        GrdDados.Columns(13).Width = 2500
        GrdDados.Columns(14).Width = 2500
        GrdDados.Columns(15).Width = 2500
        GrdDados.Columns(16).Width = 2500
        GrdDados.Columns(17).Width = 3000
        GrdDados.Columns(18).Width = 2500
        GrdDados.Columns(19).Width = 2500
        GrdDados.Columns(20).Width = 2500
        GrdDados.Columns(21).Width = 2500
        GrdDados.Columns(22).Width = 2500
        GrdDados.Columns(23).Width = 2500
        GrdDados.Columns(24).Width = 2500
        GrdDados.Columns(25).Width = 2500
        GrdDados.Columns(26).Width = 2500
        GrdDados.Columns(27).Width = 2500
        GrdDados.Columns(28).Width = 0
        
        GrdDados.Columns(0).Caption = "N° DOC / BM"
        GrdDados.Columns(1).Caption = "MÊS EXECUÇÃO SERVIÇO"
        GrdDados.Columns(2).Caption = "N° DOC"
        GrdDados.Columns(3).Caption = "DATA COMPETÊNCIA"
        GrdDados.Columns(4).Caption = "RAZÃO SOCIAL"
        GrdDados.Columns(5).Caption = "CENTRO DE CUSTO"
        GrdDados.Columns(6).Caption = "HISTÓRICO"
        GrdDados.Columns(7).Caption = "STATUS"
        GrdDados.Columns(8).Caption = "VALOR R$"
        GrdDados.Columns(9).Caption = "ISS RETIDO"
        GrdDados.Columns(10).Caption = "PIS RETIDO"
        GrdDados.Columns(11).Caption = "COFINS RETIDO"
        GrdDados.Columns(12).Caption = "IR RETIDO"
        GrdDados.Columns(13).Caption = "CSLL RETIDO"
        GrdDados.Columns(14).Caption = "INSS RETIDO"
        GrdDados.Columns(15).Caption = "TOTAL RETENÇÕES IMPOSTOS"
        GrdDados.Columns(16).Caption = "OUTROS DESCONTOS"
        GrdDados.Columns(17).Caption = "RETENÇÃO GARANTIA CONTRATUAL"
        GrdDados.Columns(18).Caption = "VALOR LÍQUIDO"
        GrdDados.Columns(19).Caption = "VENCIMENTO DA NF"
        GrdDados.Columns(20).Caption = "DATA RECEBIMENTO"
        GrdDados.Columns(21).Caption = "PROVISÃO ISS"
        GrdDados.Columns(22).Caption = "PROVISÃO PIS"
        GrdDados.Columns(23).Caption = "PROVISÃO COFINS"
        GrdDados.Columns(24).Caption = "PROVISÃO IR"
        GrdDados.Columns(25).Caption = "PROVISÃO CSLL"
        GrdDados.Columns(26).Caption = "PROVISÃO INSS"
        GrdDados.Columns(27).Caption = "RECEITA LÍQUIDA"
    End With
End Sub


Private Sub Exportar_DatagridTESTE(Datagrid As Datagrid, TotalLinhas As Long)

    On Error GoTo MensagemDeErro
    ' Exibir icone de espera
    Me.MousePointer = vbHourglass
    ' Verifica total de linha
    If TotalLinhas = 0 Then
        MsgBox "Resultado da pesquisa vazia"
        Exit Sub
    Else
    
        ' Criar o objeto para gerar excel
        Set objExcel = CreateObject("Excel.Aplication")
        ' Criar a pasta para trabalhar
        Set ObjPasta = objExcel.Workbooks.Open(App.Path & "\PastaExcel.xls")
        ' Informa a folha do excel
        Set objFolha = objExcel.ActiveSheet
        ' inicializa coluna
        coluna = 0
        ' Percorrer colunas do Datagrid
        totalColunas = GrdDados.Columns.Count - 1   ' alinhar com primeiro indice das colunas que é zero
        For x = 0 To totalColunas
            If GrdDados.Columns(x).Visible Then
                coluna = coluna + 1
                ' obter titulo da coluna
                objFolha.Cells(1, coluna) = GrdDados.Columns(x).Caption
                ' Percorrer linhas do Datagrid
                For y = 0 To TotalLinhas
                    ' atribuir valor da celula
                    objFolha.Cells(y + 2, coluna) = GrdDados.Columns(x).CellValue(GrdDados.GetBookmark(y))
                Next
            End If
        Next
        ' Carregar Excel
        objExcel.Visible = True
        
        ' Formatar cabeçalho
        With objFolha
            .Rows(1).Fon.Bold = True    ' negrito
            .Rows(1).Font.Color = vbRed ' cor vermelha
            .Columns("A:Z").AutoFit     ' ajustar tamanho das colunas
        End With
    End If
                    
    ' Limpa variaveis
    objExcel = Nothing
    ObjPasta = Nothing
    objFolha = Nothing
    ' retorna padrao do mouse
    Me.MousePointer = vbDefault
        
' controle de erro
MensagemDeErro:
    MsgBox Err.Description, vbCritical, Err.Number
    
On Error Resume Next
    ' Limpa variaveis
    objExcel = Nothing
    ObjPasta = Nothing
    objFolha = Nothing
    ' retorna padrao do mouse
    Me.MousePointer = vbDefault

End Sub


