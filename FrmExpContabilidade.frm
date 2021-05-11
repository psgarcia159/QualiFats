VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExpContabilidade 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportação para Contabilidade"
   ClientHeight    =   1890
   ClientLeft      =   2520
   ClientTop       =   3435
   ClientWidth     =   5085
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmExpContabilidade.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1890
   ScaleWidth      =   5085
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar"
      Height          =   345
      Left            =   2850
      TabIndex        =   4
      Top             =   1500
      Width           =   1020
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   3960
      TabIndex        =   3
      Top             =   1500
      Width           =   1020
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   " Período de Lançamento: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   105
      TabIndex        =   0
      Top             =   645
      Width           =   4875
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   885
         TabIndex        =   5
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   24641537
         CurrentDate     =   37455
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3045
         TabIndex        =   6
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   24641537
         CurrentDate     =   37455
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2670
         TabIndex        =   2
         Top             =   330
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         Height          =   255
         Left            =   225
         TabIndex        =   1
         Top             =   330
         Width           =   735
      End
   End
   Begin Threed.SSPanel SSPanel3 
      Height          =   495
      Left            =   105
      TabIndex        =   7
      Top             =   105
      Width           =   4875
      _Version        =   65536
      _ExtentX        =   8599
      _ExtentY        =   873
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.OptionButton OptPC 
         BackColor       =   &H00C0C0C0&
         Caption         =   "PC D/C"
         Height          =   255
         Left            =   3855
         TabIndex        =   11
         Top             =   120
         Width           =   945
      End
      Begin VB.OptionButton OptHercules 
         BackColor       =   &H00C0C0C0&
         Caption         =   "HÉRCULES"
         Height          =   255
         Left            =   1440
         TabIndex        =   10
         Top             =   120
         Width           =   1290
      End
      Begin VB.OptionButton OptRMCont 
         BackColor       =   &H00C0C0C0&
         Caption         =   "RM CONT"
         Height          =   255
         Left            =   210
         TabIndex        =   9
         Top             =   120
         Value           =   -1  'True
         Width           =   1155
      End
      Begin VB.OptionButton OptXTDC 
         BackColor       =   &H00C0C0C0&
         Caption         =   "XTDC"
         Height          =   255
         Left            =   2835
         TabIndex        =   8
         Top             =   120
         Width           =   885
      End
   End
End
Attribute VB_Name = "FrmExpContabilidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XBanco As String
Dim XAgencia As String, XConta As String


Private Sub CmdCancelar_Click()
    Unload Me
End Sub


Private Sub CmdExportar_Click()
    Dim XLT_SQL As String
    Dim XLO_EXPORTA As Object
    Dim XLT_TEXTO As String
    Dim XCCDebito As String
    Dim XNumArq As String, XData As String, XCCCredito As String
    Dim XLocalArq As String, xdebito As String, Xvalor As String
    Dim xcredito As String, xcc As String, xdescricao As String

    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XLT_SQL = "SELECT * FROM ConsFINExpContabilSistExterno " & _
                    " WHERE lanc_dt_Data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
                    " AND lanc_dt_Data <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
    ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
        XLT_SQL = "SELECT * FROM ConsFINExpContabilSistExterno " & _
                    " WHERE lanc_dt_Data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XLT_SQL = "SELECT * FROM ConsFINExpContabilSistExterno " & _
                    " WHERE lanc_dt_Data <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
    End If
  
    SubQOpenRecordset XLO_EXPORTA, XLT_SQL, Estatico

    XNumArq = "ExpCont"
    XLocalArq = App.Path & "\"
    Open XLocalArq + XNumArq + ".txt" For Output As #1
    
    While Not XLO_EXPORTA.EOF
        'RM CONT
        If OptRMCont.Value = True Then
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DDMMYYYY")
            If Not IsNull(XLO_EXPORTA!plco_cd_Debito) Then
                xdebito = Space(20 - Len(XLO_EXPORTA!plco_cd_CodReduzDebito)) + Trim(XLO_EXPORTA!plco_cd_contaDebito)
            Else
                xdebito = Space(20)
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_credito) Then
                xcredito = Space(20 - Len(XLO_EXPORTA!plco_cd_CodReduzcredito)) + Trim(XLO_EXPORTA!plco_cd_contacredito)
            Else
                xcredito = Space(20)
            End If
            If Not IsNull(XLO_EXPORTA!cere_cd_pcrDebitar) Then
                XCCDebito = Trim(XLO_EXPORTA!cere_cd_EstrutDebito) + Space(4)
            Else
                XCCDebito = Space(8)
            End If
            If Not IsNull(XLO_EXPORTA!cere_cd_pcrCreditar) Then
                XCCCredito = Trim(XLO_EXPORTA!cere_cd_EstrutCredito) + Space(4)
            Else
                XCCCredito = Space(8)
            End If
            xdescricao = XLO_EXPORTA!expc_tx_historico + Space(66)
            Xvalor = Space(18 - Len(XLO_EXPORTA!expc_vl_valor)) + Trim(XLO_EXPORTA!expc_vl_valor)
            XLT_TEXTO = XData + Space(8) + xdebito + xcredito + Space(32) + Xvalor + Space(8) + xdescricao + Space(3) + XCCCredito
            Print #1, XLT_TEXTO
            
        ElseIf OptHercules.Value = True Or OptPC.Value = True Then
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DDMMYY")
            If Not IsNull(XLO_EXPORTA!plco_cd_Debito) Then
                xdebito = XLO_EXPORTA!plco_cd_CodReduzDebito
            Else
                xdebito = "0"
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_credito) Then
                xcredito = XLO_EXPORTA!plco_cd_CodReduzcredito
            Else
                xcredito = "0"
            End If
            If OptPC.Value = True Then
                xdescricao = Mid(XLO_EXPORTA!expc_tx_historico, 1, 70)
            Else
                xdescricao = XLO_EXPORTA!expc_tx_historico
            End If
            If Not IsNull(XLO_EXPORTA!lanc_vl_valor) Then
                Xvalor = FunTrataFloat(XLO_EXPORTA!lanc_vl_valor)
            Else
                Xvalor = FunTrataFloat(XLO_EXPORTA!expc_vl_valordebito)
            End If
            XLT_TEXTO = XData + "," + xdebito + "," + xcredito + "," + Xvalor + "," + "0" + "," + Chr(34) + xdescricao + Chr(34)
            Print #1, XLT_TEXTO
        Else 'XTDC
            XData = Format(XLO_EXPORTA!lanc_dt_Data, "DDMMYY")
            If Not IsNull(XLO_EXPORTA!plco_cd_Debito) Then
                xdebito = Right(XLO_EXPORTA!plco_cd_CodReduzDebito, 5)
            Else
                xdebito = "0"
            End If
            If Not IsNull(XLO_EXPORTA!plco_cd_credito) Then
                xcredito = Right(XLO_EXPORTA!plco_cd_CodReduzcredito, 5)
            Else
                xcredito = "0"
            End If
            xdescricao = XLO_EXPORTA!lanc_tx_historico
            Xvalor = Trim(FunTrataFloat(XLO_EXPORTA!lanc_vl_valor))
            XLT_TEXTO = XData + "," + xdebito + "," + xcredito + "," + Xvalor + "," + "0" + "," + Chr(34) + xdescricao + Chr(34)
            Print #1, XLT_TEXTO
        End If
        
        If Not IsNull(XLO_EXPORTA!dupl_cd_Duplicata) Then
            XLT_SQL = "UPDATE Duplicatas " & _
                "SET dupl_tx_exportacontabilidade = 'S' " & _
                "WHERE dupl_cd_duplicata = " & XLO_EXPORTA!dupl_cd_Duplicata
            Conexao.Execute XLT_SQL
        End If
        
        If Not IsNull(XLO_EXPORTA!nofi_cd_notafiscal) Then
            XLT_SQL = "UPDATE NotasFiscais " & _
                "SET nofi_tx_contabil = 'S' " & _
                "WHERE nofi_cd_notafiscal = " & XLO_EXPORTA!nofi_cd_notafiscal
            Conexao.Execute XLT_SQL
        End If
        
        XLO_EXPORTA.MoveNext
    Wend
    Close #1
    XLO_EXPORTA.Close
       
    MsgBox "Exportação realizada com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"
    
    Exit Sub
End Sub

Private Sub Form_Load()
  subManutencaoJanelasAtivas "I", "FrmExpContabilidade"
  
  Set Formulario = FrmExpContabilidade
End Sub
