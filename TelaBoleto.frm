VERSION 5.00
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form TelaBoleto 
   Caption         =   "Impressão de Boleto Bancário"
   ClientHeight    =   4620
   ClientLeft      =   1095
   ClientTop       =   555
   ClientWidth     =   9060
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   Icon            =   "TelaBoleto.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4620
   ScaleWidth      =   9060
   Visible         =   0   'False
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Align           =   1  'Align Top
      Height          =   4035
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9060
      _ExtentX        =   15981
      _ExtentY        =   7117
      _LayoutType     =   4
      _RowHeight      =   21
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   68
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Imprimir"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Letra"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Local do Pagamento"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Dt. Vencimento"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Sacado"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Instrução"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Fatura"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   13
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=13"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1588"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1508"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=529"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=1349"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=1270"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=8212"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(2).Width=4445"
      Splits(0)._ColumnProps(14)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(2)._WidthInPix=4366"
      Splits(0)._ColumnProps(16)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._ColStyle=8212"
      Splits(0)._ColumnProps(18)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(19)=   "Column(3).Width=2593"
      Splits(0)._ColumnProps(20)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(3)._WidthInPix=2514"
      Splits(0)._ColumnProps(22)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(3)._ColStyle=8724"
      Splits(0)._ColumnProps(24)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(25)=   "Column(4).Width=2434"
      Splits(0)._ColumnProps(26)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(4)._WidthInPix=2355"
      Splits(0)._ColumnProps(28)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(4)._ColStyle=8978"
      Splits(0)._ColumnProps(30)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(31)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(32)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(34)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(35)=   "Column(5)._ColStyle=8212"
      Splits(0)._ColumnProps(36)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(37)=   "Column(5)._MinWidth=58556080"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=8212"
      Splits(0)._ColumnProps(43)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(44)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(45)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(46)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(48)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(49)=   "Column(7)._ColStyle=8212"
      Splits(0)._ColumnProps(50)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(51)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(52)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(53)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(55)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(8)._ColStyle=20"
      Splits(0)._ColumnProps(57)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(58)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(59)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(60)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(61)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(62)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(63)=   "Column(9)._ColStyle=20"
      Splits(0)._ColumnProps(64)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(65)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(66)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(67)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(68)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(69)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(70)=   "Column(10)._ColStyle=20"
      Splits(0)._ColumnProps(71)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(72)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(73)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(74)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(75)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(76)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(77)=   "Column(11)._ColStyle=20"
      Splits(0)._ColumnProps(78)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(79)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(80)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(81)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(82)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(83)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(84)=   "Column(12)._ColStyle=20"
      Splits(0)._ColumnProps(85)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(86)=   "Column(12).Order=13"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1,5
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   13160660
      RowDividerColor =   13160660
      RowSubDividerColor=   13160660
      DirectionAfterEnter=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=Tahoma"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(14)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(15)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(16)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(17)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(18)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(19)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(20)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(21)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(22)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2"
      _StyleDefs(23)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(24)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(25)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(26)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(27)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(28)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(29)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(30)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(31)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(32)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(33)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(34)  =   "Splits(0).Columns(0).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(35)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(36)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=15"
      _StyleDefs(37)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=17,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).Style:id=28,.parent=13,.locked=-1"
      _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=14"
      _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=15"
      _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=17"
      _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=32,.parent=13,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14"
      _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
      _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
      _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=46,.parent=13,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=44,.parent=15"
      _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=45,.parent=17"
      _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=50,.parent=13,.alignment=1,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14,.alignment=1"
      _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
      _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
      _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=54,.parent=13,.locked=-1"
      _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=51,.parent=14"
      _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=52,.parent=15"
      _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=53,.parent=17"
      _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=58,.parent=13,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=55,.parent=14"
      _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=56,.parent=15"
      _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=57,.parent=17"
      _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=66,.parent=13,.locked=-1"
      _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
      _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
      _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
      _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=70,.parent=13"
      _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
      _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
      _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
      _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=74,.parent=13"
      _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14"
      _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
      _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
      _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=78,.parent=13"
      _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14"
      _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=82,.parent=13"
      _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14"
      _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
      _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
      _StyleDefs(82)  =   "Splits(0).Columns(12).Style:id=86,.parent=13"
      _StyleDefs(83)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
      _StyleDefs(84)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
      _StyleDefs(85)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
      _StyleDefs(86)  =   "Named:id=33:Normal"
      _StyleDefs(87)  =   ":id=33,.parent=0"
      _StyleDefs(88)  =   "Named:id=34:Heading"
      _StyleDefs(89)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(90)  =   ":id=34,.wraptext=-1"
      _StyleDefs(91)  =   "Named:id=35:Footing"
      _StyleDefs(92)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(93)  =   "Named:id=36:Selected"
      _StyleDefs(94)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(95)  =   "Named:id=37:Caption"
      _StyleDefs(96)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(97)  =   "Named:id=38:HighlightRow"
      _StyleDefs(98)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(99)  =   "Named:id=39:EvenRow"
      _StyleDefs(100) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(101) =   "Named:id=40:OddRow"
      _StyleDefs(102) =   ":id=40,.parent=33"
      _StyleDefs(103) =   "Named:id=41:RecordSelector"
      _StyleDefs(104) =   ":id=41,.parent=34"
      _StyleDefs(105) =   "Named:id=42:FilterBar"
      _StyleDefs(106) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   540
      Left            =   0
      TabIndex        =   1
      Top             =   4080
      Width           =   9060
      _Version        =   65536
      _ExtentX        =   15981
      _ExtentY        =   952
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   7680
         TabIndex        =   6
         Top             =   120
         Width           =   1300
      End
      Begin VB.CommandButton cmdSelTodos 
         Caption         =   "Marcar &Todos"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1560
         TabIndex        =   5
         Top             =   120
         Width           =   2200
      End
      Begin VB.CommandButton CmdAlterar 
         BackColor       =   &H00000000&
         Caption         =   "&Alterar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   1300
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Desmarcar Todos"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3900
         TabIndex        =   3
         Top             =   120
         Width           =   2200
      End
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   6240
         TabIndex        =   2
         Top             =   120
         Width           =   1300
      End
   End
End
Attribute VB_Name = "TelaBoleto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Constantes
Const PHYSICALOFFSETX As Single = 112
Const PHYSICALOFFSETY As Single = 113
Const PHYSICALWIDTH As Single = 110
Const PHYSICALHEIGHT As Single = 111

Dim VFO_BOLETOS As New XArray

'Funções Externas
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
     (ByVal hwnd As Long, ByVal msg As Long, ByVal wp As Long, Ip As Any) As Long

'*********************************************************************
' ROTINAS COMUNS A TODAS AS TELAS
'*********************************************************************

Private Sub cmdImprimir_Click()
  ImprimirBloquetos VFO_BOLETOS
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os bloquetos marcados"
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela de notas fiscais"
End Sub

Private Sub Form_Resize()
  SubAjustaTela
End Sub

Private Sub Form_Unload(Cancel As Integer)
  MdiPrincipal.BarraStatus.Panels(3).Text = ""
  MdiPrincipal.BarraStatus.Panels(1).Text = ""
End Sub

'*********************************************************************
' ROTINAS ESPECÍFICAS DA TELA DE BOLETO
'*********************************************************************

Private Sub Form_Activate()
  Set Formulario = Me
End Sub

Private Sub Form_Load()
  Dim XLT_SQL As String
  Dim VLT_CAMPOS(12) As String

  Set Formulario = Me
  Me.Left = 0
  Me.Top = 0
  Me.Width = MdiPrincipal.ScaleWidth
  Me.Height = MdiPrincipal.ScaleHeight
  SubAjustaTela
  
  'Colocar os valores dos campos no array
  VLT_CAMPOS(0) = "IMPRIMIR"
  VLT_CAMPOS(1) = "dupl_nr_duplicata"
  VLT_CAMPOS(2) = "LOCALPAG"
  VLT_CAMPOS(3) = "dupl_dt_vencimento"
  VLT_CAMPOS(4) = "dupl_vl_valor"
  VLT_CAMPOS(5) = "focl_tx_RazaoSocial"
  VLT_CAMPOS(6) = "INSTRUCAO"
  VLT_CAMPOS(7) = "dupl_nr_fatura"
  VLT_CAMPOS(8) = "focl_tx_endereco"
  VLT_CAMPOS(9) = "focl_tx_bairro"
  VLT_CAMPOS(10) = "focl_tx_cidade"
  VLT_CAMPOS(11) = "focl_tx_estado"
  VLT_CAMPOS(12) = "focl_tx_cep"

  'Sql dos boletos
  XLT_SQL = "SELECT * FROM ConsFATBoletos " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    "  AND nofi_cd_notafiscal = " & Chave

  'Carrega os dados do sql no vetor para aparecer no grid
  subCarregaVetor XLT_SQL, VLT_CAMPOS, VFO_BOLETOS, TDBGrid1
End Sub

Private Sub cmdSelTodos_Click()
  Dim XLI_I As Integer
  For XLI_I = 0 To VFO_BOLETOS.UpperBound(1)
    VFO_BOLETOS(XLI_I, 0) = 1
  Next
  TDBGrid1.Refresh
End Sub

Private Sub Command1_Click()
  Dim XLI_I As Integer
  For XLI_I = 0 To VFO_BOLETOS.UpperBound(1)
    VFO_BOLETOS(XLI_I, 0) = 0
  Next
  TDBGrid1.Refresh
End Sub

Private Sub CmdAlterar_Click()
  With Boleto
    .Bloqueto = TDBGrid1.Columns("Fatura").Value & "-" & TDBGrid1.Columns("Letra").Value
    .DtVencimento = TDBGrid1.Columns("Dt. Vencimento").Value
    .Instrucoes = TDBGrid1.Columns("Instrução").Value
    .LocalPag = TDBGrid1.Columns("Local do Pagamento").Value
    .Sacado = TDBGrid1.Columns("Sacado").Value
    .Valor = FunTrataFloat(TDBGrid1.Columns("Valor").Value)
  End With
  FrmBoleto.Show 1
  If XGB_RESPOSTA = True Then
    With TDBGrid1
      .Columns("Instrução").Value = Boleto.Instrucoes
      .Columns("Local do Pagamento").Value = Boleto.LocalPag
      .Update
    End With
  End If
End Sub

Private Sub TDBGrid1_DblClick()
  CmdAlterar_Click
End Sub

Private Sub CmdSair_Click()
  Unload Me
End Sub

Private Sub SubAjustaTela()
  With Me
    If (.Width >= 9180) And (.Height >= 5025) Then
      .TDBGrid1.Height = .ScaleHeight - .PanBotoes.Height
      .PanBotoes.Left = (.Width - .PanBotoes.Width) / 2
      .PanBotoes.Top = .ScaleHeight - .PanBotoes.Height
    Else
      On Error GoTo RotuloErro
      If .Width < 9180 Then
        .Width = 9180
      Else
        .Height = 5025
      End If
    End If
  End With
  
RotuloErro:

End Sub

Private Sub ImprimirBloquetos(Registros As XArray)
  'Imprime os bloquetos selecionados
  Const TAMREGISTRO As Single = 101.5
  Dim LeftOffset As Single, TopOffset, OffsetRegistro As Single
  Dim AltPapel As Single, LargPapel As Single
  Dim Y_INICIAL As Single, X_INICIAL As Single
  Dim XLI_I As Integer
  Dim Coord As Rect
  
  On Error GoTo PrintError
  
  'Inicia a impressão para pegar um hdc válido
  Printer.Print ""
  Printer.ScaleMode = vbMillimeters
  
  'Pega as margens mínimas (Offset) da impressora atual em milimetros
  LeftOffset = Printer.ScaleX(GetDeviceCaps(Printer.hdc, PHYSICALOFFSETX), vbPixels, vbMillimeters)
  TopOffset = Printer.ScaleY(GetDeviceCaps(Printer.hdc, PHYSICALOFFSETY), vbPixels, vbMillimeters)
  LargPapel = Printer.ScaleX(GetDeviceCaps(Printer.hdc, PHYSICALWIDTH), vbPixels, vbMillimeters)
  AltPapel = Printer.ScaleY(GetDeviceCaps(Printer.hdc, PHYSICALHEIGHT), vbPixels, vbMillimeters)
  OffsetRegistro = 0
  
  'Indica onde será impresso a primeira linha e o offset para as próximas linhas
  
  Y_INICIAL = funInteiroPositivo((12 + OffsetRegistro) - TopOffset)
  X_INICIAL = funInteiroPositivo(14 - LeftOffset)
  'Imprime os Bloquetos
  For XLI_I = 0 To Registros.UpperBound(1)
    'Verifica se o registro cabe na página atual (apenas se for papel solto)
    If Printer.PaperSize < 39 Then
      If (OffsetRegistro + TAMREGISTRO) > AltPapel Then
        Printer.NewPage
        OffsetRegistro = 0
      End If
      'Indica onde será impresso a primeira linha e o offset para as próximas linhas
      Y_INICIAL = funInteiroPositivo((12 + OffsetRegistro) - TopOffset)
    End If
    
    'Somente marcadas para imprimir
    If Registros(XLI_I, 0) = 1 Then
      'Local do pagamento
      Printer.CurrentX = X_INICIAL + 6
      Printer.CurrentY = Y_INICIAL
      Printer.Print Registros(XLI_I, 2)
      
      'Vencimento
      Printer.CurrentX = X_INICIAL + 145
      Printer.CurrentY = Y_INICIAL
      Printer.Print Format(Registros(XLI_I, 3), "dd/mm/yyyy")
      
      'Nr da Fatura / Nr. da duplicata
      Printer.CurrentX = X_INICIAL + 45
      Printer.CurrentY = Y_INICIAL + 13
      Printer.Print Registros(XLI_I, 7) & "-" & Registros(0, 1)
      
      'Valor do documento
      Printer.CurrentX = X_INICIAL + 150
      Printer.CurrentY = Y_INICIAL + 19
      Printer.Print Format(Registros(XLI_I, 4), "Standard")

      'Instruções
      Coord.Topo = Y_INICIAL + 28
      Coord.Esquerda = X_INICIAL + 10
      subImprimeTexto Registros(XLI_I, 6), Printer, Coord

      'Sacado
      Printer.CurrentX = X_INICIAL + 15
      Printer.CurrentY = Y_INICIAL + 59
      Printer.Print Registros(XLI_I, 5)
      'Endereco
      Printer.CurrentX = X_INICIAL + 15
      Printer.CurrentY = Y_INICIAL + 62
      Printer.Print Registros(XLI_I, 8)
      'Bairro, Cidade-Estado, CEP
      Printer.CurrentX = X_INICIAL + 15
      Printer.CurrentY = Y_INICIAL + 65
      Printer.Print Registros(XLI_I, 9) & ",   " & Registros(XLI_I, 10) & "-" & Registros(XLI_I, 11) & ",   " & Registros(XLI_I, 12)
      
      'Linha divisória
'      Printer.CurrentX = X_INICIAL + 6
'      Printer.CurrentY = Y_INICIAL + 88
'      Printer.Print "---------"
      
      'Incrementa o Offset do Registro
      OffsetRegistro = OffsetRegistro + TAMREGISTRO
    End If
  Next
  
  Printer.EndDoc
  Exit Sub

PrintError:
    MsgBox "Erro Inesperado ao Imprimir os bloquetos", vbCritical, "Erro de Impressão"
End Sub

Private Sub subImprimeTexto(ByVal Texto As String, Impressora As Printer, Coord As Rect)
  'Esta função verifica se o texto passado possui várias linhas e as imprime
  'individualmente, mantendo a margem esquerda, passada em Coord.Esquerda
    
  Dim Pos As Integer
  Dim txtImprime As String
  
  On Error GoTo Fim
  'Verifica se existe mais de uma linha no texto e as imprime separadamente
  Pos = InStr(1, Texto, Chr(13))
  While Pos <> 0
    'Imprime uma linha do texto
    txtImprime = Left(Texto, Pos - 1)
    Printer.CurrentY = Coord.Topo
    Printer.CurrentX = Coord.Esquerda
    Impressora.Print txtImprime
    Coord.Topo = Printer.CurrentY

    'Retira a linha impressa do texto
    Texto = Mid(Texto, Pos + 2, Len(Texto))
    'Localiza se ainda existe mais de uma linha
    Pos = InStr(1, Texto, Chr(13))
  Wend
  Printer.CurrentY = Coord.Topo
  Printer.CurrentX = Coord.Esquerda
  Impressora.Print Texto

Fim:

End Sub
