VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Object = "{EAB22AC0-30C1-11CF-A7EB-0000C05BAE0B}#1.1#0"; "SHDOCVW.DLL"
Object = "{00025600-0000-0000-C000-000000000046}#4.6#0"; "CRYSTL32.OCX"
Begin VB.Form frmgrid 
   Caption         =   "Relatório - fitas de backup"
   ClientHeight    =   5955
   ClientLeft      =   60
   ClientTop       =   1725
   ClientWidth     =   11445
   LinkTopic       =   "Form1"
   ScaleHeight     =   5955
   ScaleWidth      =   11445
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "frmgrid.frx":0000
      Height          =   3135
      Left            =   0
      OleObjectBlob   =   "frmgrid.frx":0014
      TabIndex        =   26
      Top             =   1920
      Width           =   9975
   End
   Begin SHDocVwCtl.WebBrowser WebBrowser1 
      Height          =   5895
      Left            =   10320
      TabIndex        =   22
      Top             =   120
      Width           =   1455
      ExtentX         =   2566
      ExtentY         =   10398
      ViewMode        =   0
      Offline         =   0
      Silent          =   0
      RegisterAsBrowser=   0
      RegisterAsDropTarget=   1
      AutoArrange     =   0   'False
      NoClientEdge    =   0   'False
      AlignLeft       =   0   'False
      ViewID          =   "{0057D0E0-3573-11CF-AE69-08002B2E1262}"
      Location        =   ""
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   120
      TabIndex        =   15
      Top             =   5040
      Width           =   10095
      Begin Crystal.CrystalReport rptb 
         Left            =   9600
         Top             =   360
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   262150
      End
      Begin VB.CommandButton cmdrpt 
         Caption         =   "Relatório"
         Height          =   495
         Left            =   8160
         TabIndex        =   14
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Processar"
         Height          =   495
         Left            =   6840
         TabIndex        =   13
         Top             =   240
         Width           =   1335
      End
      Begin VB.Data Data1 
         Caption         =   "Relação de Backup"
         Connect         =   "Access"
         DatabaseName    =   "C:\schindler\schindler.mdb"
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   495
         Left            =   2520
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "Consulta1"
         Top             =   240
         Width           =   3855
      End
      Begin VB.Label lblqt 
         Height          =   375
         Left            =   1800
         TabIndex        =   17
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Quatidade de Backup :"
         Height          =   375
         Left            =   120
         TabIndex        =   16
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Informações do Relatório"
      Height          =   1815
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   10095
      Begin MSMask.MaskEdBox txtf 
         Height          =   315
         Left            =   3000
         TabIndex        =   25
         Top             =   720
         Width           =   1130
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txti 
         Height          =   315
         Left            =   3000
         TabIndex        =   24
         Top             =   360
         Width           =   1130
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame4 
         Height          =   855
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   2175
         Begin VB.OptionButton opd 
            Caption         =   "Data de Liberação"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   1
            Top             =   480
            Width           =   1815
         End
         Begin VB.OptionButton opd 
            Caption         =   "Data do Backup"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   0
            Top             =   120
            Width           =   1575
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Tipo do backup"
         Height          =   615
         Left            =   120
         TabIndex        =   21
         Top             =   1080
         Width           =   5055
         Begin VB.OptionButton opt 
            Caption         =   "Anual"
            Height          =   255
            Index           =   4
            Left            =   4080
            TabIndex        =   6
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton opt 
            Caption         =   "Mensal"
            Height          =   255
            Index           =   3
            Left            =   3120
            TabIndex        =   5
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton opt 
            Caption         =   "Sábado"
            Height          =   255
            Index           =   2
            Left            =   2040
            TabIndex        =   4
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton opt 
            Caption         =   "Semanal"
            Height          =   255
            Index           =   1
            Left            =   960
            TabIndex        =   3
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton opt 
            Caption         =   "Diário"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.ComboBox cmbpl 
         Enabled         =   0   'False
         Height          =   315
         Left            =   7440
         TabIndex        =   12
         Text            =   "Maquina :"
         Top             =   1200
         Width           =   2295
      End
      Begin VB.TextBox txtpl 
         Enabled         =   0   'False
         Height          =   285
         Left            =   7440
         TabIndex        =   10
         Top             =   720
         Width           =   2295
      End
      Begin VB.ComboBox cmbps 
         Enabled         =   0   'False
         Height          =   315
         Left            =   7440
         TabIndex        =   8
         Text            =   "Sevidor :"
         Top             =   240
         Width           =   2295
      End
      Begin VB.CheckBox chplo 
         Caption         =   "Pesquisar por Local :"
         Height          =   255
         Left            =   5400
         TabIndex        =   11
         Top             =   1200
         Width           =   1815
      End
      Begin VB.CheckBox chpl 
         Caption         =   "Pesquisar por label :"
         Height          =   255
         Left            =   5400
         TabIndex        =   9
         Top             =   720
         Width           =   2055
      End
      Begin VB.CheckBox chps 
         Caption         =   "Pesquisar por Servidor:"
         Height          =   255
         Left            =   5400
         TabIndex        =   7
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label3 
         Caption         =   "Fim ....:"
         Height          =   255
         Left            =   2400
         TabIndex        =   20
         Top             =   840
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Início :"
         Height          =   255
         Left            =   2400
         TabIndex        =   19
         Top             =   410
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmgrid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sql, sqlf, sqlr As String
Dim db As Database
Dim tb, tbs As Recordset
Dim ns, nm As Integer
Private Sub chpl_Click()
If chpl.Value = 1 Then
  txtpl.Enabled = True
Else
  txtpl.Enabled = False
End If
End Sub

Private Sub chplo_Click()
If chplo.Value = 1 Then
  cmbpl.Enabled = True
Else
  cmbpl.Enabled = False
End If
End Sub

Private Sub chps_Click()
If chps.Value = 1 Then
  cmbps.Enabled = True
Else
  cmbps.Enabled = False
End If
End Sub
Private Sub cmbpl_Click()
tb.Index = "indnome"
tb.Seek "=", cmbpl.Text
If Not tb.NoMatch Then
   nm = tb("codm")
Else
   MsgBox "Você não selecionou o Servidor"
   cmbpl.SetFocus
End If
End Sub

Private Sub cmbps_Click()
tbs.Index = "indnome"
tbs.Seek "=", cmbps.Text
If Not tbs.NoMatch Then
   ns = tbs("cod")
Else
   MsgBox "Você não selecionou o Servidor"
   cmbps.SetFocus
End If
End Sub

Private Sub cmdrpt_Click()
rptb.WindowState = crptMaximized
rptb.WindowControlBox = True
rptb.SelectionFormula = sqlr
rptb.Action = 1
End Sub

Private Sub Command1_Click()
sql = "SELECT tback.data, sm.nome, tback.jobname, tback.lab, tback.teb, tback.hp, tback.inicio, tback.fim, tback.lib, maq.nome from (tback INNER JOIN sm ON tback.codserve = sm.cod) INNER JOIN maq ON tback.local = maq.codm"
If opd(0).Value = True Then
   sql = sql & " WHERE tback.data>=" & "#" & Format((txti.Text), "mm/dd/yy") & "# "
   sql = sql & " AND tback.data<=" & "#" & Format((txtf.Text), "mm/dd/yy") & "# "
   sqlr = "{tback.data} >= Date(" & Format((txti.Text), "yyyy,mm,dd") & ") "
   sqlr = sqlr & "and {tback.data} <= Date(" & Format((txtf.Text), "yyyy,mm,dd") & ") "
   sqlf = " ORDER BY tback.data;"
End If
If opd(1).Value = True Then
   sql = sql & " WHERE tback.lib>=" & "#" & Format((txti.Text), "mm/dd/yy") & "#"
   sql = sql & " AND tback.lib<=" & "#" & Format((txtf.Text), "mm/dd/yy") & "#"
   sqlr = "{tback.lib} >= Date(" & Format((txti.Text), "yyyy,mm,dd") & ") "
   sqlr = sqlr & "and {tback.lib} <= Date(" & Format((txtf.Text), "yyyy,mm,dd") & ") "
   sqlf = " ORDER BY tback.lib;"
End If
If opt(0).Value = True Then
   sql = sql & " AND tback.tb='D'"
   sqlr = sqlr & " and {tback.tb} = 'D'"
   rptb.ReportFileName = "C:\schindler\diario.rpt"
End If
If opt(1).Value = True Then
   sql = sql & " AND tback.tb='S'"
   sqlr = sqlr & " and {tback.tb} = 'S'"
   rptb.ReportFileName = "C:\schindler\semanal.rpt"
End If
If opt(2).Value = True Then
   sql = sql & " AND tback.tb='SA'"
   sqlr = sqlr & " and {tback.tb} ='SA'"
   rptb.ReportFileName = "C:\schindler\sabado.rpt"
End If
If opt(3).Value = True Then
   sql = sql & " AND tback.tb='M'"
   sqlr = sqlr & " and {tback.tb} ='M'"
   rptb.ReportFileName = "C:\schindler\mensal.rpt"
End If
If opt(4).Value = True Then
   sql = sql & " AND tback.tb='A'"
   sqlr = sqlr & " and {tback.tb} ='A'"
   rptb.ReportFileName = "C:\schindler\anual.rpt"
End If
If chps.Value = 1 Then
   sql = sql & " AND tback.codserve=" & ns
   sqlr = sqlr & " and {tback.codserve} =" & ns
End If
If chpl.Value = 1 Then
   sql = sql & " AND tback.lab='" & txtpl.Text & "'"
   sqlr = sqlr & " and {tback.lab} ='" & txtpl.Text & "'"
End If
If chplo.Value = 1 Then
   sql = sql & " AND tback.local=" & nm
   sqlr = sqlr & " and {tback.local} =" & nm
End If
sql = sql & sqlf
Data1.RecordSource = sql
Data1.Refresh
lblqt.Caption = Data1.Recordset.RecordCount
End Sub

Private Sub Form_Load()
cmbps.Clear
cmbpl.Clear
txti.Text = Format(Date, "dd/mm/yyyy")
txtf.Text = Format(Date, "dd/mm/yyyy")
Set db = DBEngine.Workspaces(0).OpenDatabase("c:\schindler\schindler.mdb")
Set tbs = db.OpenRecordset("sm", dbOpenTable)
Set tb = db.OpenRecordset("maq", dbOpenTable)
Data1.DatabaseName = "C:\schindler\schindler.mdb"
sql = "SELECT tback.data, sm.nome, tback.jobname, tback.lab, tback.t, tback.teb, tback.hp, tback.inicio, tback.fim, tback.lib, maq.nome from (tback INNER JOIN sm ON tback.codserve = sm.cod) INNER JOIN maq ON tback.local = maq.codm"
sql = sql & " WHERE lab=null;"
Data1.RecordSource = sql
Data1.Refresh
Dim x As Integer
tbs.MoveFirst
If tb.RecordCount > 0 Then
   For x = 1 To tbs.RecordCount
      cmbps.AddItem (tbs("nome"))
      tbs.MoveNext
   Next
End If
If tb.RecordCount > 0 Then
   tb.MoveFirst
   For x = 1 To tb.RecordCount
       cmbpl.AddItem (tb("nome"))
       tb.MoveNext
   Next
End If
WebBrowser1.Navigate "C:\schindler\logo1.html"
End Sub

Private Sub opd_Click(Index As Integer)
If opd(Index).Value = True Then
   txti.Enabled = True
   txtf.Enabled = True
End If
End Sub

