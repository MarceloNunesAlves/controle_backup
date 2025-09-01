VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{EAB22AC0-30C1-11CF-A7EB-0000C05BAE0B}#1.1#0"; "SHDOCVW.DLL"
Begin VB.Form frmcadas 
   Caption         =   "Cadastro - fitas de backup "
   ClientHeight    =   6360
   ClientLeft      =   1620
   ClientTop       =   1500
   ClientWidth     =   9180
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6360
   ScaleWidth      =   9180
   Begin SHDocVwCtl.WebBrowser WebBrowser1 
      Height          =   6255
      Left            =   8160
      TabIndex        =   45
      Top             =   120
      Width           =   1335
      ExtentX         =   2355
      ExtentY         =   11033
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
   Begin VB.Frame Frame3 
      Height          =   1575
      Left            =   0
      TabIndex        =   41
      Top             =   4680
      Width           =   8055
      Begin VB.CommandButton Command7 
         Caption         =   "Limpar"
         Height          =   495
         Left            =   6360
         TabIndex        =   42
         Top             =   960
         Width           =   1215
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Procurar"
         Height          =   495
         Left            =   4920
         TabIndex        =   26
         Top             =   960
         Width           =   1215
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Deletar"
         Height          =   495
         Left            =   3480
         TabIndex        =   25
         Top             =   960
         Width           =   1215
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Alterar"
         Height          =   495
         Left            =   1920
         TabIndex        =   24
         Top             =   960
         Width           =   1215
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Incluir"
         Height          =   495
         Left            =   480
         TabIndex        =   23
         Top             =   960
         Width           =   1215
      End
      Begin VB.CommandButton cmdf 
         Caption         =   ">|"
         Height          =   495
         Left            =   5280
         TabIndex        =   31
         Top             =   240
         Width           =   975
      End
      Begin VB.CommandButton cmda 
         Caption         =   ">>"
         Height          =   495
         Left            =   4080
         TabIndex        =   30
         Top             =   240
         Width           =   975
      End
      Begin VB.CommandButton cmdv 
         Caption         =   "<<"
         Height          =   495
         Left            =   2880
         TabIndex        =   28
         Top             =   240
         Width           =   975
      End
      Begin VB.CommandButton cmdi 
         Caption         =   "|<"
         Height          =   495
         Left            =   1680
         TabIndex        =   27
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Informações da Fita de Backup"
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8055
      Begin VB.Data Data1 
         Caption         =   "Data1"
         Connect         =   "Access"
         DatabaseName    =   "C:\schindler\schindler.mdb"
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   300
         Left            =   5880
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   "SELECT * FROM ratencao"
         Top             =   3720
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.TextBox txttt 
         Height          =   375
         Left            =   2400
         TabIndex        =   19
         Top             =   3480
         Width           =   975
      End
      Begin VB.TextBox txtjn 
         Height          =   360
         Left            =   960
         TabIndex        =   14
         Top             =   1680
         Width           =   3375
      End
      Begin MSMask.MaskEdBox txtli 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
         Height          =   375
         Left            =   6600
         TabIndex        =   22
         Top             =   4080
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Cadas. Maq."
         Height          =   375
         Left            =   4080
         TabIndex        =   21
         Top             =   4080
         Width           =   1215
      End
      Begin VB.ComboBox cmbl 
         Height          =   315
         Left            =   1680
         TabIndex        =   20
         Text            =   "Máquina :"
         Top             =   4080
         Width           =   2295
      End
      Begin VB.Frame Frame2 
         Caption         =   "Tipo do Backup"
         Height          =   2655
         Left            =   4440
         TabIndex        =   38
         Top             =   960
         Width           =   3375
         Begin VB.ComboBox cmba 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1200
            TabIndex        =   46
            Text            =   "-----Selecione----------------"
            Top             =   2160
            Width           =   2055
         End
         Begin VB.ComboBox cmbm 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmcadas.frx":0000
            Left            =   1200
            List            =   "frmcadas.frx":0013
            TabIndex        =   12
            Text            =   "-----Selecione----------------"
            Top             =   1680
            Width           =   2055
         End
         Begin VB.ComboBox cmbsa 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmcadas.frx":003E
            Left            =   1200
            List            =   "frmcadas.frx":0048
            TabIndex        =   10
            Text            =   "-----Selecione----------------"
            Top             =   1200
            Width           =   2055
         End
         Begin VB.ComboBox cmbs 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmcadas.frx":005C
            Left            =   1200
            List            =   "frmcadas.frx":006F
            TabIndex        =   8
            Text            =   "-----Selecione----------------"
            Top             =   720
            Width           =   2055
         End
         Begin VB.ComboBox cmbd 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmcadas.frx":009A
            Left            =   1200
            List            =   "frmcadas.frx":00AD
            TabIndex        =   6
            Text            =   "-----Selecione----------------"
            Top             =   240
            Width           =   2055
         End
         Begin VB.OptionButton opb 
            Caption         =   "Anual"
            Height          =   375
            Index           =   4
            Left            =   120
            TabIndex        =   13
            Top             =   2160
            Width           =   975
         End
         Begin VB.OptionButton opb 
            Caption         =   "Mensal"
            Height          =   375
            Index           =   3
            Left            =   120
            TabIndex        =   11
            Top             =   1680
            Width           =   975
         End
         Begin VB.OptionButton opb 
            Caption         =   "Sábado"
            Height          =   375
            Index           =   2
            Left            =   120
            TabIndex        =   9
            Top             =   1200
            Width           =   975
         End
         Begin VB.OptionButton opb 
            Caption         =   "Semanal"
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   7
            Top             =   720
            Width           =   975
         End
         Begin VB.OptionButton opb 
            Caption         =   "Diário"
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   5
            Top             =   240
            Width           =   975
         End
      End
      Begin MSMask.MaskEdBox txtf 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "HH:mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   3480
         TabIndex        =   18
         Top             =   2880
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   5
         Format          =   "hh:mm"
         Mask            =   "##:##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txti 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "HH:mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   960
         TabIndex        =   17
         Top             =   2880
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   5
         Format          =   "hh:mm"
         Mask            =   "##:##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txthp 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "HH:mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   4
         EndProperty
         Height          =   375
         Left            =   3480
         TabIndex        =   16
         Top             =   2280
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   5
         Format          =   "hh:mm"
         Mask            =   "##:##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtt 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "HH:mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   4
         EndProperty
         Height          =   375
         Left            =   960
         TabIndex        =   15
         Top             =   2280
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   5
         Format          =   "hh:mm"
         Mask            =   "##:##"
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtl 
         Height          =   360
         Left            =   720
         TabIndex        =   4
         Top             =   1080
         Width           =   3615
      End
      Begin MSMask.MaskEdBox txtd 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
         Height          =   375
         Left            =   6600
         TabIndex        =   3
         Top             =   480
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Cadas. Serv."
         Height          =   375
         Left            =   4680
         TabIndex        =   2
         Top             =   460
         Width           =   1215
      End
      Begin VB.ComboBox cboser 
         Height          =   315
         Left            =   960
         TabIndex        =   1
         Text            =   "Servidor :"
         Top             =   480
         Width           =   3375
      End
      Begin VB.Label Label11 
         Caption         =   "Qtde de Fitas .......:"
         Height          =   375
         Left            =   840
         TabIndex        =   44
         Top             =   3480
         Width           =   1455
      End
      Begin VB.Label Label10 
         Caption         =   "JobName :"
         Height          =   255
         Left            =   120
         TabIndex        =   43
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label Label9 
         Caption         =   "Liberar :"
         Height          =   375
         Left            =   5520
         TabIndex        =   40
         Top             =   4080
         Width           =   615
      End
      Begin VB.Label Label8 
         Caption         =   "Local do Backup :"
         Height          =   255
         Left            =   120
         TabIndex        =   39
         Top             =   4080
         Width           =   1455
      End
      Begin VB.Label Label7 
         Caption         =   "Fim :"
         Height          =   375
         Left            =   2400
         TabIndex        =   37
         Top             =   2880
         Width           =   735
      End
      Begin VB.Label Label6 
         Caption         =   "Inicio :"
         Height          =   375
         Left            =   240
         TabIndex        =   36
         Top             =   2880
         Width           =   615
      End
      Begin VB.Label Label5 
         Caption         =   "Hora Prevista :"
         Height          =   375
         Left            =   2400
         TabIndex        =   35
         Top             =   2280
         Width           =   1095
      End
      Begin VB.Label Label4 
         Caption         =   "Tempo :"
         Height          =   375
         Left            =   240
         TabIndex        =   34
         Top             =   2280
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Data :"
         Height          =   375
         Left            =   6120
         TabIndex        =   33
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Label :"
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Servidor :"
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   480
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmcadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim db As Database
Dim tbb, tb, tbs, tbss As Recordset
Dim cods, codm As Integer
Dim tpb, nrb As String
Private Sub cboser_Click()
tbs.Index = "indnome"
tbs.Seek "=", cboser.Text
If Not tbs.NoMatch Then
   cods = tbs("cod")
Else
   MsgBox "Você não selecionou o Servidor"
   cboser.SetFocus
End If
End Sub
Private Sub cmba_Click()
txtd.PromptInclude = True
Dim tr As Recordset
Set tr = db.OpenRecordset("SELECT * FROM retencao WHERE tpb='A' AND nome='" & cmba.Text & "';", dbOpenDynaset)
If tr("ts") = 0 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text), Day(txtd.Text) + tr("soma")), "dd/mm/yyyy")
ElseIf tr("ts") = 1 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text) + tr("soma"), Day(txtd.Text)), "dd/mm/yyyy")
ElseIf tr("ts") = 2 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text) + tr("soma"), Month(txtd.Text), Day(txtd.Text)), "dd/mm/yyyy")
End If
txtd.PromptInclude = False
End Sub

Private Sub cmbd_Click()
txtd.PromptInclude = True
Dim tr As Recordset
Set tr = db.OpenRecordset("SELECT * FROM retencao WHERE tpb='D' AND nome='" & cmbd.Text & "';", dbOpenDynaset)
If tr("ts") = 0 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text), Day(txtd.Text) + tr("soma")), "dd/mm/yyyy")
ElseIf tr("ts") = 1 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text) + tr("soma"), Day(txtd.Text)), "dd/mm/yyyy")
ElseIf tr("ts") = 2 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text) + tr("soma"), Month(txtd.Text), Day(txtd.Text)), "dd/mm/yyyy")
End If
txtd.PromptInclude = False
End Sub

Private Sub cmbl_Click()
tb.Index = "indnome"
tb.Seek "=", cmbl.Text
If Not tb.NoMatch Then
   codm = tb("codm")
Else
   MsgBox "Você não selecionou a Máquina"
   cmbl.SetFocus
End If
End Sub
Private Sub cmbm_Click()
txtd.PromptInclude = True
Dim tr As Recordset
Set tr = db.OpenRecordset("SELECT * FROM retencao WHERE tpb='M' AND nome='" & cmbm.Text & "';", dbOpenDynaset)
If tr("ts") = 0 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text), Day(txtd.Text) + tr("soma")), "dd/mm/yyyy")
ElseIf tr("ts") = 1 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text) + tr("soma"), Day(txtd.Text)), "dd/mm/yyyy")
ElseIf tr("ts") = 2 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text) + tr("soma"), Month(txtd.Text), Day(txtd.Text)), "dd/mm/yyyy")
End If
txtd.PromptInclude = False
End Sub
Private Sub cmbs_Click()
txtd.PromptInclude = True
Dim tr As Recordset
Set tr = db.OpenRecordset("SELECT * FROM retencao WHERE tpb='S' AND nome='" & cmbs.Text & "';", dbOpenDynaset)
If tr("ts") = 0 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text), Day(txtd.Text) + tr("soma")), "dd/mm/yyyy")
ElseIf tr("ts") = 1 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text) + tr("soma"), Day(txtd.Text)), "dd/mm/yyyy")
ElseIf tr("ts") = 2 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text) + tr("soma"), Month(txtd.Text), Day(txtd.Text)), "dd/mm/yyyy")
End If
txtd.PromptInclude = False
End Sub

Private Sub cmbsa_Click()
txtd.PromptInclude = True
Dim tr As Recordset
Set tr = db.OpenRecordset("SELECT * FROM retencao WHERE tpb='SA' AND nome='" & cmbsa.Text & "';", dbOpenDynaset)
If tr("ts") = 0 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text), Day(txtd.Text) + tr("soma")), "dd/mm/yyyy")
ElseIf tr("ts") = 1 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text), Month(txtd.Text) + tr("soma"), Day(txtd.Text)), "dd/mm/yyyy")
ElseIf tr("ts") = 2 Then
   txtli.Text = Format(DateSerial(Year(txtd.Text) + tr("soma"), Month(txtd.Text), Day(txtd.Text)), "dd/mm/yyyy")
End If
txtd.PromptInclude = False
End Sub

Private Sub cmda_Click()
tbb.MoveNext
If tbb.EOF Then
   tbb.MoveLast
   MsgBox "esta no final do arquivo"
End If
mostra
End Sub

Private Sub cmdf_Click()
tbb.MoveLast
mostra
End Sub

Private Sub cmdi_Click()
tbb.MoveFirst
mostra
End Sub

Private Sub cmdv_Click()
tbb.MovePrevious
If tbb.BOF Then
   tbb.MoveFirst
   MsgBox "esta no inicio do arquivo"
End If
mostra
End Sub

Private Sub Command1_Click()
frmcs.Show
End Sub

Private Sub Command2_Click()
frmcm.Show
End Sub

Private Sub Command3_Click()
tbb.AddNew
gravar
limpar
End Sub

Private Sub Command4_Click()
tbb.Edit
gravar
limpar
End Sub

Private Sub Command5_Click()
If MsgBox("Confimar Exclusão", vbYesNo) = vbYes Then
   tbb.Delete
   MsgBox "O registro foi Deletado"
   limpar
End If
End Sub

Private Sub Command6_Click()
tbb.Index = "indlab"
tbb.Seek "=", InputBox$("Digite o Label do Backup :", "Localizar fita de backup")
If Not tbb.NoMatch Then
   mostra
Else
   MsgBox "Não foi encontrado este registro"
End If
End Sub

Private Sub Command7_Click()
limpar
End Sub

Private Sub Form_Activate()
combo
End Sub

Private Sub Form_Load()
Set db = DBEngine.Workspaces(0).OpenDatabase("c:\schindler\schindler.mdb")
Set tbb = db.OpenRecordset("tback", dbOpenTable)
Set tbs = db.OpenRecordset("sm", dbOpenTable)
Set tb = db.OpenRecordset("maq", dbOpenTable)
combo
limpar
WebBrowser1.Navigate "C:\schindler\logo1.html"
End Sub
Private Sub gravar()
If txtd.Text = Empty Then
   MsgBox "A data não foi digitada"
   txtd.SetFocus
   Exit Sub
End If
If txtt.Text = Empty Then
   MsgBox "O tempo previsto não foi digitado"
   txtt.SetFocus
   Exit Sub
End If
If txthp.Text = Empty Then
   MsgBox "A hora de inicio prevista não foi digitada"
   txthp.SetFocus
   Exit Sub
End If
txtd.PromptInclude = True
txtli.PromptInclude = True
txtt.PromptInclude = True
txthp.PromptInclude = True
txti.PromptInclude = True
txtf.PromptInclude = True
tbb("data") = txtd.Text
tbb("codserve") = cods
tbb("lab") = txtl.Text
tbb("teb") = txtt.Text
tbb("hp") = txthp.Text
tbb("inicio") = txti.Text
tbb("fim") = txtf.Text
tbb("lib") = txtli.Text
tbb("local") = codm
tbb("tb") = tpb
tbb("jobname") = txtjn.Text
tbb("t") = txttt.Text
tbb("rc") = nrb
tbb.Update
txtd.PromptInclude = False
txtli.PromptInclude = False
txtt.PromptInclude = False
txthp.PromptInclude = False
txti.PromptInclude = False
txtf.PromptInclude = False
End Sub

Private Sub opb_Click(Index As Integer)
txtd.PromptInclude = True
If opb(0).Value = True Then
   tpb = "D"
   cmbm.Enabled = False
   cmbsa.Enabled = False
   cmbd.Enabled = True
   cmbs.Enabled = False
End If
If opb(1).Value = True Then
   tpb = "S"
   cmbm.Enabled = False
   cmbsa.Enabled = False
   cmbd.Enabled = False
   cmbs.Enabled = True
End If
If opb(2).Value = True Then
   tpb = "SA"
   cmbm.Enabled = False
   cmbsa.Enabled = False
   cmbs.Enabled = False
   cmbsa.Enabled = True
End If
If opb(3).Value = True Then
   tpb = "M"
   cmbsa.Enabled = False
   cmbd.Enabled = False
   cmbs.Enabled = False
   cmbm.Enabled = True
End If
If opb(4).Value = True Then
   cmbsa.Enabled = False
   cmbd.Enabled = False
   cmbs.Enabled = False
   cmbm.Enabled = False
   tpb = "A"
    cmba.Enabled = True
End If
txtd.PromptInclude = False
End Sub
Private Sub combo()
cmbl.Clear
cmbd.Clear
cmbs.Clear
cmbsa.Clear
cmbm.Clear
cmba.Clear
cmbd.Text = "-----Selecione----------------"
cmbs.Text = "-----Selecione----------------"
cmbsa.Text = "-----Selecione----------------"
cmbm.Text = "-----Selecione----------------"
cmba.Text = "-----Selecione----------------"
Dim x, y As Integer
Dim rtpb As String
Set tbs = db.OpenRecordset("sm", dbOpenTable)
Set tb = db.OpenRecordset("maq", dbOpenTable)
tbs.MoveFirst
If tb.RecordCount > 0 Then
   For x = 1 To tbs.RecordCount
      cboser.AddItem (tbs("nome"))
      tbs.MoveNext
   Next
End If
If tb.RecordCount > 0 Then
   tb.MoveFirst
   For x = 1 To tb.RecordCount
       cmbl.AddItem (tb("nome"))
       tb.MoveNext
   Next
End If
rtpb = "D"
Data1.RecordSource = "SELECT * FROM retencao WHERE tpb='D';"
Data1.Refresh
Data1.Recordset.MoveLast
x = Data1.Recordset.RecordCount
Data1.Recordset.MoveFirst
For y = 1 To x
    cmbd.AddItem (Data1.Recordset("nome"))
    Data1.Recordset.MoveNext
Next
Data1.RecordSource = "SELECT * FROM retencao WHERE tpb='S';"
Data1.Refresh
Data1.Recordset.MoveLast
x = Data1.Recordset.RecordCount
Data1.Recordset.MoveFirst
For y = 1 To x
    cmbs.AddItem (Data1.Recordset("nome"))
    Data1.Recordset.MoveNext
Next
Data1.RecordSource = "SELECT * FROM retencao WHERE tpb='SA';"
Data1.Refresh
Data1.Recordset.MoveLast
x = Data1.Recordset.RecordCount
Data1.Recordset.MoveFirst
For y = 1 To x
    cmbsa.AddItem (Data1.Recordset("nome"))
    Data1.Recordset.MoveNext
Next
Data1.RecordSource = "SELECT retencao.tpb, retencao.* From retencao WHERE (((retencao.tpb)='M'));"
Data1.Refresh
Data1.Recordset.MoveLast
x = Data1.Recordset.RecordCount
Data1.Recordset.MoveFirst
For y = 1 To x
    cmbm.AddItem (Data1.Recordset("nome"))
    Data1.Recordset.MoveNext
Next
Data1.RecordSource = "SELECT * FROM retencao WHERE tpb='A';"
Data1.Refresh
Data1.Recordset.MoveLast
x = Data1.Recordset.RecordCount
Data1.Recordset.MoveFirst
For y = 1 To x
    cmba.AddItem (Data1.Recordset("nome"))
    Data1.Recordset.MoveNext
Next
End Sub
Private Sub mostra()
limpar
txtd.Text = Format(tbb("data"), "dd/mm/yyyy")
tbs.Index = "indcod"
tbs.Seek "=", tbb("codserve")
If Not tbs.NoMatch Then
   cods = tbb("codserve")
   cboser.Text = tbs("nome")
End If
txtl.Text = tbb("lab")
txtt.Text = tbb("teb")
txthp.Text = tbb("hp")
txti.Text = tbb("inicio")
txtf.Text = tbb("fim")
txtli.Text = Format(tbb("lib"), "dd/mm/yyyy")
txttt.Text = tbb("t")
txtjn.Text = tbb("jobname")
tb.Index = "indcodm"
tb.Seek "=", tbb("local")
If Not tb.NoMatch Then
   codm = tbb("local")
   cmbl.Text = tb("nome")
End If
tpb = tbb("tb")
If tpb = "D" Then
   opb(0).Value = True
   cmbd.Enabled = True
   cmbd.Text = tbb("rc")
ElseIf tpb = "S" Then
   opb(1).Value = True
   cmbs.Enabled = True
   cmbs.Text = tbb("rc")
ElseIf tpb = "SA" Then
   opb(2).Value = True
   cmbsa.Enabled = True
   cmbsa.Text = tbb("rc")
ElseIf tpb = "M" Then
   opb(3).Value = True
   cmbm.Enabled = True
   cmbm.Text = tbb("rc")
ElseIf tpb = "A" Then
   opb(4).Value = True
End If
End Sub
Private Sub limpar()
Dim y As Integer
txtd.Text = Format(Date, "dd/mm/yyyy")
txtl.Text = ""
txtt.Text = ""
txthp.Text = ""
txti.Text = ""
txtf.Text = ""
txtli.Text = ""
cmbl.Text = ""
cboser.Text = ""
cboser.Clear
cmbsa.Enabled = False
cmbd.Enabled = False
cmbs.Enabled = False
cmbm.Enabled = False
txtjn.Text = ""
txttt.Text = ""
For y = 0 To 2
  opb(y).Value = False
Next
combo
End Sub
