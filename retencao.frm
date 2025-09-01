VERSION 5.00
Begin VB.Form frmret 
   Caption         =   "Retenção"
   ClientHeight    =   2820
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4380
   LinkTopic       =   "Form1"
   ScaleHeight     =   2820
   ScaleWidth      =   4380
   StartUpPosition =   2  'CenterScreen
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\schindler\schindler.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   1320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   2520
      Visible         =   0   'False
      Width           =   1260
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Deletar"
      Height          =   375
      Left            =   120
      TabIndex        =   15
      Top             =   2400
      Width           =   1575
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Alterar"
      Height          =   375
      Left            =   120
      TabIndex        =   14
      Top             =   2040
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Incluir"
      Height          =   375
      Left            =   120
      TabIndex        =   13
      Top             =   1680
      Width           =   1575
   End
   Begin VB.Frame Frame2 
      Caption         =   "Soma"
      Height          =   1575
      Left            =   1920
      TabIndex        =   7
      Top             =   1200
      Width           =   2415
      Begin VB.TextBox txts 
         Height          =   375
         Left            =   1440
         TabIndex        =   11
         Top             =   1080
         Width           =   855
      End
      Begin VB.OptionButton opts 
         Caption         =   "Anos"
         Height          =   375
         Index           =   2
         Left            =   720
         TabIndex        =   10
         Top             =   600
         Width           =   855
      End
      Begin VB.OptionButton opts 
         Caption         =   "Meses"
         Height          =   375
         Index           =   1
         Left            =   1200
         TabIndex        =   9
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton opts 
         Caption         =   "Dias"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbls 
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   1200
         Width           =   1215
      End
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   0
      TabIndex        =   6
      Text            =   "Retenção "
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo da Retenção"
      Height          =   1095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4335
      Begin VB.OptionButton optpr 
         Caption         =   "Anual"
         Height          =   255
         Index           =   4
         Left            =   2400
         TabIndex        =   5
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton optpr 
         Caption         =   "Mensal"
         Height          =   255
         Index           =   3
         Left            =   720
         TabIndex        =   4
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton optpr 
         Caption         =   "Sábado"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   3
         Top             =   360
         Width           =   975
      End
      Begin VB.OptionButton optpr 
         Caption         =   "Semanal"
         Height          =   255
         Index           =   1
         Left            =   1560
         TabIndex        =   2
         Top             =   360
         Width           =   1215
      End
      Begin VB.OptionButton optpr 
         Caption         =   "Diário"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmret"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim db As Database
Dim tb As Recordset
Dim sql, sql1, stpb As String
Dim ns As Integer
Private Sub Combo1_Click()
If Not Data1.Recordset.RecordCount = 0 Then
  sql1 = " AND nome='" & Combo1.Text & "'"
  Data1.RecordSource = sql & sql1 & ";"
  Data1.Refresh
  opts(Data1.Recordset("ts")).Value = True
  ns = Data1.Recordset("ts")
  txts.Text = Data1.Recordset("soma")
End If
End Sub

Private Sub Command1_Click()
tb.AddNew
gravar
End Sub

Private Sub Command2_Click()
Data1.Recordset.Edit
If Combo1.Text = Empty Then
   MsgBox "Digite a Retenção"
   Exit Sub
End If
If txts.Text = Empty Then
   MsgBox "Digite a Soma "
   Exit Sub
End If
Data1.Recordset("nome") = Combo1.Text
Data1.Recordset("tpb") = stpb
Data1.Recordset("ts") = ns
Data1.Recordset("soma") = txts.Text
Data1.Recordset.Update
End Sub

Private Sub Command3_Click()
If MsgBox("Confirma exclusão", vbYesNo, Data1.Recordset![nome]) = vbYes Then
   Data1.Recordset.Delete
   limpar
End If
End Sub

Private Sub Form_Load()
Set db = DBEngine.Workspaces(0).OpenDatabase("c:\schindler\schindler.mdb")
Set tb = db.OpenRecordset("retencao", dbOpenTable)
End Sub

Private Sub optpr_Click(Index As Integer)
sql = "Select * from retencao "
Dim y As Integer
If optpr(0).Value = True Then
   sql = sql & "WHERE tpb='D'"
   stpb = "D"
ElseIf optpr(1).Value = True Then
   sql = sql & "WHERE tpb='S'"
   stpb = "S"
ElseIf optpr(2).Value = True Then
   sql = sql & "WHERE tpb='SA'"
   stpb = "SA"
ElseIf optpr(3).Value = True Then
   sql = sql & "WHERE tpb='M'"
   stpb = "M"
ElseIf optpr(4).Value = True Then
   sql = sql & "WHERE tpb='A'"
   stpb = "A"
End If
Data1.RecordSource = sql & ";"
Data1.Refresh
Data1.Recordset.MoveLast
y = Data1.Recordset.RecordCount
limpar
If Data1.Recordset.RecordCount = 0 Then
   MsgBox "Não há registro cadastrado"
   Exit Sub
End If
Combo1.Clear
Data1.Recordset.MoveFirst
For x = 1 To y
    Combo1.AddItem Data1.Recordset("nome")
    Data1.Recordset.MoveNext
Next
End Sub

Private Sub opts_Click(Index As Integer)
If opts(0).Value = True Then
   lbls.Caption = "Somar Dias:"
ElseIf opts(1).Value = True Then
   lbls.Caption = "Somar Meses:"
ElseIf opts(2).Value = True Then
   lbls.Caption = "Somar Anos:"
End If
ns = Index
End Sub
Private Sub gravar()
If Combo1.Text = Empty Then
   MsgBox "Digite a Retenção"
   Exit Sub
End If
If txts.Text = Empty Then
   MsgBox "Digite a Soma "
   Exit Sub
End If
tb("nome") = Combo1.Text
tb("tpb") = stpb
tb("ts") = ns
tb("soma") = txts.Text
tb.Update
limpar
End Sub

Private Sub limpar()
Combo1.Clear
For x = 0 To 2
  opts(x).Value = False
Next
txts.Text = ""
Combo1.Text = ""
End Sub

