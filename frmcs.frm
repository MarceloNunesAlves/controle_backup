VERSION 5.00
Begin VB.Form frmcs 
   Caption         =   "Cadastro de Servidor"
   ClientHeight    =   1725
   ClientLeft      =   4065
   ClientTop       =   3345
   ClientWidth     =   4185
   LinkTopic       =   "Form1"
   ScaleHeight     =   1725
   ScaleWidth      =   4185
   Begin VB.CommandButton Command7 
      Caption         =   ">|"
      Height          =   375
      Left            =   2880
      TabIndex        =   8
      Top             =   1200
      Width           =   975
   End
   Begin VB.CommandButton Command6 
      Caption         =   ">>"
      Height          =   375
      Left            =   2040
      TabIndex        =   7
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton Command5 
      Caption         =   "<<"
      Height          =   375
      Left            =   1200
      TabIndex        =   6
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton Command4 
      Caption         =   "|<"
      Height          =   375
      Left            =   240
      TabIndex        =   5
      Top             =   1200
      Width           =   975
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Deletar"
      Height          =   375
      Left            =   2520
      TabIndex        =   4
      Top             =   840
      Width           =   975
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Alterar"
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Top             =   840
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Incluir"
      Height          =   375
      Left            =   600
      TabIndex        =   2
      Top             =   840
      Width           =   975
   End
   Begin VB.TextBox txtm 
      Height          =   375
      Left            =   1080
      TabIndex        =   1
      Top             =   240
      Width           =   3015
   End
   Begin VB.Label Label1 
      Caption         =   "Servidor :"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   735
   End
End
Attribute VB_Name = "frmcs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim db As Database
Dim tbmc, tbm, tbml As Recordset

Private Sub Command1_Click()
tbm.Index = "indnome"
tbm.Seek "=", txtm.Text
If tbm.NoMatch Then
   tbm.AddNew
   tbml.AddNew
   gravar
Else
   MsgBox "Este registro ja esta cadastrado"
End If
End Sub

Private Sub Command2_Click()
tbm.Edit
tbml.Edit
gravar
End Sub

Private Sub Command3_Click()
If MsgBox("Confirma exclusão", vbYesNo, tbm![nome]) = vbYes Then
   tbm.Delete
   tbml.Index = "indnome"
   tbml.Seek "=", txtm.Text
   If Not tbml.NoMatch Then
      tbml.Delete
      MsgBox "O registro foi deletado"
   End If
End If
End Sub

Private Sub Command4_Click()
tbm.MoveFirst
mostra
End Sub

Private Sub Command5_Click()
tbm.MovePrevious
If tbm.BOF Then
   tbm.MoveFirst
   MsgBox "esta no inicio do arquivo"
End If
mostra
End Sub

Private Sub Command6_Click()
tbm.MoveNext
If tbm.EOF Then
   tbm.MoveLast
   MsgBox "esta no fim do arquivo"
End If
mostra
End Sub

Private Sub Command7_Click()
tbm.MoveLast
mostra
End Sub

Private Sub Form_Load()
Set db = DBEngine.Workspaces(0).OpenDatabase("c:\schindler\schindler.mdb")
Set tbm = db.OpenRecordset("sm", dbOpenTable)
Set tbml = db.OpenRecordset("maq", dbOpenTable)
End Sub
Private Sub mostra()
txtm.Text = tbm("nome")
End Sub
Private Sub gravar()
If txtm.Text = Empty Then
   MsgBox "O nome da maquina não foi digitado"
   txtm.SetFocus
End If
tbml("nome") = txtm.Text
tbml.Update
tbm("nome") = txtm.Text
tbm.Update
End Sub

