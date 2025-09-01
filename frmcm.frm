VERSION 5.00
Begin VB.Form frmcm 
   Caption         =   "Cadastro Máquina"
   ClientHeight    =   1770
   ClientLeft      =   3840
   ClientTop       =   3345
   ClientWidth     =   4410
   LinkTopic       =   "Form1"
   ScaleHeight     =   1770
   ScaleWidth      =   4410
   Begin VB.CommandButton Command1 
      Caption         =   "Incluir"
      Height          =   375
      Left            =   720
      TabIndex        =   8
      Top             =   840
      Width           =   975
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Alterar"
      Height          =   375
      Left            =   1680
      TabIndex        =   7
      Top             =   840
      Width           =   975
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Deletar"
      Height          =   375
      Left            =   2640
      TabIndex        =   6
      Top             =   840
      Width           =   975
   End
   Begin VB.CommandButton Command4 
      Caption         =   "|<"
      Height          =   375
      Left            =   360
      TabIndex        =   5
      Top             =   1200
      Width           =   975
   End
   Begin VB.CommandButton Command5 
      Caption         =   "<<"
      Height          =   375
      Left            =   1320
      TabIndex        =   4
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton Command6 
      Caption         =   ">>"
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton Command7 
      Caption         =   ">|"
      Height          =   375
      Left            =   3000
      TabIndex        =   2
      Top             =   1200
      Width           =   975
   End
   Begin VB.TextBox txtm 
      Height          =   375
      Left            =   1080
      TabIndex        =   1
      Top             =   240
      Width           =   3135
   End
   Begin VB.Label Label1 
      Caption         =   "Máquina :"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "frmcm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim db As Database
Dim tbmc As Recordset

Private Sub Command1_Click()
tbmc.Index = "indnome"
tbmc.Seek "=", txtm.Text
If tbmc.NoMatch Then
   tbmc.AddNew
   gravar
Else
   MsgBox "Este registro ja esta cadastrado"
End If
End Sub

Private Sub Command2_Click()
tbmc.Edit
gravar
End Sub

Private Sub Command3_Click()
If MsgBox("Confirma exclusão", vbYesNo, tbmc![nome]) = vbYes Then
   tbmc.Delete
   MsgBox "O registro foi deletado"
End If
End Sub

Private Sub Command4_Click()
tbmc.MoveFirst
mostra
End Sub

Private Sub Command5_Click()
tbmc.MovePrevious
If tbmc.BOF Then
   tbmc.MoveFirst
   MsgBox "esta no inicio do arquivo"
End If
mostra
End Sub

Private Sub Command6_Click()
tbmc.MoveNext
If tbmc.EOF Then
   tbmc.MoveLast
   MsgBox "esta no fim do arquivo"
End If
mostra
End Sub

Private Sub Command7_Click()
tbmc.MoveLast
mostra
End Sub

Private Sub Form_Load()
Set db = DBEngine.Workspaces(0).OpenDatabase("c:\schindler\schindler.mdb")
Set tbmc = db.OpenRecordset("maq", dbOpenTable)
End Sub
Private Sub mostra()
txtm.Text = tbmc("nome")
End Sub
Private Sub gravar()
If txtm.Text = Empty Then
   MsgBox "O nome da maquina não foi digitado"
   txtm.SetFocus
End If
tbmc("nome") = txtm.Text
tbmc.Update
End Sub


