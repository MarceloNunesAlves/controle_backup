VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmmain 
   BackColor       =   &H8000000C&
   Caption         =   "Atlas Schindler  ->  Controle de Backup"
   ClientHeight    =   6915
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   8310
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   2280
      Top             =   1800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmain.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmmain.frx":0454
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   650
      Left            =   0
      ScaleHeight     =   585
      ScaleWidth      =   8250
      TabIndex        =   0
      Top             =   0
      Width           =   8310
      Begin MSComctlLib.Toolbar Toolbar1 
         Height          =   600
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   12015
         _ExtentX        =   21193
         _ExtentY        =   1058
         ButtonWidth     =   3466
         ButtonHeight    =   953
         Appearance      =   1
         ImageList       =   "ImageList1"
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   3
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Caption         =   "Cadastro - fitas de backup"
               Object.Tag             =   "1"
               ImageIndex      =   2
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Caption         =   "Relatório de Backup"
               Object.Tag             =   "2"
               ImageIndex      =   1
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Caption         =   "Sair"
               Object.Tag             =   "3"
            EndProperty
         EndProperty
         Begin VB.Timer Timer1 
            Interval        =   200
            Left            =   10920
            Top             =   120
         End
         Begin VB.TextBox Text1 
            BackColor       =   &H80000004&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "Garamond"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   6000
            TabIndex        =   3
            Text            =   "0"
            Top             =   120
            Width           =   5775
         End
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   375
            Left            =   6720
            TabIndex        =   2
            Top             =   1680
            Width           =   2295
         End
      End
   End
   Begin VB.Menu mnucad 
      Caption         =   "Cadastro"
      Begin VB.Menu mnub 
         Caption         =   "Fitas de Backup"
      End
      Begin VB.Menu mnus 
         Caption         =   "Servidor"
      End
      Begin VB.Menu mnum 
         Caption         =   "Máquina"
      End
   End
   Begin VB.Menu mnurel 
      Caption         =   "Relatório"
   End
   Begin VB.Menu mnuret 
      Caption         =   "Retenção"
   End
   Begin VB.Menu mnusair 
      Caption         =   "Sair"
   End
End
Attribute VB_Name = "frmmain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub mnuret_Click()
frmret.Show
End Sub

Private Sub Timer1_Timer()
mes = Array("Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro")
Text1.Text = "São Paulo , " & Day(Date) & " de " & mes(Month(Date) - 1) & " de " & Year(Date) & " - " & Time
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
Select Case Button.Tag
Case 1
   frmcadas.Show
Case 2
   frmgrid.Show
Case 3
    End
End Select
End Sub
