VERSION 5.00
Begin VB.Form ChangeForm 
   Appearance      =   0  'Flat
   BackColor       =   &H00212121&
   BorderStyle     =   0  'None
   Caption         =   "un"
   ClientHeight    =   2760
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6975
   FillColor       =   &H00FFFFFF&
   ForeColor       =   &H00212121&
   Icon            =   "Change.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   6975
   StartUpPosition =   2  'CenterScreen
   Begin VB.Shape CS1 
      BorderColor     =   &H00FFBA00&
      BorderWidth     =   2
      Height          =   2295
      Left            =   240
      Top             =   240
      Width           =   6495
   End
   Begin VB.Label CL1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total Change:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   480
      Width           =   6495
   End
   Begin VB.Label CHL1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   48
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   6495
   End
End
Attribute VB_Name = "ChangeForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Keypress(keyascii As Integer)
    If keyascii = 13 Then
        Unload Me
        CashierForm.CT6.Text = ""
        CashierForm.CT1.Text = ""
        CashierForm.CT2.Text = ""
        CashierForm.CT3.Text = ""
        CashierForm.CT4.Text = ""
        CashierForm.CL2.Caption = ""
        CashierForm.CL1.Caption = "Rp. 0"
        CashierForm.CT5.Text = ""
        CashierForm.CT6.Enabled = False
        CashierForm.CT1.Enabled = True
        CashierForm.CT1.SetFocus
    End If
End Sub
