VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form LoginForm 
   Appearance      =   0  'Flat
   BackColor       =   &H00212121&
   BorderStyle     =   0  'None
   ClientHeight    =   3120
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7125
   FillColor       =   &H00212121&
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   12
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00212121&
   Icon            =   "Login.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3120
   ScaleWidth      =   7125
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc LAadodc 
      Height          =   330
      Left            =   1920
      Top             =   2760
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "LAadodc"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CheckBox LC1 
      Appearance      =   0  'Flat
      BackColor       =   &H00212121&
      Caption         =   "Show Password"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   1680
      Width           =   2295
   End
   Begin VB.TextBox LT2 
      Appearance      =   0  'Flat
      BackColor       =   &H00212121&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E1E1E1&
      Height          =   240
      IMEMode         =   3  'DISABLE
      Left            =   3600
      TabIndex        =   1
      Text            =   "Password"
      Top             =   1305
      Width           =   3375
   End
   Begin VB.TextBox LT1 
      Appearance      =   0  'Flat
      BackColor       =   &H00212121&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E1E1E1&
      Height          =   240
      Left            =   3600
      TabIndex        =   0
      Text            =   "Username"
      Top             =   705
      Width           =   3375
   End
   Begin VB.Line LL1 
      BorderColor     =   &H80000011&
      BorderWidth     =   3
      X1              =   3600
      X2              =   6600
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Line LL2 
      BorderColor     =   &H80000011&
      BorderWidth     =   3
      X1              =   3600
      X2              =   6600
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Image LI1 
      Height          =   2175
      Left            =   480
      Stretch         =   -1  'True
      Top             =   480
      Width           =   2175
   End
   Begin VB.Shape LS1 
      BackColor       =   &H00181818&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00181818&
      BorderStyle     =   0  'Transparent
      FillColor       =   &H00181818&
      Height          =   3135
      Left            =   0
      Top             =   0
      Width           =   3135
   End
   Begin VB.Label LL3 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Login"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3600
      TabIndex        =   2
      Top             =   2400
      Width           =   3015
   End
   Begin VB.Shape LS3 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000000FF&
      BorderStyle     =   0  'Transparent
      FillColor       =   &H000000FF&
      Height          =   255
      Left            =   6720
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Width           =   255
   End
   Begin VB.Shape LS2 
      BackColor       =   &H00FFB000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFB000&
      BorderStyle     =   0  'Transparent
      FillColor       =   &H00FFB000&
      Height          =   495
      Left            =   3600
      Shape           =   4  'Rounded Rectangle
      Top             =   2280
      Width           =   3015
   End
End
Attribute VB_Name = "LoginForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Sub FuncLogin()
    On Error GoTo Err
    MainForm.SCA2.Recordset.Find "userregist='" & LT1.Text & "'", , adSearchForward, 1
    If MainForm.SCA2.Recordset.EOF Then
        MsgBox "Incorrect user or password!", vbOKOnly + vbCritical, "Invalid"
        LT2.Text = "Password"
        LT1.Text = ""
        LT1.SetFocus
    Else
        If MainForm.SCA2.Recordset!passwordregist = LT2.Text Then
            MsgBox "Login Success!", vbOKOnly, "Success!"
            MainForm.Show
            LoginForm.Hide
        Else
            MsgBox "Incorrect user or password!", vbOKOnly + vbCritical, "Invalid"
            LT2.Text = "Password"
            LT1.Text = ""
            LT1.SetFocus
        End If
    End If
    Exit Sub
Err: MsgBox "Error in LOGGING IN!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub Form_Activate()
    LT1.SetFocus
End Sub
Private Sub Form_Load()
    On Error GoTo Err
    MDE.Conn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Report.mdb;Persist Security Info=False"
    LAadodc.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Settings.mdb;Persist Security Info=False"
    LAadodc.RecordSource = "Select * from Login"
    LAadodc.Refresh
    MainForm.SCA2.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Settings.mdb;Persist Security Info=False"
    MainForm.SCA2.RecordSource = "Select * from Login"
    MainForm.SCA2.Refresh
    MainForm.SCA3.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Settings.mdb;Persist Security Info=False"
    MainForm.SCA3.RecordSource = "Initial"
    MainForm.SCA3.Refresh
    MainForm.SCA1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Settings.mdb;Persist Security Info=False"
    MainForm.SCA1.RecordSource = "Printer"
    MainForm.SCA1.Refresh
    MainForm.DCA1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Settings.mdb;Persist Security Info=False"
    MainForm.DCA1.RecordSource = "DD"
    MainForm.DCA1.Refresh
    MainForm.DCA2.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Settings.mdb;Persist Security Info=False"
    MainForm.DCA2.RecordSource = "DM"
    MainForm.DCA2.Refresh
    MainForm.SCA4.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Settings.mdb;Persist Security Info=False"
    MainForm.SCA4.RecordSource = "Logo"
    MainForm.SCA4.Refresh
    MainForm.PHCA.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Report.mdb;Persist Security Info=False"
    MainForm.PHCA.RecordSource = "Stock"
    MainForm.PHCA.Refresh
    MainForm.MSCA.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Report.mdb;Persist Security Info=False"
    MainForm.MSCA.RecordSource = "Monthly"
    MainForm.MSCA.Refresh
    MainForm.DSCA.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Report.mdb;Persist Security Info=False"
    MainForm.DSCA.RecordSource = "Daily"
    MainForm.DSCA.Refresh
    MainForm.EPCA.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Item.mdb;Persist Security Info=False"
    MainForm.EPCA.RecordSource = "Item"
    MainForm.EPCA.Refresh
    MainForm.SICA.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Item.mdb;Persist Security Info=False"
    MainForm.SICA.RecordSource = "StockIn"
    MainForm.SICA.Refresh
    CashierForm.CA1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Temp.mdb;Persist Security Info=False"
    CashierForm.CA1.RecordSource = "Trans"
    CashierForm.CA1.Refresh
    CashierForm.CA2.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Temp.mdb;Persist Security Info=False"
    CashierForm.CA2.RecordSource = "Daily"
    CashierForm.CA2.Refresh
    CashierForm.CA3.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Database\Temp.mdb;Persist Security Info=False"
    CashierForm.CA3.RecordSource = "Monthly"
    CashierForm.CA3.Refresh
    If MainForm.SCA4.Recordset.RecordCount > 0 Then
        MainForm.SCA4.Recordset.MoveFirst
        lf = MainForm.SCA4.Recordset!logo
        LI1.Picture = LoadPicture(App.Path & lf)
        MainForm.MIlogo.Picture = LoadPicture(App.Path & lf)
        MainForm.SCI3.Picture = LoadPicture(App.Path & lf)
    End If
    Exit Sub
Err: MsgBox "Database Error: Failed To Connect!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= LS2.Left And X <= LS2.Left + LS2.Width And Y >= LS2.Top And Y <= LS2.Top + LS2.Height Then
        Call FuncLogin
    End If
    If X >= LS3.Left And X <= LS3.Left + LS3.Width And Y >= LS3.Top And Y <= LS3.Top + LS3.Height Then
        End
    End If
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= LS2.Left And X <= (LS2.Left + LS2.Width) And Y >= LS2.Top And Y <= (LS2.Top + LS2.Height) Then
        LS2.BackColor = (&HD0930A)
    Else
        LS2.BackColor = (&HFFB000)
    End If
    If X >= LS3.Left And X <= (LS3.Left + LS3.Width) And Y >= LS3.Top And Y <= (LS3.Top + LS3.Height) Then
        LS3.BackColor = (&H1515AB)
    Else
        LS3.BackColor = (&HFF&)
    End If
End Sub
Private Sub LL3_Click()
    Call FuncLogin
End Sub
Private Sub LT2_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And (keyascii < 65 Or keyascii > 90) And (keyascii < 97 Or keyascii > 122) And keyascii <> 8 And keyascii <> 13 And keyascii <> 32 Then
        keyascii = 0
    End If
    If keyascii = 13 Then
        Call FuncLogin
    ElseIf keyascii = 8 Then
        If LT2.Text = "" Then
            LT1.SetFocus
        End If
    End If
End Sub
Private Sub LT1_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And (keyascii < 65 Or keyascii > 90) And (keyascii < 97 Or keyascii > 122) And keyascii <> 8 And keyascii <> 13 And keyascii <> 32 Then
        keyascii = 0
    End If
    If keyascii = 13 Then
        LT2.SetFocus
    End If
End Sub
Private Sub LT1_LostFocus()
    LL1.BorderColor = (&H80000011)
    If LT1.Text = "" Then
        LT1.Text = "Username"
    End If
End Sub
Private Sub LT2_LostFocus()
    LL2.BorderColor = (&H80000011)
    If LT2.Text = "" Then
        LT2.PasswordChar = ""
        LT2.Text = "Password"
    End If
End Sub
Private Sub LT1_GotFocus()
    LT2.PasswordChar = ""
    LL1.BorderColor = (&HFFB000)
    If LT1.Text = "Username" Then
        LT1.Text = ""
    End If
End Sub
Private Sub LT2_GotFocus()
    LL2.BorderColor = (&HFFB000)
    If LT2.Text = "Password" Then
        LT2.Text = ""
    End If
End Sub
Private Sub LT2_Change()
    If LC1.Value = vbUnchecked Then
        If LT2.Text = "Password" Then
        Else
            LT2.PasswordChar = "*"
        End If
    End If
    If LC1.Value = vbChecked Then
        If LT2.Text = "Password" Then
            LT2.PasswordChar = ""
        End If
    End If
End Sub
Private Sub LC1_click()
    If LC1.Value = vbChecked Then
        LT2.PasswordChar = ""
    Else
        If Not LT2.Text = "Password" Then
            LT2.PasswordChar = "*"
        End If
    End If
End Sub
