VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form MainForm 
   Appearance      =   0  'Flat
   BackColor       =   &H00212121&
   BorderStyle     =   0  'None
   ClientHeight    =   11520
   ClientLeft      =   8565
   ClientTop       =   57555
   ClientWidth     =   20535
   DrawStyle       =   5  'Transparent
   FillColor       =   &H00212121&
   ForeColor       =   &H00000000&
   Icon            =   "Main.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   11522.24
   ScaleMode       =   0  'User
   ScaleWidth      =   1.33373e5
   WindowState     =   2  'Maximized
   Begin VB.Frame HomeContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   14
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.Label HCL7 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "History"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   1230
         TabIndex        =   115
         Top             =   5640
         Width           =   1125
      End
      Begin VB.Label HCL1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Edit Product"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   795
         TabIndex        =   15
         Top             =   2520
         Width           =   2025
      End
      Begin VB.Label HCL6 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Open File"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   16590
         TabIndex        =   109
         Top             =   2520
         Width           =   1605
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Home"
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
         Height          =   480
         Index           =   17
         Left            =   1200
         TabIndex        =   63
         Top             =   480
         Width           =   1065
      End
      Begin VB.Label HCL5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Monthly"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   13620
         TabIndex        =   35
         Top             =   2520
         Width           =   1305
      End
      Begin VB.Label HCL4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Daily"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   10740
         TabIndex        =   34
         Top             =   2520
         Width           =   825
      End
      Begin VB.Label HCL3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Stock Out"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   7200
         TabIndex        =   27
         Top             =   2520
         Width           =   1635
      End
      Begin VB.Image HCicon 
         Height          =   480
         Left            =   480
         Picture         =   "Main.frx":10CA
         Stretch         =   -1  'True
         Top             =   480
         Width           =   480
      End
      Begin VB.Label HCL2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Stock In"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   4290
         TabIndex        =   16
         Top             =   2520
         Width           =   1335
      End
      Begin VB.Shape HCS1 
         BackColor       =   &H00FFBA00&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFBA00&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FFBA00&
         Height          =   2655
         Left            =   480
         Shape           =   4  'Rounded Rectangle
         Top             =   1440
         Width           =   2655
      End
      Begin VB.Shape HCS2 
         BackColor       =   &H00F600C6&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00F600C6&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00F600C6&
         Height          =   2655
         Left            =   3600
         Shape           =   4  'Rounded Rectangle
         Top             =   1440
         Width           =   2655
      End
      Begin VB.Shape HCS3 
         BackColor       =   &H006E00FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H006E00FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H006E00FF&
         Height          =   2655
         Left            =   6720
         Shape           =   4  'Rounded Rectangle
         Top             =   1440
         Width           =   2655
      End
      Begin VB.Shape HCS5 
         BackColor       =   &H0001C0FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H0001C0FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0001C0FF&
         Height          =   2655
         Left            =   12960
         Shape           =   4  'Rounded Rectangle
         Top             =   1440
         Width           =   2655
      End
      Begin VB.Shape HCS4 
         BackColor       =   &H000071FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H000071FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H000071FF&
         Height          =   2655
         Left            =   9840
         Shape           =   4  'Rounded Rectangle
         Top             =   1440
         Width           =   2655
      End
      Begin VB.Shape HCS6 
         BackColor       =   &H00AAFF00&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00AAFF00&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00AAFF00&
         Height          =   2655
         Left            =   16080
         Shape           =   4  'Rounded Rectangle
         Top             =   1440
         Width           =   2655
      End
      Begin VB.Shape HCS7 
         BackColor       =   &H00808080&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808080&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   2655
         Left            =   480
         Shape           =   4  'Rounded Rectangle
         Top             =   4560
         Width           =   2655
      End
   End
   Begin VB.Frame DailySalesContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   38
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin MSAdodcLib.Adodc DSCA 
         Height          =   330
         Left            =   17280
         Top             =   600
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   2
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
         Caption         =   "DSCA"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSDataGridLib.DataGrid DSCDG 
         Bindings        =   "Main.frx":27DB
         Height          =   9135
         Left            =   480
         TabIndex        =   40
         Top             =   960
         Width           =   18615
         _ExtentX        =   32835
         _ExtentY        =   16113
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   0   'False
         Enabled         =   -1  'True
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   9
         BeginProperty Column00 
            DataField       =   "date"
            Caption         =   "Date"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dddddd"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "net"
            Caption         =   "Net Sales"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "qty"
            Caption         =   "Qty"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "capital"
            Caption         =   "Total Capital"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "actual"
            Caption         =   "Actual Cash"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   4
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "initial"
            Caption         =   "Initial"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "em"
            Caption         =   "Extra Money"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column07 
            DataField       =   "profit"
            Caption         =   "Profit"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column08 
            DataField       =   "totprofit"
            Caption         =   "Total Profit"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            BeginProperty Column00 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2025,071
            EndProperty
            BeginProperty Column01 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2160
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1154,835
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2174,74
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2039,811
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2025,071
            EndProperty
            BeginProperty Column06 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2160
            EndProperty
            BeginProperty Column07 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2115,213
            EndProperty
            BeginProperty Column08 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2115,213
            EndProperty
         EndProperty
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Daily Sales"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Index           =   73
         Left            =   480
         TabIndex        =   173
         Top             =   480
         Width           =   1800
      End
      Begin VB.Label DSCL1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Print Daily"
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
         Left            =   15450
         TabIndex        =   43
         Top             =   10680
         Width           =   915
      End
      Begin VB.Label DSCL2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Back"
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
         Left            =   17940
         TabIndex        =   39
         Top             =   10680
         Width           =   465
      End
      Begin VB.Shape DSCS2 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   10560
         Width           =   1815
      End
      Begin VB.Shape DSCS1 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   15000
         Top             =   10560
         Width           =   1815
      End
   End
   Begin VB.Frame MonthlySalesContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   36
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin MSAdodcLib.Adodc MSCA 
         Height          =   330
         Left            =   17280
         Top             =   600
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   2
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
         Caption         =   "MSCA"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSDataGridLib.DataGrid MSCDG 
         Bindings        =   "Main.frx":27EE
         Height          =   9135
         Left            =   480
         TabIndex        =   41
         Top             =   960
         Width           =   18615
         _ExtentX        =   32835
         _ExtentY        =   16113
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   0   'False
         Enabled         =   -1  'True
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "date"
            Caption         =   "Date"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "net"
            Caption         =   "Net Sales"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "qty"
            Caption         =   "Qty"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "capital"
            Caption         =   "Capital"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "em"
            Caption         =   "Extra Money"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "profit"
            Caption         =   "Profit"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "totprofit"
            Caption         =   "Total Profit"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            BeginProperty Column00 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2399,811
            EndProperty
            BeginProperty Column01 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3284,788
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1260,284
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3014,929
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2505,26
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   2505,26
            EndProperty
            BeginProperty Column06 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3000,189
            EndProperty
         EndProperty
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Monthly Sales"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Index           =   19
         Left            =   480
         TabIndex        =   64
         Top             =   480
         Width           =   2280
      End
      Begin VB.Label MSCL1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Print Monthly"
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
         Left            =   15300
         TabIndex        =   42
         Top             =   10680
         Width           =   1185
      End
      Begin VB.Label MSCL2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Back"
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
         Left            =   17940
         TabIndex        =   37
         Top             =   10680
         Width           =   465
      End
      Begin VB.Shape MSCS2 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00181818&
         Height          =   495
         Left            =   17280
         Top             =   10560
         Width           =   1815
      End
      Begin VB.Shape MSCS1 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00181818&
         Height          =   495
         Left            =   15000
         Top             =   10560
         Width           =   1815
      End
   End
   Begin VB.Frame PaymentHistoryContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   28
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.TextBox PHCT1 
         Appearance      =   0  'Flat
         BackColor       =   &H00373737&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   480
         TabIndex        =   100
         Text            =   "Search barcode or product"
         Top             =   10680
         Width           =   5055
      End
      Begin MSAdodcLib.Adodc PHCA 
         Height          =   330
         Left            =   17400
         Top             =   600
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   2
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
         Caption         =   "PHCA"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSDataGridLib.DataGrid PHCDG 
         Bindings        =   "Main.frx":2801
         Height          =   9255
         Left            =   480
         TabIndex        =   30
         Top             =   960
         Width           =   18615
         _ExtentX        =   32835
         _ExtentY        =   16325
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   0   'False
         Enabled         =   -1  'True
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "date"
            Caption         =   "Date"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "ddd, dd mmm yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "time"
            Caption         =   "Time"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   4
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "barcode"
            Caption         =   "Barcode"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "product"
            Caption         =   "Product"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "price"
            Caption         =   "Price"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "quantity"
            Caption         =   "Qty"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            BeginProperty Column00 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3030,236
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3030,236
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3089,764
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   4619,906
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   3149,858
            EndProperty
            BeginProperty Column05 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1035,213
            EndProperty
         EndProperty
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Payment History"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Index           =   23
         Left            =   480
         TabIndex        =   62
         Top             =   480
         Width           =   2640
      End
      Begin VB.Label PHCL1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Back"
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
         Left            =   17940
         TabIndex        =   29
         Top             =   10680
         Width           =   465
      End
      Begin VB.Shape PHCS1 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   495
         Left            =   17280
         Top             =   10560
         Width           =   1815
      End
   End
   Begin VB.Frame OpenFileContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   101
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.FileListBox OFCFLB 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         ForeColor       =   &H00FFFFFF&
         Height          =   9975
         Left            =   13800
         TabIndex        =   104
         Top             =   1080
         Width           =   3015
      End
      Begin VB.DirListBox OFCDLB 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         ForeColor       =   &H00FFFFFF&
         Height          =   9990
         Left            =   13800
         TabIndex        =   103
         Top             =   1080
         Width           =   3015
      End
      Begin VB.TextBox OFCT1 
         Appearance      =   0  'Flat
         BackColor       =   &H00212121&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   10020
         Left            =   480
         MultiLine       =   -1  'True
         TabIndex        =   113
         Top             =   1080
         Width           =   12855
      End
      Begin VB.Label OFCL8 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Back"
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
         Left            =   18000
         TabIndex        =   114
         Top             =   10800
         Width           =   465
      End
      Begin VB.Label OFCL6 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Print"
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
         Left            =   18000
         TabIndex        =   112
         Top             =   9120
         Width           =   435
      End
      Begin VB.Label OFCL7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Delete"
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
         Left            =   17880
         TabIndex        =   111
         Top             =   9960
         Width           =   585
      End
      Begin VB.Shape OFCS7 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   9840
         Width           =   1815
      End
      Begin VB.Label OFCL5 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Open File"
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
         Left            =   17760
         TabIndex        =   110
         Top             =   8280
         Width           =   855
      End
      Begin VB.Label OFCL4 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "OC Backup"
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
         Left            =   17640
         TabIndex        =   108
         Top             =   3720
         Width           =   1035
      End
      Begin VB.Label OFCL3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Previous Invoice"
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
         Left            =   17520
         TabIndex        =   107
         Top             =   2880
         Width           =   1395
      End
      Begin VB.Shape OFCS4 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   3600
         Width           =   1815
      End
      Begin VB.Shape OFCS3 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   2760
         Width           =   1815
      End
      Begin VB.Label OFCL2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Monthly Sales"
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
         Left            =   17520
         TabIndex        =   106
         Top             =   2040
         Width           =   1275
      End
      Begin VB.Label OFCL1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Daily Sales"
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
         Left            =   17640
         TabIndex        =   105
         Top             =   1200
         Width           =   1005
      End
      Begin VB.Image OFCI 
         Height          =   480
         Left            =   480
         Picture         =   "Main.frx":2814
         Stretch         =   -1  'True
         Top             =   480
         Width           =   480
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Open File"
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
         Height          =   480
         Index           =   74
         Left            =   1200
         TabIndex        =   102
         Top             =   480
         Width           =   1770
      End
      Begin VB.Shape OFCS1 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   1080
         Width           =   1815
      End
      Begin VB.Shape OFCS2 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Shape OFCS5 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   8160
         Width           =   1815
      End
      Begin VB.Shape OFCS6 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   9000
         Width           =   1815
      End
      Begin VB.Shape OFCS8 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00373737&
         Height          =   495
         Left            =   17280
         Top             =   10680
         Width           =   1815
      End
   End
   Begin VB.Frame StockOutContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      Caption         =   "Suggestion: It's better to set the price above the lowest price."
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   117
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.TextBox SOCT6 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   780
         Left            =   6960
         TabIndex        =   129
         Top             =   6645
         Width           =   5655
      End
      Begin VB.TextBox SOCT5 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   420
         Left            =   6960
         TabIndex        =   127
         Top             =   5835
         Width           =   5655
      End
      Begin VB.TextBox SOCT1 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   420
         Left            =   6960
         TabIndex        =   121
         Top             =   3195
         Width           =   2175
      End
      Begin VB.TextBox SOCT3 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   540
         Left            =   6960
         MultiLine       =   -1  'True
         TabIndex        =   120
         Top             =   4035
         Width           =   5655
      End
      Begin VB.TextBox SOCT4 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   420
         Left            =   6960
         TabIndex        =   119
         Top             =   4995
         Width           =   5655
      End
      Begin VB.TextBox SOCT2 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd mmm yyyy - ss : mm : hh"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   14345
            SubFormatType   =   0
         EndProperty
         Enabled         =   0   'False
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
         Height          =   420
         Left            =   9480
         TabIndex        =   118
         Top             =   3195
         Width           =   3135
      End
      Begin VB.Label SOCL1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Next"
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
         Left            =   8040
         TabIndex        =   175
         Top             =   8760
         Width           =   435
      End
      Begin VB.Label SOCL2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Back"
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
         Left            =   11160
         TabIndex        =   174
         Top             =   8760
         Width           =   465
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Detail *"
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
         Index           =   20
         Left            =   6960
         TabIndex        =   130
         Top             =   6360
         Width           =   630
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Qty *"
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
         Index           =   16
         Left            =   6960
         TabIndex        =   128
         Top             =   5520
         Width           =   450
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Barcode *"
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
         Index           =   68
         Left            =   6960
         TabIndex        =   126
         Top             =   2880
         Width           =   855
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Date"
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
         Index           =   62
         Left            =   9480
         TabIndex        =   125
         Top             =   2880
         Width           =   405
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Initial Stock"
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
         Index           =   61
         Left            =   6960
         TabIndex        =   124
         Top             =   4680
         Width           =   1020
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Product Name:"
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
         Index           =   59
         Left            =   6960
         TabIndex        =   123
         Top             =   3720
         Width           =   1305
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Stock Out"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Index           =   18
         Left            =   6960
         TabIndex        =   122
         Top             =   2400
         Width           =   1380
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   5775
         Index           =   7
         Left            =   6600
         Top             =   2040
         Width           =   6375
      End
      Begin VB.Shape SOCS2 
         BackColor       =   &H000000FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H000000FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H000000FF&
         Height          =   495
         Left            =   10080
         Top             =   8640
         Width           =   2535
      End
      Begin VB.Shape SOCS1 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   495
         Left            =   6960
         Top             =   8640
         Width           =   2775
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   1215
         Index           =   22
         Left            =   6600
         Top             =   8280
         Width           =   6375
      End
   End
   Begin VB.Frame EditProductContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      Caption         =   "Suggestion: It's better to set the price above the lowest price."
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   7
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.TextBox EPCT10 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   300
         Left            =   15960
         TabIndex        =   46
         Top             =   5950
         Width           =   2655
      End
      Begin VB.TextBox EPCT12 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   300
         Left            =   15960
         TabIndex        =   45
         Top             =   6700
         Width           =   2655
      End
      Begin VB.TextBox EPCT11 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   300
         Left            =   12960
         TabIndex        =   44
         Top             =   6700
         Width           =   2655
      End
      Begin VB.TextBox EPCT3 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   14760
         TabIndex        =   33
         Top             =   3550
         Width           =   735
      End
      Begin MSDataGridLib.DataGrid EPCDG1 
         Bindings        =   "Main.frx":4022
         Height          =   10095
         Left            =   480
         TabIndex        =   32
         Top             =   840
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   17806
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BackColor       =   16777215
         BorderStyle     =   0
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   17
         RowDividerStyle =   1
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   9
         BeginProperty Column00 
            DataField       =   "BARCODE"
            Caption         =   "Barcode"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "SHELFCODE"
            Caption         =   "Shelf"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "PRODUCT"
            Caption         =   "Product"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "LOWERPRICE"
            Caption         =   "Lower Cost"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "PRICE"
            Caption         =   "Price"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "DISCOUNT"
            Caption         =   "Discount"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "QUANTITY"
            Caption         =   "Qty"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column07 
            DataField       =   "MINQUANTITY"
            Caption         =   "Min. Qty"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column08 
            DataField       =   "BRAND"
            Caption         =   "Brand"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            BeginProperty Column00 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1275,024
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   494,929
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   3270,047
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   840,189
            EndProperty
            BeginProperty Column06 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               Object.Visible         =   -1  'True
               ColumnWidth     =   629,858
            EndProperty
            BeginProperty Column07 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   824,882
            EndProperty
            BeginProperty Column08 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1379,906
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc EPCA 
         Height          =   330
         Left            =   10200
         Top             =   480
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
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
         Caption         =   "EPCA"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.TextBox EPCT13 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   12960
         TabIndex        =   31
         Top             =   7400
         Width           =   2655
      End
      Begin VB.TextBox EPCT7 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   14520
         TabIndex        =   26
         Top             =   5230
         Width           =   1095
      End
      Begin VB.TextBox EPCT4 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   15840
         TabIndex        =   20
         Top             =   3550
         Width           =   2775
      End
      Begin VB.TextBox EPCT8 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   15960
         TabIndex        =   19
         Top             =   5230
         Width           =   2655
      End
      Begin VB.TextBox EPCT1 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   12960
         TabIndex        =   13
         Top             =   1560
         Width           =   5655
      End
      Begin VB.TextBox EPCT6 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   12960
         TabIndex        =   12
         Top             =   5230
         Width           =   1215
      End
      Begin VB.TextBox EPCT9 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   12960
         TabIndex        =   11
         Top             =   5950
         Width           =   2655
      End
      Begin VB.TextBox EPCT5 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   540
         Left            =   12960
         MultiLine       =   -1  'True
         TabIndex        =   10
         Top             =   4280
         Width           =   5655
      End
      Begin VB.TextBox EPCT2 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   12960
         TabIndex        =   9
         Top             =   3550
         Width           =   1455
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Edit Product"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Index           =   14
         Left            =   480
         TabIndex        =   60
         Top             =   480
         Width           =   1710
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Search Product"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   13
         Left            =   12960
         TabIndex        =   59
         Top             =   1200
         Width           =   1530
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Suggestion: It's better to set the price above the lowest price."
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Index           =   12
         Left            =   12960
         TabIndex        =   58
         Top             =   8040
         Width           =   4440
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Discount"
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
         Index           =   11
         Left            =   12960
         TabIndex        =   57
         Top             =   7080
         Width           =   765
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Shelf *"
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
         Index           =   10
         Left            =   14760
         TabIndex        =   56
         Top             =   3240
         Width           =   570
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Brand *"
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
         Index           =   9
         Left            =   15840
         TabIndex        =   55
         Top             =   3240
         Width           =   645
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Product Name *"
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
         Index           =   8
         Left            =   12960
         TabIndex        =   54
         Top             =   3960
         Width           =   1380
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Qty *"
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
         Index           =   7
         Left            =   12960
         TabIndex        =   53
         Top             =   4920
         Width           =   450
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Min. Qty *"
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
         Index           =   6
         Left            =   14520
         TabIndex        =   52
         Top             =   4920
         Width           =   885
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Capital *"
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
         Index           =   5
         Left            =   15960
         TabIndex        =   51
         Top             =   4920
         Width           =   735
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Price *"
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
         Index           =   4
         Left            =   12960
         TabIndex        =   50
         Top             =   5640
         Width           =   585
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Recommended Price"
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
         Index           =   3
         Left            =   15960
         TabIndex        =   49
         Top             =   5640
         Width           =   1815
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Highest Price"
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
         Index           =   2
         Left            =   12960
         TabIndex        =   48
         Top             =   6360
         Width           =   1170
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Lowest Price"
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
         Index           =   1
         Left            =   15960
         TabIndex        =   47
         Top             =   6360
         Width           =   1125
      End
      Begin VB.Label EPCL4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   15430
         TabIndex        =   24
         Top             =   9880
         Width           =   705
      End
      Begin VB.Label EPCL5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Delete"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   17520
         TabIndex        =   23
         Top             =   9880
         Width           =   645
      End
      Begin VB.Shape EPCS5 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   855
         Left            =   17040
         Top             =   9600
         Width           =   1545
      End
      Begin VB.Shape EPCS4 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   855
         Left            =   15000
         Top             =   9600
         Width           =   1545
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Barcode *"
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
         Index           =   0
         Left            =   12960
         TabIndex        =   8
         Top             =   3240
         Width           =   855
      End
      Begin VB.Label EPCL1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Back"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   13500
         TabIndex        =   21
         Top             =   9880
         Width           =   525
      End
      Begin VB.Label EPCL2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Add"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   13500
         TabIndex        =   25
         Top             =   9880
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Label EPCL3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Save"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   13500
         TabIndex        =   22
         Top             =   9880
         Visible         =   0   'False
         Width           =   525
      End
      Begin VB.Shape EPCS1 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   855
         Left            =   12960
         Top             =   9600
         Width           =   1575
      End
      Begin VB.Shape EPCS2 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   855
         Left            =   12960
         Top             =   9600
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Shape EPCS3 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   855
         Left            =   12960
         Top             =   9600
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   1455
         Index           =   3
         Left            =   12480
         Top             =   840
         Width           =   6615
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   1815
         Index           =   4
         Left            =   12480
         Top             =   9120
         Width           =   6615
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   5895
         Index           =   5
         Left            =   12480
         Top             =   2760
         Width           =   6615
      End
   End
   Begin VB.Frame StockInContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H004A2925&
      Height          =   11535
      Left            =   960
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.TextBox SICT3 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   375
         Left            =   840
         TabIndex        =   4
         Top             =   2520
         Width           =   3015
      End
      Begin VB.TextBox SICT4 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   375
         Left            =   4200
         MousePointer    =   3  'I-Beam
         TabIndex        =   3
         Top             =   2520
         Width           =   2775
      End
      Begin VB.TextBox SICT2 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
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
         Height          =   375
         Left            =   4200
         MousePointer    =   3  'I-Beam
         TabIndex        =   2
         Top             =   1680
         Width           =   2775
      End
      Begin VB.TextBox SICT1 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   840
         TabIndex        =   1
         Top             =   1680
         Width           =   3015
      End
      Begin MSDataGridLib.DataGrid SICDG 
         Bindings        =   "Main.frx":4035
         Height          =   10095
         Left            =   7800
         TabIndex        =   116
         Top             =   960
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   17806
         _Version        =   393216
         AllowUpdate     =   0   'False
         Appearance      =   0
         BackColor       =   16777215
         BorderStyle     =   0
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   17
         RowDividerStyle =   1
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "BARCODE"
            Caption         =   "Barcode"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "PRODUCT"
            Caption         =   "Product"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "PRICE"
            Caption         =   "Price"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "QUANTITY"
            Caption         =   "Qty"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            BeginProperty Column00 
               Alignment       =   2
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   2520
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   5430,047
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1964,976
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               ColumnAllowSizing=   -1  'True
               Object.Visible         =   -1  'True
               ColumnWidth     =   764,787
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc SICA 
         Height          =   330
         Left            =   17400
         Top             =   600
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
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
         Caption         =   "SICA"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.Label SICL3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Print"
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
         Left            =   3720
         TabIndex        =   176
         Top             =   10200
         Width           =   435
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Barcode *"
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
         Index           =   53
         Left            =   840
         TabIndex        =   69
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Product Name"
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
         Index           =   50
         Left            =   4200
         TabIndex        =   68
         Top             =   1320
         Width           =   1245
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Stock In"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Index           =   48
         Left            =   480
         TabIndex        =   67
         Top             =   480
         Width           =   1140
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Quantity"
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
         Index           =   47
         Left            =   4200
         TabIndex        =   66
         Top             =   2160
         Width           =   735
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Stock In Qty *"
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
         Index           =   52
         Left            =   840
         TabIndex        =   65
         Top             =   2160
         Width           =   1230
      End
      Begin VB.Label SICL2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Back"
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
         Left            =   5340
         TabIndex        =   6
         Top             =   3360
         Width           =   465
      End
      Begin VB.Label SICL1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Next"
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
         Left            =   2160
         TabIndex        =   5
         Top             =   3360
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.Shape SICS2 
         BackColor       =   &H000000FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H000000FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H000000FF&
         Height          =   495
         Left            =   4200
         Top             =   3240
         Width           =   2775
      End
      Begin VB.Shape SICS1 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   495
         Left            =   840
         Top             =   3240
         Visible         =   0   'False
         Width           =   3015
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00373737&
         Height          =   3135
         Index           =   2
         Left            =   480
         Top             =   960
         Width           =   6855
      End
      Begin VB.Shape SICS3 
         BackColor       =   &H00212121&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00212121&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00212121&
         Height          =   735
         Left            =   840
         Top             =   9960
         Width           =   6135
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00373737&
         Height          =   1455
         Index           =   23
         Left            =   480
         Top             =   9600
         Width           =   6855
      End
   End
   Begin VB.Frame DashboardContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   131
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.TextBox DCT2 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "Rp\. ###,###,###"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   14345
            SubFormatType   =   0
         EndProperty
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   15360
         TabIndex        =   137
         Top             =   4440
         Width           =   3375
      End
      Begin VB.TextBox DCT4 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "Rp\. ###,###,###"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   14345
            SubFormatType   =   0
         EndProperty
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   15360
         TabIndex        =   136
         Top             =   8160
         Width           =   3375
      End
      Begin VB.TextBox DCT3 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   15360
         TabIndex        =   135
         Top             =   5160
         Width           =   3375
      End
      Begin VB.TextBox DCT5 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "Rp\. ###,###,###"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   14345
            SubFormatType   =   0
         EndProperty
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   15360
         TabIndex        =   134
         Top             =   8880
         Width           =   3375
      End
      Begin VB.TextBox DCT1 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "Rp\. ###,###,###"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   14345
            SubFormatType   =   0
         EndProperty
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   15360
         TabIndex        =   133
         Top             =   3720
         Width           =   3375
      End
      Begin VB.TextBox DCT6 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   15360
         TabIndex        =   132
         Top             =   9600
         Width           =   3375
      End
      Begin MSDataGridLib.DataGrid DCDG2 
         Bindings        =   "Main.frx":4048
         Height          =   375
         Left            =   18720
         TabIndex        =   138
         Top             =   6720
         Visible         =   0   'False
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "ms"
            Caption         =   "ms"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "mp"
            Caption         =   "mp"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "mo"
            Caption         =   "mo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
            BeginProperty Column02 
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DCDG1 
         Bindings        =   "Main.frx":405B
         Height          =   375
         Left            =   18720
         TabIndex        =   139
         Top             =   2280
         Visible         =   0   'False
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   661
         _Version        =   393216
         ColumnHeaders   =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "ts"
            Caption         =   "ts"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "tp"
            Caption         =   "tp"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "Rp\. ###,###,###"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "to"
            Caption         =   "to"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
            BeginProperty Column02 
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc DCA1 
         Height          =   330
         Left            =   16920
         Top             =   2280
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   2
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
         Caption         =   "DCA1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSAdodcLib.Adodc DCA2 
         Height          =   330
         Left            =   17040
         Top             =   6720
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   2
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
         Caption         =   "DCA2"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   9
         Left            =   13920
         Picture         =   "Main.frx":406E
         Stretch         =   -1  'True
         Top             =   1200
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   8
         Left            =   840
         Picture         =   "Main.frx":65AB
         Stretch         =   -1  'True
         Top             =   9960
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   7
         Left            =   18480
         Picture         =   "Main.frx":7BE1
         Stretch         =   -1  'True
         Top             =   1200
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   6
         Left            =   840
         Picture         =   "Main.frx":9217
         Stretch         =   -1  'True
         Top             =   5520
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   5
         Left            =   9120
         Picture         =   "Main.frx":A84D
         Stretch         =   -1  'True
         Top             =   1200
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   4
         Left            =   840
         Picture         =   "Main.frx":CD8A
         Stretch         =   -1  'True
         Top             =   9120
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   3
         Left            =   840
         Picture         =   "Main.frx":F2C7
         Stretch         =   -1  'True
         Top             =   4680
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   2
         Left            =   840
         Picture         =   "Main.frx":11804
         Stretch         =   -1  'True
         Top             =   3840
         Width           =   360
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   1
         Left            =   840
         Picture         =   "Main.frx":1380A
         Stretch         =   -1  'True
         Top             =   8280
         Width           =   360
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Profit"
         ForeColor       =   &H00C0C0C0&
         Height          =   210
         Index           =   45
         Left            =   5640
         TabIndex        =   172
         Top             =   1800
         Width           =   870
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Sales"
         ForeColor       =   &H00C0C0C0&
         Height          =   210
         Index           =   44
         Left            =   720
         TabIndex        =   171
         Top             =   1800
         Width           =   900
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Orders"
         ForeColor       =   &H00C0C0C0&
         Height          =   210
         Index           =   43
         Left            =   15240
         TabIndex        =   170
         Top             =   1800
         Width           =   1005
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Total Discount"
         ForeColor       =   &H00C0C0C0&
         Height          =   210
         Index           =   42
         Left            =   10440
         TabIndex        =   169
         Top             =   1800
         Width           =   1515
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today's Info"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Index           =   41
         Left            =   840
         TabIndex        =   168
         Top             =   3000
         Width           =   1575
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "This Month's Info"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Index           =   40
         Left            =   840
         TabIndex        =   167
         Top             =   7440
         Width           =   2160
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Profit:"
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
         Index           =   39
         Left            =   840
         TabIndex        =   166
         Top             =   4320
         Width           =   1095
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Sales:"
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
         Index           =   38
         Left            =   840
         TabIndex        =   165
         Top             =   3480
         Width           =   1140
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Orders:"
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
         Index           =   37
         Left            =   840
         TabIndex        =   164
         Top             =   5160
         Width           =   1230
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "This Month Sales:"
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
         Index           =   36
         Left            =   840
         TabIndex        =   163
         Top             =   7920
         Width           =   1575
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "This Month Profit:"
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
         Index           =   35
         Left            =   840
         TabIndex        =   162
         Top             =   8760
         Width           =   1530
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "This Month Orders:"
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
         Index           =   34
         Left            =   840
         TabIndex        =   161
         Top             =   9600
         Width           =   1665
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Settings"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   33
         Left            =   15360
         TabIndex        =   160
         Top             =   3000
         Width           =   855
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Settings"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   32
         Left            =   15360
         TabIndex        =   159
         Top             =   7440
         Width           =   855
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Orders *"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   31
         Left            =   15360
         TabIndex        =   158
         Top             =   4920
         Width           =   1065
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Profit *"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   30
         Left            =   15360
         TabIndex        =   157
         Top             =   4200
         Width           =   960
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Today Sales *"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   29
         Left            =   15360
         TabIndex        =   156
         Top             =   3480
         Width           =   990
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "This Month Sales *"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   28
         Left            =   15360
         TabIndex        =   155
         Top             =   7920
         Width           =   1335
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "This Month Profit *"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   27
         Left            =   15360
         TabIndex        =   154
         Top             =   8640
         Width           =   1305
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "This Month Orders *"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   26
         Left            =   15360
         TabIndex        =   153
         Top             =   9360
         Width           =   1410
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dashboard"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   46
         Left            =   480
         TabIndex        =   152
         Top             =   480
         Width           =   1170
      End
      Begin VB.Label DCL2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Edit"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   16920
         TabIndex        =   151
         Top             =   10320
         Width           =   435
      End
      Begin VB.Label DCL1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Edit"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   16800
         TabIndex        =   150
         Top             =   5880
         Width           =   435
      End
      Begin VB.Shape DCS2 
         BackColor       =   &H0000FF24&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H0000FF24&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FF24&
         Height          =   495
         Left            =   15360
         Top             =   10200
         Width           =   3375
      End
      Begin VB.Shape DCS1 
         BackColor       =   &H0000FF24&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H0000FF24&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FF24&
         Height          =   495
         Left            =   15360
         Top             =   5760
         Width           =   3375
      End
      Begin VB.Label DCL3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Rp. 0 / Rp. 0"
         ForeColor       =   &H80000000&
         Height          =   210
         Left            =   11085
         TabIndex        =   149
         Top             =   4200
         Width           =   2955
      End
      Begin VB.Label DCL4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Rp. 0 / Rp. 0"
         ForeColor       =   &H80000000&
         Height          =   210
         Left            =   11085
         TabIndex        =   148
         Top             =   5040
         Width           =   2955
      End
      Begin VB.Label DCL5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "0 / 0"
         ForeColor       =   &H80000000&
         Height          =   210
         Left            =   11085
         TabIndex        =   147
         Top             =   5880
         Width           =   2955
      End
      Begin VB.Label DCL6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Rp. 0 / Rp. 0"
         ForeColor       =   &H80000000&
         Height          =   210
         Left            =   11115
         TabIndex        =   146
         Top             =   8640
         Width           =   2895
      End
      Begin VB.Label DCL7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Rp. 0 / Rp. 0"
         ForeColor       =   &H80000000&
         Height          =   210
         Left            =   11115
         TabIndex        =   145
         Top             =   9480
         Width           =   2895
      End
      Begin VB.Label DCL8 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "0/0"
         ForeColor       =   &H80000000&
         Height          =   210
         Left            =   11115
         TabIndex        =   144
         Top             =   10320
         Width           =   2895
      End
      Begin VB.Shape DCS7 
         BackColor       =   &H00FF00BB&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FF00BB&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FF00BB&
         Height          =   375
         Left            =   1320
         Shape           =   4  'Rounded Rectangle
         Top             =   9120
         Width           =   135
      End
      Begin VB.Shape DCS6 
         BackColor       =   &H00FBFD01&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FBFD01&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FBFD01&
         Height          =   375
         Left            =   1320
         Shape           =   4  'Rounded Rectangle
         Top             =   8280
         Width           =   135
      End
      Begin VB.Shape DCS8 
         BackColor       =   &H00BA00FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00BA00FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00BA00FF&
         Height          =   375
         Left            =   1320
         Shape           =   4  'Rounded Rectangle
         Top             =   9960
         Width           =   135
      End
      Begin VB.Shape DCS5 
         BackColor       =   &H00BA00FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00BA00FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00BA00FF&
         Height          =   375
         Left            =   1320
         Shape           =   4  'Rounded Rectangle
         Top             =   5520
         Width           =   135
      End
      Begin VB.Shape DCS4 
         BackColor       =   &H00FF00BB&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FF00BB&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FF00BB&
         Height          =   375
         Left            =   1320
         Shape           =   4  'Rounded Rectangle
         Top             =   4680
         Width           =   135
      End
      Begin VB.Shape DCS3 
         BackColor       =   &H00FBFD01&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FBFD01&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FBFD01&
         Height          =   375
         Left            =   1320
         Shape           =   4  'Rounded Rectangle
         Top             =   3840
         Width           =   135
      End
      Begin VB.Image DisplayIcon 
         Height          =   360
         Index           =   0
         Left            =   4320
         Picture         =   "Main.frx":15810
         Stretch         =   -1  'True
         Top             =   1200
         Width           =   360
      End
      Begin VB.Label DCL9 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Rp."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FBFD01&
         Height          =   405
         Left            =   720
         TabIndex        =   143
         Top             =   1320
         Width           =   3495
      End
      Begin VB.Label DCL10 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Rp. 0"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF00BB&
         Height          =   405
         Left            =   5640
         TabIndex        =   142
         Top             =   1320
         Width           =   3375
      End
      Begin VB.Label DCL11 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Rp. 0"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000CAFF&
         Height          =   405
         Left            =   10440
         TabIndex        =   141
         Top             =   1320
         Width           =   3375
      End
      Begin VB.Label DCL12 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "0"
         DataSource      =   "MDAadodc1"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00BA00FF&
         Height          =   405
         Left            =   15240
         TabIndex        =   140
         Top             =   1320
         Width           =   2955
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   1215
         Index           =   9
         Left            =   480
         Top             =   960
         Width           =   4455
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   1215
         Index           =   8
         Left            =   5400
         Top             =   960
         Width           =   4335
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   1215
         Index           =   10
         Left            =   10200
         Top             =   960
         Width           =   4335
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   1215
         Index           =   11
         Left            =   15000
         Top             =   960
         Width           =   4095
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   3975
         Index           =   13
         Left            =   15000
         Top             =   2640
         Width           =   4095
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00181818&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00181818&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00181818&
         Height          =   375
         Index           =   17
         Left            =   1320
         Top             =   5520
         Width           =   12735
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00181818&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00181818&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00181818&
         Height          =   375
         Index           =   18
         Left            =   1320
         Top             =   4680
         Width           =   12735
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00181818&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00181818&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00181818&
         Height          =   375
         Index           =   16
         Left            =   1320
         Top             =   3840
         Width           =   12735
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00181818&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00181818&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00181818&
         Height          =   375
         Index           =   19
         Left            =   1320
         Top             =   8280
         Width           =   12735
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00181818&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00181818&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00181818&
         Height          =   375
         Index           =   20
         Left            =   1320
         Top             =   9120
         Width           =   12735
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00181818&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00181818&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00181818&
         Height          =   375
         Index           =   21
         Left            =   1320
         Top             =   9960
         Width           =   12735
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   3975
         Index           =   14
         Left            =   15000
         Top             =   7080
         Width           =   4095
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   3975
         Index           =   12
         Left            =   480
         Top             =   2640
         Width           =   14055
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H005A322D&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   3975
         Index           =   15
         Left            =   480
         Top             =   7080
         Width           =   14055
      End
   End
   Begin VB.Frame AccessCardContainer 
      Appearance      =   0  'Flat
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   11535
      Left            =   960
      TabIndex        =   17
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.TextBox ACCcode 
         BackColor       =   &H00181818&
         BeginProperty Font 
            Name            =   "Dungeon"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   7440
         PasswordChar    =   "*"
         TabIndex        =   18
         Top             =   5760
         Width           =   4575
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Scan Your Access Card"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   15
         Left            =   7440
         TabIndex        =   61
         Top             =   5400
         Width           =   2490
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFFFFF&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00FFFFFF&
         Height          =   1455
         Index           =   6
         Left            =   6960
         Top             =   5160
         Width           =   5535
      End
   End
   Begin VB.Frame SettingsContainer 
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      ForeColor       =   &H00181818&
      Height          =   11535
      Left            =   960
      TabIndex        =   70
      Top             =   0
      Visible         =   0   'False
      Width           =   19575
      Begin VB.TextBox SCT5 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         DataField       =   "user"
         DataSource      =   "adoregister"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   8040
         MultiLine       =   -1  'True
         TabIndex        =   79
         Top             =   3600
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox SCT8 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         DataField       =   "initial"
         DataSource      =   "SCA3"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   13080
         MultiLine       =   -1  'True
         TabIndex        =   78
         Top             =   4440
         Width           =   3615
      End
      Begin VB.TextBox SCT3 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         DataField       =   "telephone"
         DataSource      =   "SCA1"
         Enabled         =   0   'False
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
         Height          =   495
         Left            =   2880
         MultiLine       =   -1  'True
         TabIndex        =   77
         Top             =   5760
         Width           =   3615
      End
      Begin VB.TextBox SCT4 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         DataField       =   "closing"
         DataSource      =   "SCA1"
         Enabled         =   0   'False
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
         Height          =   1095
         Left            =   2880
         MultiLine       =   -1  'True
         TabIndex        =   76
         Top             =   6720
         Width           =   3615
      End
      Begin VB.TextBox SCT1 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         DataField       =   "company"
         DataSource      =   "SCA1"
         Enabled         =   0   'False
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
         Height          =   495
         Left            =   2880
         MultiLine       =   -1  'True
         TabIndex        =   75
         Top             =   3600
         Width           =   3615
      End
      Begin VB.TextBox SCT2 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         DataField       =   "address"
         DataSource      =   "SCA1"
         Enabled         =   0   'False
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
         Height          =   735
         Left            =   2880
         MultiLine       =   -1  'True
         TabIndex        =   74
         Top             =   4560
         Width           =   3615
      End
      Begin VB.TextBox SCT9 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00373737&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   2415
         Left            =   13080
         MouseIcon       =   "Main.frx":17816
         MousePointer    =   99  'Custom
         MultiLine       =   -1  'True
         TabIndex        =   73
         Text            =   "Main.frx":188E0
         Top             =   5640
         Width           =   255
      End
      Begin VB.TextBox SCI2 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         DataField       =   "logo"
         DataSource      =   "SCA4"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   12840
         TabIndex        =   72
         Top             =   0
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox SCT6 
         Appearance      =   0  'Flat
         BackColor       =   &H00181818&
         BorderStyle     =   0  'None
         DataField       =   "user"
         DataSource      =   "adoregister"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   8040
         TabIndex        =   71
         Top             =   4440
         Visible         =   0   'False
         Width           =   3615
      End
      Begin MSComDlg.CommonDialog SCCD 
         Left            =   12360
         Top             =   -120
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         MaxFileSize     =   32000
      End
      Begin MSAdodcLib.Adodc SCA2 
         Height          =   330
         Left            =   8040
         Top             =   0
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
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
         Caption         =   "SCA2"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSAdodcLib.Adodc SCA1 
         Height          =   330
         Left            =   6360
         Top             =   0
         Visible         =   0   'False
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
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
         Caption         =   "SCA1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSAdodcLib.Adodc SCA3 
         Height          =   330
         Left            =   9600
         Top             =   0
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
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
         Caption         =   "SCA3"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSAdodcLib.Adodc SCA4 
         Height          =   330
         Left            =   11160
         Top             =   0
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
         CommandType     =   8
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
         Caption         =   "SCA4"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSDataGridLib.DataGrid SCDG 
         Bindings        =   "Main.frx":18933
         Height          =   1695
         Left            =   8040
         TabIndex        =   80
         Top             =   6240
         Visible         =   0   'False
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   2990
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   15
         RowDividerStyle =   1
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "userregist"
            Caption         =   "Username"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "passwordregist"
            Caption         =   "Password"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            BeginProperty Column00 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1500,095
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1544,882
            EndProperty
         EndProperty
      End
      Begin VB.Image SCI3 
         Height          =   2280
         Left            =   8760
         Picture         =   "Main.frx":18946
         Stretch         =   -1  'True
         Top             =   4320
         Width           =   2160
      End
      Begin VB.Label SCL2 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Register"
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
         Height          =   255
         Left            =   8040
         TabIndex        =   99
         Top             =   5160
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.Label SCL3 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Delete"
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
         Height          =   255
         Left            =   8040
         TabIndex        =   98
         Top             =   8280
         Visible         =   0   'False
         Width           =   3585
      End
      Begin VB.Label SCL4 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Edit"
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
         Height          =   255
         Left            =   13080
         TabIndex        =   97
         Top             =   5160
         Width           =   3615
      End
      Begin VB.Label SCL1 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Edit"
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
         Height          =   255
         Left            =   2880
         TabIndex        =   96
         Top             =   8280
         Width           =   3585
      End
      Begin VB.Label SCT7 
         BackColor       =   &H00181818&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   13080
         TabIndex        =   95
         Top             =   3600
         Width           =   3600
      End
      Begin VB.Label SCL5 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Select Logo"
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
         Height          =   255
         Left            =   13080
         TabIndex        =   94
         Top             =   8280
         Width           =   3615
      End
      Begin VB.Image SCI 
         Height          =   2160
         Left            =   13920
         Stretch         =   -1  'True
         Top             =   5760
         Width           =   2160
      End
      Begin VB.Label SCL10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Copyright © 2022 One Celsius"
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   8040
         TabIndex        =   93
         Top             =   6600
         Width           =   3555
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Printer"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   21
         Left            =   2880
         TabIndex        =   92
         Top             =   2880
         Width           =   690
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Address *"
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
         Index           =   22
         Left            =   2880
         TabIndex        =   91
         Top             =   4200
         Width           =   855
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Company Name *"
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
         Index           =   25
         Left            =   2880
         TabIndex        =   90
         Top             =   3240
         Width           =   1530
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Closing Remarks *"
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
         Index           =   55
         Left            =   2880
         TabIndex        =   89
         Top             =   6360
         Width           =   1620
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "No. Telephone *"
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
         Index           =   56
         Left            =   2880
         TabIndex        =   88
         Top             =   5400
         Width           =   1380
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "In Use *"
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
         Index           =   57
         Left            =   13080
         TabIndex        =   87
         Top             =   3240
         Width           =   690
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Edit *"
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
         Index           =   58
         Left            =   13080
         TabIndex        =   86
         Top             =   4080
         Width           =   480
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Initial Cash"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   60
         Left            =   13080
         TabIndex        =   85
         Top             =   2880
         Width           =   1140
      End
      Begin VB.Label SCL7 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "New User *"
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
         Left            =   8040
         TabIndex        =   84
         Top             =   3240
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label SCL9 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Edit Station:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   8040
         TabIndex        =   83
         Top             =   5760
         Visible         =   0   'False
         Width           =   1305
      End
      Begin VB.Label SCL6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Register"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   8040
         TabIndex        =   82
         Top             =   2880
         Visible         =   0   'False
         Width           =   885
      End
      Begin VB.Label SCL8 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "New Password *"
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
         Left            =   8040
         TabIndex        =   81
         Top             =   4080
         Visible         =   0   'False
         Width           =   1425
      End
      Begin VB.Shape SCS5 
         BackColor       =   &H00FFBA00&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFBA00&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FFBA00&
         Height          =   495
         Left            =   13080
         Top             =   8160
         Width           =   3600
      End
      Begin VB.Shape SCS4 
         BackColor       =   &H0000FF24&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H0000FF24&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FF24&
         Height          =   495
         Left            =   13080
         Top             =   5040
         Width           =   3615
      End
      Begin VB.Shape SCS2 
         BackColor       =   &H0000FF24&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H0000FF24&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FF24&
         Height          =   495
         Left            =   8040
         Top             =   5040
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.Shape SCS3 
         BackColor       =   &H000000FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H000000FF&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H000000FF&
         Height          =   495
         Left            =   8040
         Top             =   8160
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.Shape SCS1 
         BackColor       =   &H0000FF24&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H0000FF24&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FF24&
         Height          =   495
         Left            =   2880
         Top             =   8160
         Width           =   3615
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   6495
         Index           =   0
         Left            =   2520
         Top             =   2520
         Width           =   4335
      End
      Begin VB.Shape SCS6 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H005A322D&
         Height          =   6495
         Left            =   7680
         Top             =   2520
         Visible         =   0   'False
         Width           =   4335
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00373737&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00373737&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   5
         FillColor       =   &H00373737&
         Height          =   6495
         Index           =   1
         Left            =   12720
         Top             =   2520
         Width           =   4335
      End
   End
   Begin VB.Image MIhome 
      Height          =   480
      Left            =   240
      Picture         =   "Main.frx":361DA
      Stretch         =   -1  'True
      Top             =   3360
      Width           =   480
   End
   Begin VB.Image MIsettings 
      Height          =   480
      Left            =   240
      Picture         =   "Main.frx":378EB
      Stretch         =   -1  'True
      Top             =   5880
      Width           =   480
   End
   Begin VB.Image MIcashier 
      Height          =   480
      Left            =   240
      Picture         =   "Main.frx":39D1C
      Stretch         =   -1  'True
      Top             =   5040
      Width           =   480
   End
   Begin VB.Image MIlogo 
      Height          =   735
      Left            =   120
      Stretch         =   -1  'True
      Top             =   120
      Width           =   735
   End
   Begin VB.Image MIlogout 
      Height          =   480
      Left            =   240
      Picture         =   "Main.frx":3BD22
      Stretch         =   -1  'True
      Top             =   10800
      Width           =   480
   End
   Begin VB.Image MIdashboard 
      Height          =   480
      Left            =   240
      Picture         =   "Main.frx":3D739
      Stretch         =   -1  'True
      Top             =   4200
      Width           =   480
   End
   Begin VB.Shape MS6 
      BackColor       =   &H00212121&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00212121&
      BorderStyle     =   0  'Transparent
      FillColor       =   &H00212121&
      Height          =   975
      Left            =   0
      Top             =   10560
      Width           =   975
   End
   Begin VB.Shape MS5 
      BackColor       =   &H00212121&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00212121&
      BorderStyle     =   0  'Transparent
      FillColor       =   &H005A322D&
      Height          =   735
      Left            =   120
      Top             =   5760
      Width           =   735
   End
   Begin VB.Shape MS2 
      BackColor       =   &H00212121&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00212121&
      FillColor       =   &H005A322D&
      Height          =   735
      Left            =   120
      Top             =   3240
      Width           =   735
   End
   Begin VB.Shape MS4 
      BackColor       =   &H00212121&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00212121&
      BorderStyle     =   0  'Transparent
      FillColor       =   &H005A322D&
      Height          =   735
      Left            =   120
      Top             =   4920
      Width           =   735
   End
   Begin VB.Shape MS3 
      BackColor       =   &H00212121&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00212121&
      BorderStyle     =   0  'Transparent
      FillColor       =   &H005A322D&
      Height          =   735
      Left            =   120
      Top             =   4080
      Width           =   735
   End
End
Attribute VB_Name = "MainForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Form ================= Staging
'Code
Private Sub Form_Load()
    On Error GoTo 0
    Call FuncHome
End Sub

'Menu Bar Container ======================= Production
'Design
Sub FuncCloseHome()
    HomeContainer.Visible = False
    AccessCardContainer.Visible = False
    EditProductContainer.Visible = False
    StockOutContainer.Visible = False
    StockInContainer.Visible = False
    DailySalesContainer.Visible = False
    MonthlySalesContainer.Visible = False
    OpenFileContainer.Visible = False
    PaymentHistoryContainer.Visible = False
    SCL6.Visible = False
    SCL7.Visible = False
    SCL8.Visible = False
    SCT6.Visible = False
    SCT5.Visible = False
    SCS6.Visible = False
    SCS2.Visible = False
    SCL2.Visible = False
    SCL9.Visible = False
    SCDG.Visible = False
    SCL3.Visible = False
    SCS3.Visible = False
    SCI3.Visible = True
    SCL10.Visible = True
End Sub
Sub FuncHome()
    If Not HomeContainer.Visible = True Then
        Call FuncCloseHome
        HomeContainer.Visible = True
        DashboardContainer.Visible = False
        SettingsContainer.Visible = False
        MS2.BackColor = (&H373737)
        MS3.BackColor = (&H212121)
        MS4.BackColor = (&H212121)
        MS5.BackColor = (&H212121)
    End If
End Sub
Sub FuncDashboard()
    On Error GoTo Err
    If Not DashboardContainer.Visible = True Then
        Call FuncCloseHome
        DashboardContainer.Visible = True
        SettingsContainer.Visible = False
        MS2.BackColor = (&H212121)
        MS3.BackColor = (&H373737)
        MS4.BackColor = (&H212121)
        MS5.BackColor = (&H212121)
        If CashierForm.CA2.Recordset.RecordCount > 0 Then
            CashierForm.CA2.Recordset.MoveFirst
            If Not CashierForm.CA2.Recordset!qty = "0" Then
                profito = Val(CashierForm.CA2.Recordset!net - CashierForm.CA2.Recordset!capital)
                DCL9.Caption = Format(CashierForm.CA2.Recordset!net, "Rp\. ###,###,###")
                DCL10.Caption = Format(profito, "Rp\. ###,###,###")
                DCL11.Caption = Format(CashierForm.CA2.Recordset!totdisc, "Rp\. ###,###,###")
                DCL12.Caption = CashierForm.CA2.Recordset!qty
            End If
        End If
        If DCL9.Caption = "Rp." Then
            DCL9.Caption = "Rp. 0"
        End If
        If DCL10.Caption = "Rp. " Then
            DCL10.Caption = "Rp. 0"
        End If
        If DCL11.Caption = "Rp. " Then
            DCL11.Caption = "Rp. 0"
        End If
        If DCL12.Caption = "" Then
            DCL12.Caption = "0"
        End If
        If DCA1.Recordset.RecordCount > 0 Then
            DCA1.Recordset.MoveFirst
            DCT1.Text = Format(DCA1.Recordset!ts, "Rp\. ###,###,###")
            DCT2.Text = Format(DCA1.Recordset!tp, "Rp\. ###,###,###")
            DCT3.Text = DCA1.Recordset!To
        End If
        If DCA2.Recordset.RecordCount > 0 Then
            DCA2.Recordset.MoveFirst
            DCT4.Text = Format(DCA2.Recordset!ms, "Rp\. ###,###,###")
            DCT5.Text = Format(DCA2.Recordset!mp, "Rp\. ###,###,###")
            DCT6.Text = DCA2.Recordset!MO
        End If
        Call FuncRefreshDashboard
    End If
    Exit Sub
Err: MsgBox "Dashboard Error!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncCashier()
    CashierForm.Show
    MainForm.Hide
    Call FuncCloseHome
    Call FuncHome
End Sub
Sub FuncSettings()
     On Error GoTo Err
    If Not SettingsContainer.Visible = True Then
        Call FuncCloseHome
        DashboardContainer.Visible = False
        SettingsContainer.Visible = True
        MS2.BackColor = (&H212121)
        MS3.BackColor = (&H212121)
        MS4.BackColor = (&H212121)
        MS5.BackColor = (&H373737)
        If SCA4.Recordset.RecordCount > 0 Then
            SCA4.Recordset.MoveFirst
            lf = SCA4.Recordset!logo
            SCI.Picture = LoadPicture(App.Path & lf)
            SCI3.Picture = LoadPicture(App.Path & lf)
        End If
        If SCA3.Recordset.RecordCount > 0 Then
            SCA3.Recordset.MoveFirst
            SCT7.Caption = Format(SCA3.Recordset!initial, "Rp\. ###,###,###")
        Else
            SCT7.Caption = "Rp. 0"
        End If
    End If
    Exit Sub
Err: MsgBox "App Setting Error!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncLogout()
confirm = MsgBox("Are You Sure You Want To Logout?", vbYesNo + vbExclamation, "Waiting Confirmation...")
    If confirm = vbYes Then
        MainForm.Hide
        LoginForm.LT1.Text = "Username"
        LoginForm.LT2.Text = "Password"
        LoginForm.Show
        LoginForm.LT1.SetFocus
    Else
        MS6.BackColor = (&H212121)
    End If
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Not MS2.BackColor = (&H373737) Then
        If X >= MS2.Left And X <= (MS2.Left + MS2.Width) And Y >= MS2.Top And Y <= (MS2.Top + MS2.Height) Then
            MS2.BackColor = (&H717171)
        Else
            MS2.BackColor = (&H212121)
        End If
    End If
    If Not MS3.BackColor = (&H373737) Then
        If X >= MS3.Left And X <= (MS3.Left + MS3.Width) And Y >= MS3.Top And Y <= (MS3.Top + MS3.Height) Then
            MS3.BackColor = (&H717171)
        Else
            MS3.BackColor = (&H212121)
        End If
    End If
    If Not MS4.BackColor = (&H373737) Then
        If X >= MS4.Left And X <= (MS4.Left + MS4.Width) And Y >= MS4.Top And Y <= (MS4.Top + MS4.Height) Then
            MS4.BackColor = (&H717171)
        Else
            MS4.BackColor = (&H212121)
        End If
    End If
    If Not MS5.BackColor = (&H373737) Then
        If X >= MS5.Left And X <= (MS5.Left + MS5.Width) And Y >= MS5.Top And Y <= (MS5.Top + MS5.Height) Then
            MS5.BackColor = (&H717171)
        Else
            MS5.BackColor = (&H212121)
        End If
    End If
    If X >= MS6.Left And X <= (MS6.Left + MS6.Width) And Y >= MS6.Top And Y <= (MS6.Top + MS6.Height) Then
        MS6.BackColor = (&H717171)
    Else
        MS6.BackColor = (&H212121)
    End If
End Sub
'Code
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= MS2.Left And X <= MS2.Left + MS2.Width And Y >= MS2.Top And Y <= MS2.Top + MS2.Height Then
            Call FuncHome
    End If
    If X >= MS3.Left And X <= MS3.Left + MS3.Width And Y >= MS3.Top And Y <= MS3.Top + MS3.Height Then
            Call FuncDashboard
    End If
    If X >= MS4.Left And X <= MS4.Left + MS4.Width And Y >= MS4.Top And Y <= MS4.Top + MS4.Height Then
            Call FuncCashier
    End If
    If X >= MS5.Left And X <= MS5.Left + MS5.Width And Y >= MS5.Top And Y <= MS5.Top + MS5.Height Then
            Call FuncSettings
    End If
    If X >= MS6.Left And X <= MS6.Left + MS6.Width And Y >= MS6.Top And Y <= MS6.Top + MS6.Height Then
            Call FuncLogout
    End If
End Sub
Private Sub MIdashboard_Click()
    Call FuncDashboard
End Sub
Private Sub MIcashier_Click()
    Call FuncCashier
End Sub
Private Sub MIhome_Click()
    Call FuncHome
End Sub
Private Sub MIsettings_Click()
    Call FuncSettings
End Sub
Private Sub MIlogout_Click()
    Call FuncLogout
End Sub

 
'Home Container ==================================================================================================== Production
'Design
Private Sub HomeContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If HomeContainer.Visible = True Then
        If X >= HCS1.Left And X <= (HCS1.Left + HCS1.Width) And Y >= HCS1.Top And Y <= (HCS1.Top + HCS1.Height) Then
            HCS1.BackColor = (&HD49800)
        Else
            HCS1.BackColor = (&HFFBA00)
        End If
        If X >= HCS2.Left And X <= (HCS2.Left + HCS2.Width) And Y >= HCS2.Top And Y <= (HCS2.Top + HCS2.Height) Then
            HCS2.BackColor = (&HB90996)
        Else
            HCS2.BackColor = (&HF600C6)
        End If
        If X >= HCS3.Left And X <= (HCS3.Left + HCS3.Width) And Y >= HCS3.Top And Y <= (HCS3.Top + HCS3.Height) Then
            HCS3.BackColor = (&H6713D4)
        Else
            HCS3.BackColor = (&H6E00FF)
        End If
        If X >= HCS4.Left And X <= (HCS4.Left + HCS4.Width) And Y >= HCS4.Top And Y <= (HCS4.Top + HCS4.Height) Then
            HCS4.BackColor = (&HD65D5)
        Else
            HCS4.BackColor = (&H71FF)
        End If
        If X >= HCS5.Left And X <= (HCS5.Left + HCS5.Width) And Y >= HCS5.Top And Y <= (HCS5.Top + HCS5.Height) Then
            HCS5.BackColor = (&HB9ECE)
        Else
            HCS5.BackColor = (&H1C0FF)
        End If
        If X >= HCS6.Left And X <= (HCS6.Left + HCS6.Width) And Y >= HCS6.Top And Y <= (HCS6.Top + HCS6.Height) Then
            HCS6.BackColor = (&HB0DB04)
        Else
            HCS6.BackColor = (&HCAFC03)
        End If
        If X >= HCS7.Left And X <= (HCS7.Left + HCS7.Width) And Y >= HCS7.Top And Y <= (HCS7.Top + HCS7.Height) Then
            HCS7.BackColor = (&H626263)
        Else
            HCS7.BackColor = (&H808080)
        End If
    End If
End Sub
'Code
Sub FuncEditProduct()
    On Error GoTo Err
    HomeContainer.Visible = False
    EditProductContainer.Visible = True
    EPCT1.SetFocus
    EPCA.Recordset.Sort = EPCDG1.Columns(8).DataField & " ASC"
    EPCDG1.Columns(0).Width = 5 / 50 * EPCDG1.Width
    EPCDG1.Columns(1).Width = 3 / 50 * EPCDG1.Width
    EPCDG1.Columns(2).Width = 8 / 50 * EPCDG1.Width
    EPCDG1.Columns(3).Width = 6 / 50 * EPCDG1.Width
    EPCDG1.Columns(4).Width = 6 / 50 * EPCDG1.Width
    EPCDG1.Columns(5).Width = 5 / 50 * EPCDG1.Width
    EPCDG1.Columns(6).Width = 4 / 50 * EPCDG1.Width
    EPCDG1.Columns(7).Width = 4 / 50 * EPCDG1.Width
    EPCDG1.Columns(8).Width = 7 / 50 * EPCDG1.Width
    Exit Sub
Err: MsgBox "Error in OPENING Edit Product Page!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncStockIn()
    On Error GoTo Err
    HomeContainer.Visible = False
    StockInContainer.Visible = True
    SICT1.SetFocus
    SICDG.Columns(0).Width = 5 / 20 * SICDG.Width
    SICDG.Columns(1).Width = 8 / 20 * SICDG.Width
    SICDG.Columns(2).Width = 4 / 20 * SICDG.Width
    SICDG.Columns(3).Width = 2 / 20 * SICDG.Width
    SICDG.HeadFont.Size = SICDG.Width / 900
    SICDG.Font.Size = SICDG.Width / 1000
    Exit Sub
Err: MsgBox "Error in OPENING Stock In Page!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncStockOut()
    StockOutContainer.Visible = True
    HomeContainer.Visible = False
    SOCT1.SetFocus
End Sub
Sub FuncDaily()
     On Error GoTo Err
    DailySalesContainer.Visible = True
    HomeContainer.Visible = False
    DSCDG.Columns(0).Width = 5 / 50 * DSCDG.Width
    DSCDG.Columns(1).Width = 7 / 50 * DSCDG.Width
    DSCDG.Columns(2).Width = 3 / 50 * DSCDG.Width
    DSCDG.Columns(3).Width = 6 / 50 * DSCDG.Width
    DSCDG.Columns(4).Width = 5 / 50 * DSCDG.Width
    DSCDG.Columns(5).Width = 5 / 50 * DSCDG.Width
    DSCDG.Columns(6).Width = 5 / 50 * DSCDG.Width
    DSCDG.Columns(7).Width = 5 / 50 * DSCDG.Width
    DSCDG.Columns(8).Width = 7 / 50 * DSCDG.Width
    Exit Sub
Err: MsgBox "Error in OPENING Daily Sales Page!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncMonthly()
    On erro GoTo Err
    MonthlySalesContainer.Visible = True
    HomeContainer.Visible = False
    MSCDG.Columns(0).Width = 7 / 50 * MSCDG.Width
    MSCDG.Columns(1).Width = 9 / 50 * MSCDG.Width
    MSCDG.Columns(2).Width = 5 / 50 * MSCDG.Width
    MSCDG.Columns(3).Width = 8 / 50 * MSCDG.Width
    MSCDG.Columns(4).Width = 6 / 50 * MSCDG.Width
    MSCDG.Columns(5).Width = 6 / 50 * MSCDG.Width
    MSCDG.Columns(6).Width = 7 / 50 * MSCDG.Width
    Exit Sub
Err: MsgBox "Error in OPENING Monthly Sales Page!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncOpenFile()
    OpenFileContainer.Visible = True
    HomeContainer.Visible = False
End Sub
Sub FuncHistory()
    On Error GoTo Err
    PaymentHistoryContainer.Visible = True
    HomeContainer.Visible = False
    PHCDG.Columns(0).Width = 8 / 50 * PHCDG.Width
    PHCDG.Columns(1).Width = 8 / 50 * PHCDG.Width
    PHCDG.Columns(2).Width = 9 / 50 * PHCDG.Width
    PHCDG.Columns(3).Width = 10 / 50 * PHCDG.Width
    PHCDG.Columns(4).Width = 7 / 50 * PHCDG.Width
    PHCDG.Columns(5).Width = 5 / 50 * PHCDG.Width
    Exit Sub
Err: MsgBox "Error in OPENING Payment History Page!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub HomeContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= HCS1.Left And X <= HCS1.Left + HCS1.Width And Y >= HCS1.Top And Y <= HCS1.Top + HCS1.Height Then
        Call FuncEditProduct
    End If
    If X >= HCS2.Left And X <= HCS2.Left + HCS2.Width And Y >= HCS2.Top And Y <= HCS2.Top + HCS2.Height Then
        Call FuncStockIn
    End If
    If X >= HCS3.Left And X <= HCS3.Left + HCS3.Width And Y >= HCS3.Top And Y <= HCS3.Top + HCS3.Height Then
        Call FuncStockOut
    End If
    If X >= HCS4.Left And X <= HCS4.Left + HCS4.Width And Y >= HCS4.Top And Y <= HCS4.Top + HCS4.Height Then
        Call FuncDaily
    End If
    If X >= HCS5.Left And X <= HCS5.Left + HCS5.Width And Y >= HCS5.Top And Y <= HCS5.Top + HCS5.Height Then
        Call FuncMonthly
    End If
    If X >= HCS6.Left And X <= HCS6.Left + HCS6.Width And Y >= HCS6.Top And Y <= HCS6.Top + HCS6.Height Then
        Call FuncOpenFile
        Call FuncOpenDaily
    End If
    If X >= HCS7.Left And X <= HCS7.Left + HCS7.Width And Y >= HCS7.Top And Y <= HCS7.Top + HCS7.Height Then
        Call FuncHistory
    End If
End Sub
Private Sub HCL1_Click()
    Call FuncEditProduct
End Sub
Private Sub HCL2_Click()
    Call FuncStockIn
End Sub
Private Sub HCL3_Click()
    Call FuncStockOut
End Sub
Private Sub HCL4_Click()
     Call FuncDaily
End Sub
Private Sub HCL5_Click()
     Call FuncMonthly
End Sub
Private Sub HCL6_Click()
     Call FuncOpenFile
     Call FuncOpenDaily
End Sub
Private Sub HCL7_Click()
     Call FuncHistory
End Sub


'Dashboard Container =============================================================================================== Production
'Design
Private Sub DashboardContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If DashboardContainer.Visible = True Then
        If X >= DCS1.Left And X <= (DCS1.Left + DCS1.Width) And Y >= DCS1.Top And Y <= (DCS1.Top + DCS1.Height) Then
            DCS1.BackColor = (&H33D318)
        Else
            DCS1.BackColor = (&HFF24&)
        End If
        If X >= DCS2.Left And X <= (DCS2.Left + DCS2.Width) And Y >= DCS2.Top And Y <= (DCS2.Top + DCS2.Height) Then
            DCS2.BackColor = (&H33D318)
        Else
            DCS2.BackColor = (&HFF24&)
        End If
    End If
End Sub
'Code
Sub FuncRefreshDashboard()
    On Error GoTo Err
    DCA1.Recordset.MoveFirst
    DCA2.Recordset.MoveFirst
    If CashierForm.CA3.Recordset.RecordCount > 0 Then
        profitom = Val(CashierForm.CA3.Recordset!net - CashierForm.CA3.Recordset!capital)
        msc = Val(CashierForm.CA3.Recordset!net) / Val(DCA2.Recordset!ms) * 12735
        mpc = Val(profitom) / Val(DCA2.Recordset!mp) * 12735
        moc = Val(CashierForm.CA3.Recordset!qty) / Val(DCA2.Recordset!MO) * 12735
        If CashierForm.CA3.Recordset!net = "0" Then
            DCL6.Caption = "Rp. 0" & " / " & Format(DCA2.Recordset!ms, "Rp\. ###,###,###")
        Else
            DCL6.Caption = Format(Val(CashierForm.CA3.Recordset!net), "Rp\. ###,###,###") & " / " & Format(DCA2.Recordset!ms, "Rp\. ###,###,###")
        End If
        If profitom = "0" Then
            DCL7.Caption = "Rp. 0" & " / " & Format(DCA2.Recordset!mp, "Rp\. ###,###,###")
        Else
            DCL7.Caption = Format(Val(profitom), "Rp\. ###,###,###") & " / " & Format(DCA2.Recordset!mp, "Rp\. ###,###,###")
        End If
        DCL8.Caption = Val(CashierForm.CA3.Recordset!qty) & " / " & DCA2.Recordset!MO
        DCS6.Width = msc
        DCS7.Width = mpc
        DCS8.Width = moc
    Else
        DCL6.Caption = "Rp. 0" & " / " & Format(DCA2.Recordset!ms, "Rp\. ###,###,###")
        DCL7.Caption = "Rp. 0" & " / " & Format(DCA2.Recordset!mp, "Rp\. ###,###,###")
        DCL8.Caption = "0" & " / " & DCA2.Recordset!MO
        DCS6.Width = 0
        DCS7.Width = 0
        DCS8.Width = 0
    End If
    If CashierForm.CA2.Recordset.RecordCount > 0 Then
        DCL3.Caption = DCL9 & " / " & Format(DCA1.Recordset!ts, "Rp\. ###,###,###")
        DCL4.Caption = DCL10 & " / " & Format(DCA1.Recordset!tp, "Rp\. ###,###,###")
        DCL5.Caption = DCL12 & " / " & DCA1.Recordset!To
        profito = Val(CashierForm.CA2.Recordset!net - CashierForm.CA2.Recordset!capital)
        tsc = Val(CashierForm.CA2.Recordset!net) / Val(DCA1.Recordset!ts) * 12735
        tpc = Val(profito) / Val(DCA1.Recordset!tp) * 12735
        toc = Val(CashierForm.CA2.Recordset!qty) / Val(DCA1.Recordset!To) * 12735
        DCS3.Width = tsc
        DCS4.Width = tpc
        DCS5.Width = toc
    Else
        DCL3.Caption = "Rp. 0" & " / " & Format(DCA1.Recordset!ts, "Rp\. ###,###,###")
        DCL4.Caption = "Rp. 0" & " / " & Format(DCA1.Recordset!tp, "Rp\. ###,###,###")
        DCL5.Caption = "0" & " / " & DCA1.Recordset!To
        DCS3.Width = 0
        DCS4.Width = 0
        DCS5.Width = 0
    End If
    If DCS3.Width > 12735 Then
        DCS3.Width = 12735
    End If
    If DCS4.Width > 12735 Then
        DCS4.Width = 12735
    End If
    If DCS5.Width > 12735 Then
        DCS5.Width = 12735
    End If
    If DCS6.Width > 12735 Then
        DCS6.Width = 12735
    End If
    If DCS7.Width > 12735 Then
        DCS7.Width = 12735
    End If
    If DCS8.Width > 12735 Then
        DCS8.Width = 12735
    End If
    Exit Sub
Err: MsgBox "Error in REFRESHING Dashboard Page!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncEditDialy()
    On erro GoTo Err
    If DCT1.Enabled = False And DCT2.Enabled = False And DCT3.Enabled = False Then
        DCT1.Enabled = True
        DCT2.Enabled = True
        DCT3.Enabled = True
        If DCA1.Recordset.RecordCount > 0 Then
            DCA1.Recordset.MoveFirst
            DCT1.Text = DCA1.Recordset!ts
            DCT2.Text = DCA1.Recordset!tp
            DCT3.Text = DCA1.Recordset!To
        End If
        DCL1.Caption = "Save"
        DCT1.SetFocus
    Else
        If DCT1.Text = "" Or DCT2.Text = "" Or DCT3.Text = "" Then
            MsgBox "Setup Text can't be empty!", vbOKOnly + vbCritical, "Invalid!"
        Else
            If DCA1.Recordset.RecordCount > 0 Then
                DCA1.Recordset.MoveFirst
                DCA1.Recordset.Update
                DCA1.Recordset!ts = Val(DCT1.Text)
                DCA1.Recordset!tp = Val(DCT2.Text)
                DCA1.Recordset!To = Val(DCT3.Text)
                DCA1.Recordset.UpdateBatch
            End If
            DCT1.Enabled = False
            DCT2.Enabled = False
            DCT3.Enabled = False
            DCL1.Caption = "Edit"
            DCT1.Text = Format(DCA1.Recordset!ts, "Rp\. ###,###,###")
            DCT2.Text = Format(DCA1.Recordset!tp, "Rp\. ###,###,###")
            DCT3.Text = DCA1.Recordset!To
        End If
    End If
    Call FuncRefreshDashboard
    Exit Sub
Err: MsgBox "Error in SAVING Daily Goals!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncEditMonthly()
    On Error GoTo Err
    If DCT4.Enabled = False And DCT5.Enabled = False And DCT6.Enabled = False Then
        DCT4.Enabled = True
        DCT5.Enabled = True
        DCT6.Enabled = True
        If DCA2.Recordset.RecordCount > 0 Then
            DCA2.Recordset.MoveFirst
            DCT4.Text = DCA2.Recordset!ms
            DCT5.Text = DCA2.Recordset!mp
            DCT6.Text = DCA2.Recordset!MO
        End If
        DCL2.Caption = "Save"
        DCT4.SetFocus
    Else
        If DCT4.Text = "" Or DCT5.Text = "" Or DCT6.Text = "" Then
            MsgBox "Setup Text can't be empty!", vbOKOnly + vbCritical, "Invalid!"
        Else
            If DCA2.Recordset.RecordCount > 0 Then
                DCA2.Recordset.MoveFirst
                DCA2.Recordset.Update
                DCA2.Recordset!ms = Val(DCT4.Text)
                DCA2.Recordset!mp = Val(DCT5.Text)
                DCA2.Recordset!MO = Val(DCT6.Text)
                DCA2.Recordset.UpdateBatch
            End If
            DCT4.Enabled = False
            DCT5.Enabled = False
            DCT6.Enabled = False
            DCL2.Caption = "Edit"
            DCT4.Text = Format(DCA2.Recordset!ms, "Rp\. ###,###,###")
            DCT5.Text = Format(DCA2.Recordset!mp, "Rp\. ###,###,###")
            DCT6.Text = DCA2.Recordset!MO
        End If
    End If
    Call FuncRefreshDashboard
    Exit Sub
Err: MsgBox "Error in SAVING Monthly Goals!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub DashboardContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= DCS1.Left And X <= DCS1.Left + DCS1.Width And Y >= DCS1.Top And Y <= DCS1.Top + DCS1.Height Then
        Call FuncEditDialy
    End If
    If X >= DCS2.Left And X <= DCS2.Left + DCS2.Width And Y >= DCS2.Top And Y <= DCS2.Top + DCS2.Height Then
        Call FuncEditMonthly
    End If
End Sub
Private Sub DCL1_Click()
     Call FuncEditDialy
End Sub
Private Sub DCL2_Click()
     Call FuncEditMonthly
End Sub


'Edit Product Container ============================================================================================== Production
'Design
Private Sub EditProductContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= EPCS1.Left And X <= (EPCS1.Left + EPCS1.Width) And Y >= EPCS1.Top And Y <= (EPCS1.Top + EPCS1.Height) Then
        EPCS1.BackColor = (&HFF&)
    Else
        EPCS1.BackColor = (&H212121)
    End If
    If X >= EPCS2.Left And X <= (EPCS2.Left + EPCS2.Width) And Y >= EPCS2.Top And Y <= (EPCS2.Top + EPCS2.Height) Then
        EPCS2.BackColor = (&HFF00&)
    Else
        EPCS2.BackColor = (&H212121)
    End If
    If X >= EPCS3.Left And X <= (EPCS3.Left + EPCS3.Width) And Y >= EPCS3.Top And Y <= (EPCS3.Top + EPCS3.Height) Then
        EPCS3.BackColor = (&HFF00&)
    Else
        EPCS3.BackColor = (&H212121)
    End If
    If X >= EPCS4.Left And X <= (EPCS4.Left + EPCS4.Width) And Y >= EPCS4.Top And Y <= (EPCS4.Top + EPCS4.Height) Then
        EPCS4.BackColor = (&HFF&)
    Else
        EPCS4.BackColor = (&H212121)
    End If
    If X >= EPCS5.Left And X <= (EPCS5.Left + EPCS5.Width) And Y >= EPCS5.Top And Y <= (EPCS5.Top + EPCS5.Height) Then
        EPCS5.BackColor = (&HFF&)
    Else
        EPCS5.BackColor = (&H212121)
    End If
End Sub
'Code
Sub FuncClear()
    EPCT5.Text = ""
    EPCT9.Text = ""
    EPCT2.Text = ""
    EPCT6.Text = ""
    EPCT7.Text = ""
    EPCT8.Text = ""
    EPCT4.Text = ""
    EPCT13.Text = ""
    EPCT3.Text = ""
    EPCT12.Text = ""
    EPCT10.Text = ""
    EPCT11.Text = ""
    EPCA.Refresh
End Sub
Sub FuncCancel()
    Call FuncClear
    EPCS3.Visible = False
    EPCS2.Visible = False
    EPCL2.Visible = False
    EPCL3.Visible = False
    EPCL1.Visible = True
    EPCS1.Visible = True
    EPCT1.Text = ""
End Sub
Sub FuncDelete()
    On Error GoTo Err
    If Not EPCA.Recordset.EOF Then
        confirm = MsgBox("Do you want to delete the Product?", vbYesNo + vbCritical, "Waiting Confirmation...")
            If confirm = vbYes Then
                EPCA.Recordset.Delete
                MsgBox "Data Deleted Successfully...", vbInformation, "Deleting Data"
                Call FuncClear
            End If
    End If
    Exit Sub
Err: MsgBox "Error in DELETING Product!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncBack()
    Call FuncClear
    EditProductContainer.Visible = False
    HomeContainer.Visible = True
End Sub
Sub FuncCode1()
    On Error GoTo Err
    EPCA.Recordset.MoveFirst
    EPCT2.Text = EPCA.Recordset!BARCODE
    EPCT5.Text = EPCA.Recordset!PRODUCT
    EPCT4.Text = EPCA.Recordset!BRAND
    EPCT3.Text = EPCA.Recordset!SHELFCODE
    EPCT6.Text = EPCA.Recordset!QUANTITY
    EPCT7.Text = EPCA.Recordset!minquantity
    EPCT8.Text = EPCA.Recordset!LOWERPRICE
    EPCT9.Text = EPCA.Recordset!PRICE
    EPCT13.Text = EPCA.Recordset!discount
    Exit Sub
Err: MsgBox "Code Error: (FuncCode1)", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncCode2()
    On Error GoTo Err
    EPCA.Recordset!BARCODE = EPCT2.Text
    EPCA.Recordset!PRODUCT = EPCT5.Text
    EPCA.Recordset!BRAND = EPCT4.Text
    EPCA.Recordset!SHELFCODE = EPCT3.Text
    EPCA.Recordset!QUANTITY = EPCT6.Text
    EPCA.Recordset!minquantity = EPCT7.Text
    EPCA.Recordset!LOWERPRICE = EPCT8.Text
    EPCA.Recordset!PRICE = EPCT9.Text
    EPCA.Recordset!discount = EPCT13.Text
    EPCA.Recordset.Requery
    EPCS2.Visible = False
    EPCL2.Visible = False
    EPCS3.Visible = False
    EPCL3.Visible = False
    EPCL1.Visible = True
    EPCS1.Visible = True
    Call FuncClear
    Exit Sub
Err: MsgBox "Code Error: (FuncCode2)", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncAdd()
    On Error GoTo Err
    EPCA.Recordset.Find "BARCODE='" & EPCT2.Text & "'", , adSearchForward, 1
    If Not EPCA.Recordset.EOF Then
        MsgBox "Similar barcode found, can't proceed!", vbOKOnly + vbCritical, "Invalid barcode!"
        EPCT2.SetFocus
        EPCT2.Text = ""
        Call FuncCheckBlank
    Else
        If Val(EPCT8.Text) <= Val(EPCT9.Text) Or Val(EPCT8.Text) = Val(EPCT9.Text) Then
            EPCA.Recordset.AddNew
            Call FuncCode2
            EPCT2.SetFocus
        Else
            MsgBox "Can't set price below the lower cost!", vbOKOnly + vbCritical, "Invalid!"
        End If
    End If
    Exit Sub
Err: MsgBox "Error in ADDING Product!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncSave()
    On Error GoTo Err
    If Val(EPCT8.Text) <= Val(EPCT9.Text) Or Val(EPCT8.Text) = Val(EPCT9.Text) Then
        EPCA.Recordset.Update
        Call FuncCode2
        EPCT1.Text = ""
        EPCT1.SetFocus
    Else
        MsgBox "Can't Set Price Below The Lower Cost!", vbOKOnly + vbCritical, "Invalid!"
    End If
    Exit Sub
Err: MsgBox "Error in SAVING Product!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncCheckBlank()
    On Error GoTo Err
    If Not EPCT5.Text = "" And Not EPCT3.Text = "" And Not EPCT9.Text = "" And Not EPCT8.Text = "" And Not EPCT2.Text = "" And Not EPCT6.Text = "" And Not EPCT4.Text = "" Then
        If EPCT1 = "" Then
            EPCS2.Visible = True
            EPCL2.Visible = True
            EPCS3.Visible = False
            EPCL3.Visible = False
            EPCL1.Visible = False
            EPCS1.Visible = False
        ElseIf Not EPCT1 = "" And EPCA.Recordset.RecordCount = 1 Then
            EPCS3.Visible = True
            EPCL3.Visible = True
            EPCS2.Visible = False
            EPCL2.Visible = False
            EPCL1.Visible = False
            EPCS1.Visible = False
        End If
    Else
        EPCS2.Visible = False
        EPCL2.Visible = False
        EPCS3.Visible = False
        EPCL3.Visible = False
        EPCL1.Visible = True
        EPCS1.Visible = True
    End If
    Exit Sub
Err: MsgBox "Error in CHECKING Product Criteria!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub EPCDG1_HeadClick(ByVal ColIndex As Integer)
    On Error GoTo Err
    If EPCA.Recordset.Sort <> EPCDG1.Columns(ColIndex).DataField & " ASC" Then
        EPCA.Recordset.Sort = EPCDG1.Columns(ColIndex).DataField & " ASC"
    Else
        EPCA.Recordset.Sort = EPCDG1.Columns(ColIndex).DataField & " DESC"
    End If
    Exit Sub
Err: MsgBox "Error in SORTING Product!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub EPCT1_Keyup(KeyCode As Integer, Shift As Integer)
    If Not EPCT1.Text = "" Then
        EPCA.Recordset.Filter = "BARCODE like '*" & EPCT1.Text & "*'" & " OR PRODUCT like '*" & EPCT1.Text & "*'"
        If Not EPCA.Recordset.EOF Then
            Call FuncCode1
        End If
    Else
        Call FuncCancel
    End If
    If KeyCode = vbKeyReturn Then
        If Not EPCT1.Text = "" Then
            EPCA.Recordset.Filter = "BARCODE like '*" & EPCT1.Text & "*'" & " OR PRODUCT like '*" & EPCT1.Text & "*'"
            If EPCA.Recordset.EOF Then
                    MsgBox "Data not found!", vbOKOnly + vbCritical, "Unknown!"
                    EPCT1.Text = ""
            End If
        End If
    End If
End Sub
Private Sub EPCT8_Change()
    If Not Val(EPCT8.Text = "") Then
        EPCT12.Text = Val(EPCT8.Text) / 0.95
        EPCT10.Text = Val(EPCT8.Text) / 0.9
        EPCT11.Text = Val(EPCT8.Text) / 0.7
    End If
End Sub
Private Sub EPCT2_KeyPress(keyascii As Integer)
    If keyascii = 13 Then
        EPCA.Recordset.Find "BARCODE='" & EPCT2.Text & "'", , adSearchForward, 1
        If Not EPCA.Recordset.EOF Then
            MsgBox "Similar barcode found, can't proceed!", vbOKOnly + vbCritical, "Invalid barcode!"
            EPCT2.Text = ""
            Call FuncCheckBlank
        Else
            EPCT3.SetFocus
        End If
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT3_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If EPCT3.Text = "" Then
            EPCT2.SetFocus
        End If
    End If
    If keyascii = 13 Then
        EPCT4.SetFocus
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT4_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If EPCT4.Text = "" Then
            EPCT3.SetFocus
        End If
    End If
    If keyascii = 13 Then
        EPCT5.SetFocus
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT5_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If EPCT5.Text = "" Then
            EPCT4.SetFocus
        End If
    End If
    If keyascii = 13 Then
        EPCT6.SetFocus
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT6_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 8 Then
        If EPCT6.Text = "" Then
            EPCT5.SetFocus
        End If
    End If
    If keyascii = 13 Then
        EPCT7.SetFocus
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT7_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 8 Then
        If EPCT7.Text = "" Then
            EPCT6.SetFocus
        End If
    End If
    If keyascii = 13 Then
        EPCT8.SetFocus
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT8_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 8 Then
        If EPCT8.Text = "" Then
            EPCT7.SetFocus
        End If
    End If
    If keyascii = 13 Then
        EPCT9.SetFocus
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT9_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 8 Then
        If EPCT9.Text = "" Then
            EPCT8.SetFocus
        End If
    End If
    If keyascii = 13 Then
        EPCT13.SetFocus
    End If
    Call FuncCheckBlank
End Sub
Private Sub EPCT13_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 8 Then
        If EPCT13.Text = "" Then
            EPCT9.SetFocus
        End If
    End If
    If keyascii = 13 Then
        If EPCS2.Visible = True Then
            Call FuncAdd
        ElseIf EPCS3.Visible = True Then
            Call FuncSave
        End If
    End If
    Call FuncCheckBlank
End Sub
Private Sub EditProductContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If EPCS2.Visible = False And EPCS3.Visible = False Then
        If X >= EPCS1.Left And X <= EPCS1.Left + EPCS1.Width And Y >= EPCS1.Top And Y <= EPCS1.Top + EPCS1.Height Then
            Call FuncBack
        End If
    End If
    If EPCS2.Visible = True Then
        If X >= EPCS2.Left And X <= EPCS2.Left + EPCS2.Width And Y >= EPCS2.Top And Y <= EPCS2.Top + EPCS2.Height Then
            Call FuncAdd
        End If
    End If
    If EPCS3.Visible = True Then
        If X >= EPCS3.Left And X <= EPCS3.Left + EPCS3.Width And Y >= EPCS3.Top And Y <= EPCS3.Top + EPCS3.Height Then
            Call FuncSave
        End If
    End If
    If X >= EPCS4.Left And X <= EPCS4.Left + EPCS4.Width And Y >= EPCS4.Top And Y <= EPCS4.Top + EPCS4.Height Then
        Call FuncCancel
    End If
    If X >= EPCS5.Left And X <= EPCS5.Left + EPCS5.Width And Y >= EPCS5.Top And Y <= EPCS5.Top + EPCS5.Height Then
        Call FuncDelete
    End If
End Sub
Private Sub EPCL1_Click()
    Call FuncBack
End Sub
Private Sub EPCL2_Click()
    Call FuncAdd
End Sub
Private Sub EPCL3_Click()
    Call FuncSave
End Sub
Private Sub EPCL4_Click()
    Call FuncCancel
End Sub
Private Sub EPCL5_Click()
    Call FuncDelete
End Sub


'Stock In Container ================================================================================================== Development
'Design
Private Sub StockInContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= SICS1.Left And X <= (SICS1.Left + SICS1.Width) And Y >= SICS1.Top And Y <= (SICS1.Top + SICS1.Height) Then
        SICS1.BackColor = (&HFFBC00)
    Else
        SICS1.BackColor = (&H212121)
    End If
    If X >= SICS2.Left And X <= (SICS2.Left + SICS2.Width) And Y >= SICS2.Top And Y <= (SICS2.Top + SICS2.Height) Then
        SICS2.BackColor = (&HFF&)
    Else
        SICS2.BackColor = (&H212121)
    End If
    If X >= SICS3.Left And X <= (SICS3.Left + SICS3.Width) And Y >= SICS3.Top And Y <= (SICS3.Top + SICS3.Height) Then
        SICS3.BackColor = (&HFFBC00)
    Else
        SICS3.BackColor = (&H212121)
    End If
End Sub
'Code
Sub FuncClearStockIn()
    SICT1.Text = ""
    SICT2.Text = ""
    SICT3.Text = ""
    SICT4.Text = ""
    SICT3.Enabled = False
    SICS1.Visible = False
End Sub
Sub FuncCountStockIn()
    On Error GoTo Err
    newstock = Val(SICT4.Text) + Val(SICT3.Text)
    SICA.Recordset.AddNew
    SICA.Recordset!BARCODE = SICT1.Text
    SICA.Recordset!PRODUCT = SICT2.Text
    SICA.Recordset!PRICE = EPCA.Recordset!LOWERPRICE
    SICA.Recordset!QUANTITY = SICT3.Text
    EPCA.Recordset.Update
    EPCA.Recordset!QUANTITY = newstock
    Call FuncClearStockIn
    Exit Sub
Err: MsgBox "Error in COUNTING Stock In!", vbOKOnly + vbCritical, "Critical Error!"
End Sub
Sub FuncPrintStockIn()
    On Error GoTo Err
    If SICA.Recordset.RecordCount = 0 Then
        MsgBox "Nothing to print!", vbOKOnly + vbCritical, "No Data!"
    Else
        Printer.CurrentX = 0
        Printer.CurrentY = 0
        Printer.FontSize = 8
        Printer.FontBold = False
        Printer.Print MainForm.SCT1.Text
        Printer.Print Tab(2); MainForm.SCT2.Text
        Printer.Print Tab(2); "                               "; "Stock In";
        Printer.Print Tab(2); "=========================================="
        Printer.Print Tab(2); "Month:        "; Format(Now, "mmmm yyyy")
        Printer.Print Tab(2); "Station:      "; LoginForm.LT1.Text
        Printer.Print Tab(2); "=========================================="
        Printer.Print: Printer.Print
        Printer.Print Tab(2); "Stock In Information:"
        Printer.Print Tab(2); "=================="
        SICA.Recordset.MoveFirst
        sitp = 0
        sitq = 0
        Do Until SICA.Recordset.EOF
            Printer.Print Tab(2); SICA.Recordset!BARCODE; "   "; SICA.Recordset!PRODUCT;
            Printer.Print Tab(2); SICA.Recordset!QUANTITY; "     "; Format(SICA.Recordset!PRICE, "Rp\. ###,###,###");
            sitp = sitp + (SICA.Recordset!PRICE * SICA.Recordset!QUANTITY)
            sitq = sitq + SICA.Recordset!QUANTITY
            SICA.Recordset.Delete
            SICA.Recordset.Update
            SICA.Recordset.MoveNext
        Loop
        Printer.Print Tab(2); "Total Product:"; "             "; sitq;
        Printer.Print Tab(2); "Total Price:"; "                 "; sitp;
        Printer.Print: Printer.Print
        Printer.Print Tab(2); "=========================================="
        Printer.Print Tab(2); "Important: Please keep this receipt."
        Printer.Print Tab(2); ""
        Printer.Print Tab(2); "."
        Printer.EndDoc
    End If
    Exit Sub
Err: MsgBox "Error in PRINTING Stock In!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub StockInContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= SICS1.Left And X <= SICS1.Left + SICS1.Width And Y >= SICS1.Top And Y <= SICS1.Top + SICS1.Height Then
        Call FuncCountStockIn
    End If
    If X >= SICS2.Left And X <= SICS2.Left + SICS2.Width And Y >= SICS2.Top And Y <= SICS2.Top + SICS2.Height Then
        Call FuncClearStockIn
        StockInContainer.Visible = False
        HomeContainer.Visible = True
    End If
    If X >= SICS3.Left And X <= SICS3.Left + SICS3.Width And Y >= SICS3.Top And Y <= SICS3.Top + SICS3.Height Then
        Call FuncPrintStockIn
    End If
End Sub
Private Sub SICT3_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 8 Then
        If SICT3.Text = "" Then
        SICT12.SetFocus
        End If
    End If
    If keyascii = 13 Then
        Call FuncCountStockIn
    End If
End Sub
Private Sub SICT1_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 13 Then
        EPCA.Recordset.Find "BARCODE='" & SICT1.Text & "'", , adSearchForward, 1
        If Not EPCA.Recordset.EOF Then
            SICT2.Text = EPCA.Recordset!PRODUCT
            SICT4.Text = EPCA.Recordset!QUANTITY
            SICT3.Enabled = True
            SICT3.SetFocus
        Else
            MsgBox "Data not found!", vbOKOnly + vbCritical, "Unknown!"
            SICT1.Text = ""
        End If
    End If
End Sub
Private Sub SICT3_Change()
    If SICT3.Text = "" Then
        SICS1.Visible = False
        SICL1.Visible = False
        SICS2.Visible = True
        SICL2.Visible = True
    Else
        SICS1.Visible = True
        SICL1.Visible = True
        SICS2.Visible = False
        SICL2.Visible = False
    End If
End Sub
Private Sub SICL3_Click()
    Call FuncPrintStockIn
End Sub
Private Sub SICL2_Click()
    Call FuncClearStockIn
    StockInContainer.Visible = False
    HomeContainer.Visible = True
End Sub
Private Sub SICL1_Click()
    newstock = Val(SICT4.Text) + Val(SICT3.Text)
    EPCA.Recordset.Update
    EPCA.Recordset!QUANTITY = newstock
    Call FuncClearStockIn
End Sub


'Stock Out Container ================================================================================================== Production
'Design
Private Sub StockOutContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= SOCS2.Left And X <= (SOCS2.Left + SOCS2.Width) And Y >= SOCS2.Top And Y <= (SOCS2.Top + SOCS2.Height) Then
        SOCS2.BackColor = (&HFF&)
    Else
        SOCS2.BackColor = (&H212121)
    End If
    If X >= SOCS1.Left And X <= (SOCS1.Left + SOCS1.Width) And Y >= SOCS1.Top And Y <= (SOCS1.Top + SOCS1.Height) Then
        SOCS1.BackColor = (&HFFBA00)
    Else
        SOCS1.BackColor = (&H212121)
    End If
End Sub
'Code
Sub FuncClearStockOut()
    SOCT1.Enabled = True
    SOCT1.Text = ""
    SOCT2.Text = ""
    SOCT3.Text = ""
    SOCT4.Text = ""
    SOCT5.Text = ""
    SOCT6.Text = ""
End Sub
Sub FuncStockOutBack()
    Call FuncClearStockOut
    StockOutContainer.Visible = False
    HomeContainer.Visible = True
End Sub
Sub FuncStockOutProceed()
    On Error GoTo Err
    If Not SOCT5.Text = "" And Not SOCT6.Text = "" Then
        confirm = MsgBox("Proceed Stock Out?", vbYesNo + vbExclamation, "Waiting Confirmation...")
        If confirm = vbYes Then
            EPCA.Recordset!QUANTITY = EPCA.Recordset!QUANTITY - SOCT5.Text
            Call FuncClearStockOut
            SOCT1.SetFocus
        End If
    Else
        MsgBox "Qty or Detail still empty!", vbOKOnly + vbCritical, "Blank Spaces!"
    End If
    Exit Sub
Err: MsgBox "Error in COUNTING Stock Out!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub StockOutContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= SOCS2.Left And X <= SOCS2.Left + SOCS2.Width And Y >= SOCS2.Top And Y <= SOCS2.Top + SOCS2.Height Then
        Call FuncStockOutBack
    End If
    If X >= SOCS1.Left And X <= SOCS1.Left + SOCS1.Width And Y >= SOCS1.Top And Y <= SOCS1.Top + SOCS1.Height Then
        Call FuncStockOutProceed
    End If
End Sub
Private Sub SOCT1_KeyPress(keyascii As Integer)
    If keyascii = 13 Then
        EPCA.Recordset.Find "BARCODE='" & SOCT1.Text & "'", , adSearchForward, 1
        If Not EPCA.Recordset.EOF Then
            SOCT5.Enabled = True
            SOCT6.Enabled = True
            SOCT5.SetFocus
            SOCT2.Text = Now
            SOCT3.Text = EPCA.Recordset!PRODUCT
            SOCT4.Text = EPCA.Recordset!QUANTITY
            SOCT1.Enabled = False
        Else
            MsgBox "Data not found!", vbOKOnly + vbCritical, "Unknown!"
            SOCT1.Text = ""
        End If
    End If
End Sub
Private Sub SOCT5_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If SOCT5.Text = "" Then
            SOCT1.Enabled = True
            SOCT1.SetFocus
            Call FuncClearStockOut
        End If
    End If
    If keyascii = 13 Then
        SOCT6.SetFocus
    End If
End Sub
Private Sub SOCT6_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If SOCT6.Text = "" Then
            SOCT5.SetFocus
        End If
    End If
    If keyascii = 13 Then
        Call FuncStockOutProceed
    End If
End Sub
Private Sub SOCL1_Click()
    Call FuncStockOutProceed
End Sub
Private Sub SOCL2_Click()
    Call FuncStockOutBack
End Sub


'Daily Sales Container =============================================================================================== Production
'Design
Private Sub DailySalesContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= DSCS2.Left And X <= (DSCS2.Left + DSCS2.Width) And Y >= DSCS2.Top And Y <= (DSCS2.Top + DSCS2.Height) Then
        DSCS2.BackColor = (&HFF&)
    Else
        DSCS2.BackColor = (&H212121)
    End If
    If X >= DSCS1.Left And X <= (DSCS1.Left + DSCS1.Width) And Y >= DSCS1.Top And Y <= (DSCS1.Top + DSCS1.Height) Then
        DSCS1.BackColor = (&HFFBA00)
    Else
        DSCS1.BackColor = (&H212121)
    End If
End Sub
'Code
Sub FuncDailyBack()
    DailySalesContainer.Visible = False
    HomeContainer.Visible = True
End Sub
Sub FuncDailyPrint()
    On Error GoTo Err
    MDRD.Show
    X = App.Path + "\Reports\Daily\" + "Daily Sales " + Format(Now, "dd mmmm yyyy")
    If Not Dir(X + ".htm") <> "" And Not Dir(X + ".html") <> "" Then
        MDRD.ExportReport rptKeyHTML, X, True, True, rptRangeAllPages
    End If
    Exit Sub
Err: MsgBox "Error in PRINTING!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub DailySalesContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= DSCS2.Left And X <= DSCS2.Left + DSCS2.Width And Y >= DSCS2.Top And Y <= DSCS2.Top + DSCS2.Height Then
        Call FuncDailyBack
    End If
    If X >= DSCS1.Left And X <= DSCS1.Left + DSCS1.Width And Y >= DSCS1.Top And Y <= DSCS1.Top + DSCS1.Height Then
        Call FuncDailyPrint
    End If
End Sub
Private Sub DSCL1_Click()
    Call FuncDailyPrint
End Sub
Private Sub DSCL2_Click()
    Call FuncDailyBack
End Sub


'Monthly Sales Container ============================================================================================= Production
'Design
Private Sub MonthlySalesContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= MSCS2.Left And X <= (MSCS2.Left + MSCS2.Width) And Y >= MSCS2.Top And Y <= (MSCS2.Top + MSCS2.Height) Then
        MSCS2.BackColor = (&HFF&)
    Else
        MSCS2.BackColor = (&H212121)
    End If
    If X >= MSCS1.Left And X <= (MSCS1.Left + MSCS1.Width) And Y >= MSCS1.Top And Y <= (MSCS1.Top + MSCS1.Height) Then
        MSCS1.BackColor = (&HFFBA00)
    Else
        MSCS1.BackColor = (&H212121)
    End If
End Sub
'Code
Sub FuncMonthlyBack()
    MonthlySalesContainer.Visible = False
    HomeContainer.Visible = True
End Sub
Sub FuncMonthlyPrint()
    On Error GoTo Err
    MDRM.Show
    X = App.Path + "\Reports\Monthly\" + "Monthly Sales " + Format(Now, "mmmm yyyy")
    If Not Dir(X + ".htm") <> "" And Not Dir(X + ".html") <> "" Then
        MDRM.ExportReport rptKeyHTML, X, True, True, rptRangeAllPages
    End If
    Exit Sub
Err: MsgBox "Error in PRINTING!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub MonthlySalesContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= MSCS2.Left And X <= MSCS2.Left + MSCS2.Width And Y >= MSCS2.Top And Y <= MSCS2.Top + MSCS2.Height Then
        Call FuncMonthlyBack
    End If
    If X >= MSCS1.Left And X <= MSCS1.Left + MSCS1.Width And Y >= MSCS1.Top And Y <= MSCS1.Top + MSCS1.Height Then
        Call FuncMonthlyPrint
    End If
End Sub
Private Sub MSCL2_Click()
    Call FuncMonthlyBack
End Sub
Private Sub MSCL1_Click()
    Call FuncMonthlyPrint
End Sub


'Open File Container ====================================================================================================== Production
'Design
Private Sub OpenFileContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Not OFCS1.BackColor = (&H373737) Then
        If X >= OFCS1.Left And X <= (OFCS1.Left + OFCS1.Width) And Y >= OFCS1.Top And Y <= (OFCS1.Top + OFCS1.Height) Then
            OFCS1.BackColor = (&H717171)
        Else
            OFCS1.BackColor = (&H212121)
        End If
    End If
    If Not OFCS2.BackColor = (&H373737) Then
        If X >= OFCS2.Left And X <= (OFCS2.Left + OFCS2.Width) And Y >= OFCS2.Top And Y <= (OFCS2.Top + OFCS2.Height) Then
            OFCS2.BackColor = (&H717171)
        Else
            OFCS2.BackColor = (&H212121)
        End If
    End If
    If Not OFCS3.BackColor = (&H373737) Then
        If X >= OFCS3.Left And X <= (OFCS3.Left + OFCS3.Width) And Y >= OFCS3.Top And Y <= (OFCS3.Top + OFCS3.Height) Then
            OFCS3.BackColor = (&H717171)
        Else
            OFCS3.BackColor = (&H212121)
        End If
    End If
    If Not OFCS4.BackColor = (&H373737) Then
        If X >= OFCS4.Left And X <= (OFCS4.Left + OFCS4.Width) And Y >= OFCS4.Top And Y <= (OFCS4.Top + OFCS4.Height) Then
            OFCS4.BackColor = (&H717171)
        Else
            OFCS4.BackColor = (&H212121)
        End If
    End If
    If X >= OFCS5.Left And X <= (OFCS5.Left + OFCS5.Width) And Y >= OFCS5.Top And Y <= (OFCS5.Top + OFCS5.Height) Then
        OFCS5.BackColor = (&HFFBA00)
    Else
        OFCS5.BackColor = (&H212121)
    End If
    If X >= OFCS6.Left And X <= (OFCS6.Left + OFCS6.Width) And Y >= OFCS6.Top And Y <= (OFCS6.Top + OFCS6.Height) Then
        OFCS6.BackColor = (&HFFBA00)
    Else
        OFCS6.BackColor = (&H212121)
    End If
    If X >= OFCS7.Left And X <= (OFCS7.Left + OFCS7.Width) And Y >= OFCS7.Top And Y <= (OFCS7.Top + OFCS7.Height) Then
        OFCS7.BackColor = (&HFF)
    Else
        OFCS7.BackColor = (&H212121)
    End If
    If X >= OFCS8.Left And X <= (OFCS8.Left + OFCS8.Width) And Y >= OFCS8.Top And Y <= (OFCS8.Top + OFCS8.Height) Then
        OFCS8.BackColor = (&HFF)
    Else
        OFCS8.BackColor = (&H212121)
    End If
End Sub
'Code
Sub FuncOpenDaily()
    OFCFLB.Visible = True
    OFCDLB.Visible = False
    OFCS1.BackColor = (&H373737)
    OFCS2.BackColor = (&H212121)
    OFCS3.BackColor = (&H212121)
    OFCS4.BackColor = (&H212121)
    OFCFLB.Path = App.Path + "\Receipt\Daily Sales"
    OFCFLB.Refresh
    If OFCFLB.ListCount > 0 Then
        OFCFLB.Selected(0) = True
    End If
End Sub
Sub FuncOpenMonthly()
    OFCFLB.Visible = True
    OFCDLB.Visible = False
    OFCS1.BackColor = (&H212121)
    OFCS2.BackColor = (&H373737)
    OFCS3.BackColor = (&H212121)
    OFCS4.BackColor = (&H212121)
    OFCFLB.Path = App.Path + "\Receipt\Monthly Sales"
    OFCFLB.Refresh
    If OFCFLB.ListCount > 0 Then
        OFCFLB.Selected(0) = True
    End If
End Sub
Sub FuncOpenPreviousInvoice()
    OFCFLB.Visible = True
    OFCDLB.Visible = False
    OFCS1.BackColor = (&H212121)
    OFCS2.BackColor = (&H212121)
    OFCS3.BackColor = (&H373737)
    OFCS4.BackColor = (&H212121)
    OFCFLB.Path = App.Path + "\Receipt\Previous Invoice"
    OFCFLB.Refresh
    If OFCFLB.ListCount > 0 Then
        OFCFLB.Selected(0) = True
    End If
End Sub
Sub FuncOpenBackup()
    On Error GoTo Err
    confirm = MsgBox("Be Careful! Danger Zone, Open Backup?", vbYesNo + vbCritical, "Red Zone!")
    If confirm = vbYes Then
        OFCS1.BackColor = (&H212121)
        OFCS2.BackColor = (&H212121)
        OFCS3.BackColor = (&H212121)
        OFCS4.BackColor = (&H373737)
        OFCFLB.Visible = False
        OFCDLB.Visible = True
        OFCDLB.Path = App.Path + "\Backup"
        OFCDLB.Refresh
    End If
    Exit Sub
Err: MsgBox "Error in OPENING BACKUP Folder!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncOpenTheFile()
    On Error GoTo Err
    If OFCFLB.Visible = True Then
        If OFCFLB.ListCount > 0 Then
            FilePath = OFCFLB.Path + "\" + OFCFLB.FileName
            If Not FilePath = App.Path + "\Receipt\Previous Invoice" And Not FilePath = App.Path + "\Receipt\Monthly Sales" And Not FilePath = App.Path + "\Receipt\Daily Sales" Then
                Dim TextIn As String
                OFCT1.Text = ""
                X = OFCFLB.Path + "\" + OFCFLB.FileName
                Open X For Input As #1
                Do Until EOF(1)
                    Line Input #1, TextIn
                    OFCT1.Text = OFCT1.Text + TextIn + vbCrLf
                Loop
                Close #1
            End If
        End If
    End If
    Exit Sub
Err: MsgBox "Error in OPENING FILE!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncPrintFile()
    On Error GoTo Err
    If OFCFLB.Visible = True Then
        confirm = MsgBox("Are you sure you want to print this file?", vbYesNo + vbExclamation, "Waiting Confirmation...")
        If confirm = vbYes Then
            If OFCT1.Text = "" Then
                MsgBox "Nothing to print! Please open the choosen file!", vbOKOnly + vbInformation, "Print Failed!"
            Else
                Printer.CurrentX = 0
                Printer.CurrentY = 0
                Printer.FontSize = 8
                Printer.FontBold = False
                Printer.Print OFCT1.Text
                Printer.EndDoc
                MsgBox "Print " + OFCFLB.Path + "\" + OFCFLB.FileName + " success!", vbOKOnly + vbInformation, "Print Success!"
            End If
        End If
    End If
    Exit Sub
Err: MsgBox "Error in PRINTING!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncDeleteFile()
    On Error GoTo Err
    If OFCFLB.Visible = True Then
        If OFCFLB.ListCount > 0 Then
            DeletedFilePath = OFCFLB.Path + "\" + OFCFLB.FileName
            If Not DeletedFilePath = App.Path + "\Receipt\Previous Invoice" And Not DeletedFilePath = App.Path + "\Receipt\Monthly Sales" And Not DeletedFilePath = App.Path + "\Receipt\Daily Sales" Then
                confirm = MsgBox("Are you sure you want to delete " + DeletedFilePath + "?", vbYesNo + vbCritical, "Red Zone!")
                If confirm = vbYes Then
                    Kill DeletedFilePath
                    OFCFLB.Refresh
                    If OFCFLB.ListCount > 0 Then
                        OFCFLB.Selected(0) = True
                    End If
                End If
            End If
        End If
    End If
    Exit Sub
Err: MsgBox "Error in DELETING!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncOpenFileBack()
    OpenFileContainer.Visible = False
    HomeContainer.Visible = True
End Sub
Private Sub OpenFileContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= OFCS1.Left And X <= (OFCS1.Left + OFCS1.Width) And Y >= OFCS1.Top And Y <= (OFCS1.Top + OFCS1.Height) Then
        Call FuncOpenDaily
    End If
    If X >= OFCS2.Left And X <= (OFCS2.Left + OFCS2.Width) And Y >= OFCS2.Top And Y <= (OFCS2.Top + OFCS2.Height) Then
        Call FuncOpenMonthly
    End If
    If X >= OFCS3.Left And X <= (OFCS3.Left + OFCS3.Width) And Y >= OFCS3.Top And Y <= (OFCS3.Top + OFCS3.Height) Then
        Call FuncOpenPreviousInvoice
    End If
    If X >= OFCS4.Left And X <= (OFCS4.Left + OFCS4.Width) And Y >= OFCS4.Top And Y <= (OFCS4.Top + OFCS4.Height) Then
        Call FuncOpenBackup
    End If
    If X >= OFCS5.Left And X <= (OFCS5.Left + OFCS5.Width) And Y >= OFCS5.Top And Y <= (OFCS5.Top + OFCS5.Height) Then
        Call FuncOpenTheFile
    End If
    If X >= OFCS6.Left And X <= (OFCS6.Left + OFCS6.Width) And Y >= OFCS6.Top And Y <= (OFCS6.Top + OFCS6.Height) Then
        Call FuncPrintFile
    End If
    If X >= OFCS7.Left And X <= (OFCS7.Left + OFCS7.Width) And Y >= OFCS7.Top And Y <= (OFCS7.Top + OFCS7.Height) Then
        Call FuncDeleteFile
    End If
    If X >= OFCS8.Left And X <= (OFCS8.Left + OFCS8.Width) And Y >= OFCS8.Top And Y <= (OFCS8.Top + OFCS8.Height) Then
        Call FuncOpenFileBack
    End If
End Sub
Private Sub OFCL1_Click()
    Call FuncOpenDaily
End Sub
Private Sub OFCL2_Click()
    Call FuncOpenMonthly
End Sub
Private Sub OFCL3_Click()
    Call FuncOpenPreviousInvoice
End Sub
Private Sub OFCL4_Click()
    Call FuncOpenBackup
End Sub
Private Sub OFCL5_Click()
    Call FuncOpenTheFile
End Sub
Private Sub OFCL6_Click()
    Call FuncPrintFile
End Sub
Private Sub OFCL7_Click()
    Call FuncDeleteFile
End Sub
Private Sub OFCL8_Click()
    Call FuncOpenFileBack
End Sub


'Payment History Container =========================================================================================== Production
'Design
Sub FuncHistoryBack()
    PaymentHistoryContainer.Visible = False
    HomeContainer.Visible = True
End Sub
Private Sub PaymentHistoryContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= PHCS1.Left And X <= (PHCS1.Left + PHCS1.Width) And Y >= PHCS1.Top And Y <= (PHCS1.Top + PHCS1.Height) Then
        PHCS1.BackColor = (&HFF&)
    Else
        PHCS1.BackColor = (&H212121)
    End If
End Sub
'Code
Private Sub PHCT1_Keyup(KeyCode As Integer, Shift As Integer)
    On Error GoTo Err
    If Not PHCT1.Text = "" And Not PHCT1.Text = "Search barcode or product" Then
        PHCA.Recordset.Filter = "BARCODE like '*" & PHCT1.Text & "*'" & " OR PRODUCT like '*" & PHCT1.Text & "*'"
        If KeyCode = vbKeyReturn Then
            If PHCA.Recordset.EOF Then
                MsgBox "Product name or barcode has no record!", vbOKOnly + vbCritical, "Search failed!"
                PHCT1.Text = ""
            End If
        End If
    Else
        PHCA.Refresh
    End If
    Exit Sub
Err: MsgBox "Error in SEARCHING!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub PaymentHistoryContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= PHCS1.Left And X <= PHCS1.Left + PHCS1.Width And Y >= PHCS1.Top And Y <= PHCS1.Top + PHCS1.Height Then
        Call FuncHistoryBack
    End If
End Sub
Private Sub PHCL1_Click()
    Call FuncHistoryBack
End Sub
Private Sub PHCT1_LostFocus()
    If PHCT1.Text = "" Then
        PHCT1.Text = "Search barcode or product"
    End If
End Sub
Private Sub PHCT1_GotFocus()
    If PHCT1.Text = "Search barcode or product" Then
        PHCT1.Text = ""
    End If
End Sub


'Settings Container ================================================================================================ Development
'Design
Private Sub SettingsContainer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If SettingsContainer.Visible = True Then
        If X >= SCS2.Left And X <= (SCS2.Left + SCS2.Width) And Y >= SCS2.Top And Y <= (SCS2.Top + SCS2.Height) Then
            SCS2.BackColor = (&H33D318)
        Else
            SCS2.BackColor = (&HFF24&)
        End If
        If X >= SCS3.Left And X <= (SCS3.Left + SCS3.Width) And Y >= SCS3.Top And Y <= (SCS3.Top + SCS3.Height) Then
            SCS3.BackColor = (&H1212E0)
        Else
            SCS3.BackColor = (&HFF&)
        End If
        If X >= SCS1.Left And X <= (SCS1.Left + SCS1.Width) And Y >= SCS1.Top And Y <= (SCS1.Top + SCS1.Height) Then
            SCS1.BackColor = (&H33D318)
        Else
            SCS1.BackColor = (&HFF24&)
        End If
        If X >= SCS4.Left And X <= (SCS4.Left + SCS4.Width) And Y >= SCS4.Top And Y <= (SCS4.Top + SCS4.Height) Then
            SCS4.BackColor = (&H33D318)
        Else
            SCS4.BackColor = (&HFF24&)
        End If
        If X >= SCS5.Left And X <= (SCS5.Left + SCS5.Width) And Y >= SCS5.Top And Y <= (SCS5.Top + SCS5.Height) Then
            SCS5.BackColor = (&HD49800)
        Else
            SCS5.BackColor = (&HFFBA00)
        End If
    End If
End Sub
'Code
Sub FuncRegStation()
    On Error GoTo Err
    If SCT5.Text = "" Or SCT6.Text = "" Then
        MsgBox "User Or Password Can't Be Blank!", vbOKOnly + vbCritical, "Warning!"
    Else
        SCA2.Recordset.AddNew
        SCA2.Recordset!userregist = SCT5.Text
        SCA2.Recordset!passwordregist = SCT6.Text
        SCT5.Text = ""
        SCT6.Text = ""
        LoginForm.Show
        MainForm.Hide
    End If
    Exit Sub
Err: MsgBox "Error in REGISTERING!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncDelStation()
    On Error GoTo Err
confirm = MsgBox("Do you want to delete the Station?", vbYesNo + vbExclamation, "Waiting Confirmation...")
    If confirm = vbYes Then
        SCA2.Recordset.Delete
        MsgBox "Station Deleted Successfully...", vbInformation, "Deleting Station"
    End If
    Exit Sub
Err: MsgBox "Error in DELETING", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncSavePrint()
    On Error GoTo Err
        If SCT1.Enabled = False And SCT2.Enabled = False And SCT3.Enabled = False And SCT4.Enabled = False Then
            SCT1.Enabled = True
            SCT2.Enabled = True
            SCT3.Enabled = True
            SCT4.Enabled = True
            SCL1.Caption = "Save"
            SCT1.SetFocus
        Else
            If SCT1.Text = "" And SCT2.Text = "" And SCT3.Text = "" And SCT4.Text = "" Then
                MsgBox "Text can't be empty!", vbOKOnly + vbCritical, "Invalid!"
            Else
                If SCA1.Recordset.RecordCount > 0 Then
                    SCA1.Recordset.MoveFirst
                    SCA1.Recordset.Update
                    SCA1.Recordset!closing = SCT4.Text
                    SCA1.Recordset!telephone = SCT3.Text
                    SCA1.Recordset!address = SCT2.Text
                    SCA1.Recordset!company = SCT1.Text
                    MsgBox "Data has been saved!", vbOKOnly, "Saved!"
                End If
                SCT1.Enabled = False
                SCT2.Enabled = False
                SCT3.Enabled = False
                SCT4.Enabled = False
                SCL1.Caption = "Edit"
            End If
        End If
        Exit Sub
Err: MsgBox "Error in SAVING!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncInitialMoney()
    On Error GoTo Err
    If SCT8.Enabled = False Then
        SCT8.Enabled = True
        SCL4.Caption = "Save"
        SCT8.SetFocus
    Else
        If SCT8.Text = "" Then
            MsgBox "Initial Cash can't be empty!", vbOKOnly + vbCritical, "Invalid!"
        Else
            If SCA3.Recordset.RecordCount > 0 Then
                SCA3.Recordset.MoveFirst
                SCA3.Recordset.Update
                SCA3.Recordset!initial = SCT8.Text
                SCA3.Recordset.UpdateBatch
            End If
            SCT8.Enabled = False
            SCL4.Caption = "Edit"
            SCT7.Caption = Format(SCT8.Text, "Rp\. ###,###,###")
        End If
    End If
    Exit Sub
Err: MsgBox "Error in SAVING!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncChangeLogo()
    On Error GoTo Err
    SCCD.Filter = "Picture File | *.jpg;*.ico;*.bmp;*.gif;"
    SCCD.ShowOpen
    If SCCD.FileName <> "" Then
        SCI.Picture = LoadPicture(SCCD.FileName)
        If SCA4.Recordset.RecordCount = 0 Then
            SCA4.Recordset.AddNew
            SCA4.Recordset!logo = SCCD.FileName
        Else
            SCA4.Recordset.MoveFirst
            SCA4.Recordset.Update
            SCA4.Recordset!logo = SCCD.FileName
            SCA4.Recordset.UpdateBatch
        End If
    End If
    Exit Sub
Err: MsgBox "Error in CHANGING!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub SettingsContainer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If X >= SCS2.Left And X <= SCS2.Left + SCS2.Width And Y >= SCS2.Top And Y <= SCS2.Top + SCS2.Height Then
            Call FuncRegStation
    End If
    If X >= SCS3.Left And X <= SCS3.Left + SCS3.Width And Y >= SCS3.Top And Y <= SCS3.Top + SCS3.Height Then
            Call FuncDelStation
    End If
    If X >= SCS1.Left And X <= SCS1.Left + SCS1.Width And Y >= SCS1.Top And Y <= SCS1.Top + SCS1.Height Then
            Call FuncSavePrint
    End If
    If X >= SCS4.Left And X <= SCS4.Left + SCS4.Width And Y >= SCS4.Top And Y <= SCS4.Top + SCS4.Height Then
            Call FuncInitialMoney
    End If
    If X >= SCS5.Left And X <= SCS5.Left + SCS5.Width And Y >= SCS5.Top And Y <= SCS5.Top + SCS5.Height Then
            Call FuncChangeLogo
    End If
End Sub
Private Sub SCT1_KeyPress(keyascii As Integer)
    If keyascii = 13 Then
        SCT2.SetFocus
    End If
End Sub
Private Sub SCT2_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If SCT2.Text = "" Then
            SCT1.SetFocus
        End If
    End If
    If keyascii = 13 Then
        SCT3.SetFocus
    End If
End Sub
Private Sub SCT3_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If SCT3.Text = "" Then
            SCT2.SetFocus
        End If
    End If
    If keyascii = 13 Then
        SCT4.SetFocus
    End If
End Sub
Private Sub SCT4_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If SCT4.Text = "" Then
            SCT3.SetFocus
        End If
    End If
End Sub
Private Sub SCI3_Click()
    SettingsContainer.Visible = False
    AccessCardContainer.Visible = True
    ACCcode.SetFocus
End Sub
Private Sub SCT8_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
    If keyascii = 13 Then
        Call FuncInitialMoney
    End If
    If keyascii = 27 Then
        Call FuncInitialMoney
    End If
End Sub
Private Sub SCT5_KeyPress(keyascii As Integer)
    If keyascii = 13 Then
        SCT6.SetFocus
    End If
End Sub
Private Sub SCT6_KeyPress(keyascii As Integer)
    If keyascii = 8 Then
        If SCT6.Text = "" Then
            SCT5.SetFocus
        End If
    End If
End Sub
Private Sub SCL1_Click()
    Call FuncSavePrint
End Sub
Private Sub SCL2_Click()
    Call FuncRegStation
End Sub
Private Sub SCL3_Click()
    Call FuncDelStation
End Sub
Private Sub SCL4_Click()
    Call FuncInitialMoney
End Sub
Private Sub SCL5_Click()
    Call FuncChangeLogo
End Sub


'Access Card Container ========================== Production
'Code
Private Sub ACCcode_KeyPress(keyascii As Integer)
    If keyascii = 13 Then
        If ACCcode.Text = "vyllo003" Then
            AccessCardContainer.Visible = False
            SettingsContainer.Visible = True
            SCL6.Visible = True
            SCL7.Visible = True
            SCL8.Visible = True
            SCT6.Visible = True
            SCT5.Visible = True
            SCT5.SetFocus
            SCS6.Visible = True
            SCS2.Visible = True
            SCL2.Visible = True
            SCL9.Visible = True
            SCDG.Visible = True
            SCL3.Visible = True
            SCS3.Visible = True
            SCI3.Visible = False
            SCL10.Visible = False
            ACCcode.Text = ""
            SCDG.Columns(0).Width = 22 / 50 * SCDG.Width
            SCDG.Columns(1).Width = 22 / 50 * SCDG.Width
        End If
    End If
    If keyascii = 27 Then
        If ACCcode.Text = "" Then
            SettingsContainer.Visible = True
            AccessCardContainer.Visible = False
        End If
    End If
End Sub

