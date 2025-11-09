VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form CashierForm 
   Appearance      =   0  'Flat
   BackColor       =   &H00212121&
   BorderStyle     =   0  'None
   ClientHeight    =   11520
   ClientLeft      =   9945
   ClientTop       =   10545
   ClientWidth     =   20535
   FillColor       =   &H00212121&
   FillStyle       =   0  'Solid
   Icon            =   "Cashier.frx":0000
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   ScaleHeight     =   10000
   ScaleMode       =   0  'User
   ScaleWidth      =   10000
   WhatsThisHelp   =   -1  'True
   WindowState     =   2  'Maximized
   Begin VB.TextBox CT5 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   450
      Left            =   16920
      TabIndex        =   20
      Top             =   1440
      Width           =   3015
   End
   Begin VB.Frame CF1 
      Appearance      =   0  'Flat
      BackColor       =   &H00181818&
      BorderStyle     =   0  'None
      Caption         =   "Cashier - Masempomart"
      ForeColor       =   &H00181818&
      Height          =   11175
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   20535
      Begin VB.Frame CF2 
         Appearance      =   0  'Flat
         BackColor       =   &H004C4BEF&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1215
         Left            =   7920
         TabIndex        =   21
         Top             =   5160
         Visible         =   0   'False
         Width           =   4815
         Begin VB.TextBox CT7 
            Appearance      =   0  'Flat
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
            Height          =   330
            Left            =   360
            TabIndex        =   22
            Top             =   600
            Width           =   4095
         End
         Begin VB.Label DisplayLabel 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "Actual Cash"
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
            Index           =   13
            Left            =   360
            TabIndex        =   23
            Top             =   240
            Width           =   1260
         End
      End
      Begin MSAdodcLib.Adodc CA1 
         Height          =   330
         Left            =   11520
         Top             =   720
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
         Caption         =   "CA1"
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
      Begin VB.Timer CT 
         Interval        =   1000
         Left            =   11520
         Top             =   240
      End
      Begin VB.TextBox CT2 
         Appearance      =   0  'Flat
         BackColor       =   &H00373737&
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
         Height          =   330
         Left            =   2520
         TabIndex        =   16
         Top             =   9600
         Width           =   6135
      End
      Begin VB.TextBox CT6 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   465
         Left            =   16920
         TabIndex        =   4
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox CT4 
         Appearance      =   0  'Flat
         BackColor       =   &H00373737&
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
         Height          =   330
         Left            =   2520
         TabIndex        =   3
         Top             =   10560
         Width           =   6135
      End
      Begin VB.TextBox CT3 
         Appearance      =   0  'Flat
         BackColor       =   &H00373737&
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
         Height          =   330
         Left            =   2520
         TabIndex        =   2
         Top             =   10080
         Width           =   6135
      End
      Begin VB.TextBox CT1 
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
         Height          =   330
         Left            =   2520
         TabIndex        =   1
         Top             =   9120
         Width           =   6135
      End
      Begin MSDataGridLib.DataGrid CDG 
         Bindings        =   "Cashier.frx":10CA
         Height          =   7815
         Left            =   240
         TabIndex        =   15
         Top             =   1080
         Width           =   16095
         _ExtentX        =   28390
         _ExtentY        =   13785
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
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
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "tbarcode"
            Caption         =   "Barcode"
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
         BeginProperty Column01 
            DataField       =   "tproduct"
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
            DataField       =   "tprice"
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
         BeginProperty Column03 
            DataField       =   "tquantity"
            Caption         =   "QTY"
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
            DataField       =   "tdiscount"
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
         BeginProperty Column05 
            DataField       =   "ttotalprice"
            Caption         =   "Total Price"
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
            AllowFocus      =   0   'False
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            BeginProperty Column00 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   2009,764
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   4364,788
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   2324,977
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   659,906
            EndProperty
            BeginProperty Column04 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   2564,788
            EndProperty
            BeginProperty Column05 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   3509,858
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc CA2 
         Height          =   330
         Left            =   12720
         Top             =   720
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
         Caption         =   "CA2"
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
      Begin MSDataGridLib.DataGrid CDG2 
         Bindings        =   "Cashier.frx":10DC
         Height          =   255
         Left            =   15360
         TabIndex        =   19
         Top             =   480
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   450
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   20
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
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "price"
            Caption         =   "price"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "Rp\. ###,###,###.-"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   14345
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "qty"
            Caption         =   "qty"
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
            DataField       =   "capital"
            Caption         =   "capital"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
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
            AllowFocus      =   0   'False
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            RecordSelectors =   0   'False
            BeginProperty Column00 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   2819,906
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   494,929
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   3420,284
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc CA3 
         Height          =   330
         Left            =   13920
         Top             =   720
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
         Caption         =   "CA3"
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
      Begin MSAdodcLib.Adodc CAadodc4 
         Height          =   330
         Left            =   15120
         Top             =   720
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
         Caption         =   "CAadodc4"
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
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Cash:"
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
         Left            =   16920
         TabIndex        =   24
         Top             =   1920
         Width           =   510
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Special Code:"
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
         Left            =   16920
         TabIndex        =   18
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Price:"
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
         Left            =   240
         TabIndex        =   17
         Top             =   9600
         Width           =   510
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "NOTIFICATION"
         BeginProperty Font 
            Name            =   "Microsoft YaHei"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   4
         Left            =   16920
         TabIndex        =   14
         Top             =   3480
         Width           =   1740
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00FFBA00&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFBA00&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FFBA00&
         Height          =   5655
         Index           =   1
         Left            =   16560
         Top             =   3240
         Width           =   3735
      End
      Begin VB.Label DisplayLabel 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "MASEMPOMART SYSTEM"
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
         Index           =   6
         Left            =   17160
         TabIndex        =   13
         Top             =   10200
         Width           =   2535
      End
      Begin VB.Label DisplayLabel 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Version : 1.0.0"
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
         Height          =   495
         Index           =   5
         Left            =   17160
         TabIndex        =   12
         Top             =   9600
         Width           =   2535
      End
      Begin VB.Label CL2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   16920
         TabIndex        =   11
         Top             =   720
         Width           =   3015
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Total Discount:"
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
         Left            =   16920
         TabIndex        =   10
         Top             =   480
         Width           =   1305
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Quantity:"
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
         Left            =   240
         TabIndex        =   9
         Top             =   10560
         Width           =   795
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
         Index           =   9
         Left            =   240
         TabIndex        =   8
         Top             =   10080
         Width           =   1305
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Barcode:"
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
         Left            =   240
         TabIndex        =   7
         Top             =   9120
         Width           =   780
      End
      Begin VB.Label DisplayLabel 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL :"
         BeginProperty Font 
            Name            =   "Microsoft YaHei"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   2415
      End
      Begin VB.Label CL1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Rp. 0"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   540
         Left            =   240
         TabIndex        =   5
         Top             =   480
         Width           =   1140
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00FFBA00&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFBA00&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FFBA00&
         Height          =   2775
         Index           =   0
         Left            =   16560
         Top             =   240
         Width           =   3735
      End
      Begin VB.Shape DisplayShape 
         BackColor       =   &H00FFBA00&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFBA00&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H00FFBA00&
         Height          =   1815
         Index           =   2
         Left            =   16560
         Top             =   9120
         Width           =   3735
      End
   End
   Begin VB.Label DisplayLabel 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Time : "
      BeginProperty Font 
         Name            =   "Microsoft YaHei"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   11
      Left            =   240
      TabIndex        =   28
      Top             =   11237
      Width           =   735
   End
   Begin VB.Label CL4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Microsoft YaHei"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF9500&
      Height          =   285
      Left            =   4800
      TabIndex        =   27
      Top             =   11237
      Width           =   60
   End
   Begin VB.Label DisplayLabel 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "User : "
      BeginProperty Font 
         Name            =   "Microsoft YaHei"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   12
      Left            =   3840
      TabIndex        =   26
      Top             =   11237
      Width           =   735
   End
   Begin VB.Label CL3 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Microsoft YaHei"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF9500&
      Height          =   375
      Left            =   1200
      TabIndex        =   25
      Top             =   11237
      Width           =   2535
   End
End
Attribute VB_Name = "CashierForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Form
'Code
Private Sub Form_Activate()
    On Error GoTo Err
    CDG.HeadFont.Size = CDG.Width / 2300
    CDG.Font.Size = CDG.Width / 2400
    CDG.Columns(0).Width = 2.5 / 20 * CDG.Width
    CDG.Columns(1).Width = 5.3 / 20 * CDG.Width
    CDG.Columns(2).Width = 2 / 20 * CDG.Width
    CDG.Columns(3).Width = 1.5 / 20 * CDG.Width
    CDG.Columns(4).Width = 3 / 20 * CDG.Width
    CDG.Columns(5).Width = 5 / 20 * CDG.Width
    CL4 = LoginForm.LT1.Text
    CT1.SetFocus
    Call FuncTotalOutput
    Exit Sub
Err: MsgBox "Sizing Error!", vbOKOnly + vbInformation, "Not Affected Error!"
End Sub
Private Sub CT_Timer()
    On Error GoTo Err
    If CashierForm.Visible = True Then
        X = Format$(DateSerial(Year(Now), Month(Now) + 1, 0), "dd")
        chckmnth = Format(Now, "mmmm yyyy")
        MainForm.MSCA.Recordset.Find "date='" & chckmnth & "'"
        If MainForm.MSCA.Recordset.EOF Then
            dt = Format(Now, "dd")
            If dt = X Then
                Call FuncMonthlyClosing
            End If
        End If
    End If
    CL3.Caption = Format(Now, "General date")
    theTime = TimeValue(Now)
    If theTime = #11:59:59 PM# Then
        If Not CA2.Recordset!qty = "0" Then
            Call FuncDailyClosing
        End If
    End If
    If theTime = #11:29:59 PM# Then
        MsgBox "Please stand by, 30 minutes to count the ACTUAL CASH!", vbOKOnly + vbExclamation, "Actual Cash Reminder"
    End If
    Exit Sub
Err: MsgBox "Error in Monthly Closing or Time Validity or Computer Time has been CHANGED!", vbOKOnly + vbCritical, "Error!"
End Sub


'CashierForm
'Code
Sub FuncBackup()
    On Error GoTo Err
    Dim filesystemobject As Object
    Set filesystemobject = CreateObject("Scripting.filesystemobject")
    SourcePath = App.Path + "\Database*"
    DestinationPath = App.Path + "\Backup"
    filesystemobject.CopyFolder SourcePath, DestinationPath
    X = App.Path + "\Backup\" + "OC Backup " + Format(Now, "dd mmmm yyyy")
    n = 1
    If Not filesystemobject.FolderExists(X) Then
        Name App.Path + "\Backup\Database" As X
    Else
        While filesystemobject.FolderExists(X)
            X = App.Path + "\Backup\" + "OC Backup " + Format(Now, "dd mmmm yyyy")
            Y = " (" & n & ")"
            X = X & Y
            n = n + 1
        Wend
        Name App.Path + "\Backup\Database" As X
    End If
    Exit Sub
Err: MsgBox "Error in BACKUP DATA!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncTotalOutput()
    On Error GoTo Err
    If Not CA1.Recordset.EOF Then
        CA1.Recordset.MoveFirst
        While Not CA1.Recordset.EOF
            tot = tot + Val(CA1.Recordset!ttotalprice)
            totdisc = totdisc + Val(CA1.Recordset!tdiscount)
            CA1.Recordset.MoveNext
        Wend
        CL2.Caption = Format(totdisc, "Rp\. ###,###,###")
        CL1.Caption = Format(tot, "Rp\. ###,###,###")
    End If
    If CL1.Caption = "" Or CA1.Recordset.RecordCount = 0 Then
        CL1.Caption = "Rp. 0"
    End If
    Exit Sub
Err: MsgBox "Error in Calculating Total Price!", vbOKOnly + vbCritical, "Critical Error!"
End Sub
Sub FuncClear()
    CT6.Text = ""
    CL2.Caption = ""
    CT4.Text = ""
    CT3.Text = ""
    CT1.Text = ""
    CT2.Text = ""
    CT5.Text = ""
End Sub
Sub FuncTransaction()
    On Error GoTo Err
    Dim filesystemobject As Object
    Set filesystemobject = CreateObject("Scripting.filesystemobject")
    X = App.Path + "\Receipt\Previous Invoice\" + "Invoice " + X + Format(Now, "dd mmmm yyyy hh.mm AM/PM")
    Open X For Output As #1
    Printer.CurrentX = 0
    Printer.CurrentY = 0
    Printer.FontSize = 8
    Printer.FontBold = False
    Printer.Print MainForm.SCT1.Text
    Printer.Print Tab(2); MainForm.SCT2.Text
    Printer.Print Tab(2); MainForm.SCT3.Text;
    Printer.Print Tab(1); "---------------------------------------------------------------------"
    Printer.Print Tab(2); CL3.Caption; "                                           "; LoginForm.LT1.Text
    Printer.Print Tab(1); "---------------------------------------------------------------------"
    Print #1, MainForm.SCT1.Text
    Print #1, Tab(2); MainForm.SCT2.Text
    Print #1, Tab(2); MainForm.SCT3.Text;
    Print #1, Tab(1); "---------------------------------------------------------------------"
    Print #1, Tab(2); CL3.Caption; "                                           "; LoginForm.LT1.Text
    Print #1, Tab(1); "---------------------------------------------------------------------"
    CA1.Recordset.MoveFirst
    Do Until CA1.Recordset.EOF
        MainForm.PHCA.Recordset.AddNew
        MainForm.PHCA.Recordset!BARCODE = CA1.Recordset!tbarcode
        MainForm.PHCA.Recordset!PRODUCT = CA1.Recordset!tproduct
        MainForm.PHCA.Recordset!PRICE = CA1.Recordset!ttotalprice
        MainForm.PHCA.Recordset!QUANTITY = CA1.Recordset!tquantity
        MainForm.PHCA.Recordset!Time = Now
        MainForm.PHCA.Recordset!Date = Now
        Printer.Print Tab(2); CA1.Recordset!tbarcode; "   "; CA1.Recordset!tproduct;
        Printer.Print Tab(2); CA1.Recordset!tquantity; "     "; Format(CA1.Recordset!tprice, "Rp\. ###,###,###"); "     "; Format(CA1.Recordset!tdiscount, "Rp\. ###,###,###"); "     "; Format(Val(CA1.Recordset!tprice * CA1.Recordset!tquantity - CA1.Recordset!tdiscount), "Rp\. ###,###,###")
        Print #1, Tab(2); CA1.Recordset!tbarcode; "   "; CA1.Recordset!tproduct;
        Print #1, Tab(2); CA1.Recordset!tquantity; "     "; Format(CA1.Recordset!tprice, "Rp\. ###,###,###"); "     "; Format(CA1.Recordset!tdiscount, "Rp\. ###,###,###"); "     "; Format(Val(CA1.Recordset!tprice * CA1.Recordset!tquantity - CA1.Recordset!tdiscount), "Rp\. ###,###,###")
        MainForm.EPCA.Recordset.Find "BARCODE='" & CA1.Recordset!tbarcode & "'", , adSearchForward, 1
        MainForm.EPCA.Recordset!QUANTITY = MainForm.EPCA.Recordset!QUANTITY - CA1.Recordset!tquantity
        CA2.Recordset.MoveFirst
        CA2.Recordset.Update
        CA2.Recordset!qty = Val(CA2.Recordset!qty) + Val(CA1.Recordset!tquantity)
        CA2.Recordset!capital = Val(CA2.Recordset!capital) + Val(MainForm.EPCA.Recordset!LOWERPRICE) * Val(CA1.Recordset!tquantity)
        CA2.Recordset!net = Val(CA2.Recordset!net) + Val(CA1.Recordset!ttotalprice)
        CA2.Recordset!totdisc = Val(CA2.Recordset!totdisc) + Val(CA1.Recordset!tdiscount)
        CA1.Recordset.Delete
        CA1.Recordset.Update
        CA1.Recordset.MoveNext
    Loop
    Printer.Print Tab(1); "---------------------------------------------------------------------"
    Printer.Print Tab(2); "Total Discount:"; "             "; CL2.Caption;
    Printer.Print Tab(2); "Total Harga:"; "                 "; CL1.Caption;
    Printer.Print Tab(2); "Kembali:"; "                       "; ChangeForm.CHL1.Caption;
    Printer.Print Tab(1); "---------------------------------------------------------------------"
    Printer.Print Tab(3); MainForm.SCT4.Text;
    Printer.Print Tab(2); "                      "; "Barang Yang Sudah Dibeli";
    Printer.Print Tab(2); "                "; "Tidak Dapat Ditukar/Dikembalikan";
    Printer.Print Tab(2); ""
    Printer.Print Tab(2); "."
    Printer.EndDoc
    Print #1, Tab(1); "---------------------------------------------------------------------"
    Print #1, Tab(2); "Total Discount:"; "             "; CL2.Caption;
    Print #1, Tab(2); "Total Harga:"; "                 "; CL1.Caption;
    Print #1, Tab(2); "Kembali:"; "                       "; ChangeForm.CHL1.Caption;
    Print #1, Tab(1); "---------------------------------------------------------------------"
    Print #1, Tab(3); MainForm.SCT4.Text;
    Print #1, Tab(2); "                      "; "Barang Yang Sudah Dibeli";
    Print #1, Tab(2); "                "; "Tidak Dapat Ditukar/Dikembalikan";
    Print #1, Tab(2); ""
    Print #1, Tab(2); "."
    Close #1
Err: MsgBox "Error in Proceeding Transaction or PRINTING Invoice!", vbOKOnly + vbCritical, "Critical Error!"
End Sub
Sub FuncDailyClosing()
    On Error GoTo Err
    Dim filesystemobject As Object
    Set filesystemobject = CreateObject("Scripting.filesystemobject")
    X = App.Path + "\Receipt\Daily Sales\" + "Daily Sales " + Format(Now, "dd mmmm yyyy")
    Open X For Output As #1
    Call FuncBackup
    CA2.Recordset.MoveFirst
    CT1.Enabled = False
    CF2.Visible = True
    CT7.SetFocus
    MainForm.DSCA.Recordset.AddNew
    MainForm.DSCA.Recordset!Date = Now
    Printer.CurrentX = 0
    Printer.CurrentY = 0
    Printer.FontSize = 8
    Printer.FontBold = False
    Printer.Print MainForm.SCT1.Text
    Printer.Print Tab(2); MainForm.SCT2.Text
    Printer.Print Tab(2); "                               "; "Daily Sales";
    Printer.Print Tab(2); "=========================================="
    Printer.Print Tab(2); "Date:         "; Format(Now, "dddd, dd mmmm yyyy")
    Printer.Print Tab(2); "Station:      "; LoginForm.LT1.Text
    Printer.Print Tab(2); "=========================================="
    Printer.Print: Printer.Print
    Printer.Print Tab(2); "Transaction Information:"
    Printer.Print Tab(2); "==================="
    Print #1, MainForm.SCT1.Text
    Print #1, Tab(2); MainForm.SCT2.Text
    Print #1, Tab(2); "                               "; "Daily Sales";
    Print #1, Tab(2); "=========================================="
    Print #1, Tab(2); "Date:         "; Format(Now, "dddd, dd mmmm yyyy")
    Print #1, Tab(2); "Station:      "; LoginForm.LT1.Text
    Print #1, Tab(2); "=========================================="
    Print #1, ""
    Print #1, ""
    Print #1, Tab(2); "Transaction Information:"
    Print #1, Tab(2); "==================="
    Exit Sub
Err: MsgBox "Error in PRINTING Daily Closing!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncMonthlyClosing()
    On Error GoTo Err
    If CashierForm.Visible = True Then
        Dim filesystemobject As Object
        Set filesystemobject = CreateObject("Scripting.filesystemobject")
        X = App.Path + "\Receipt\Monthly Sales\" + "Monthly Sales " + Format(Now, "mmmm")
        Open X For Output As #1
        CA3.Recordset.MoveFirst
        ns = Val(CA3.Recordset!net)
        qty = Val(CA3.Recordset!qty)
        cap = Val(CA3.Recordset!capital)
        em = Val(CA3.Recordset!em)
        pro = Val(CA3.Recordset!profit)
        tot = Val(CA3.Recordset!totprofit)
        Printer.CurrentX = 0
        Printer.CurrentY = 0
        Printer.FontSize = 8
        Printer.FontBold = False
        Printer.Print MainForm.SCT1.Text
        Printer.Print Tab(2); MainForm.SCT2.Text
        Printer.Print Tab(2); "                                 "; "Monthly Sales";
        Printer.Print Tab(2); "=========================================="
        Printer.Print Tab(2); "Month:        "; Format(Now, "mmmm yyyy")
        Printer.Print Tab(2); "Station:      "; LoginForm.LT1.Text
        Printer.Print Tab(2); "=========================================="
        Printer.Print: Printer.Print
        Printer.Print Tab(2); "Transaction Information:"
        Printer.Print Tab(2); "==================="
        Printer.Print Tab(2); "Net Sales:"; "                "; Format(ns, "Rp\. ###,###,###");
        Printer.Print Tab(2); "."
        Printer.Print Tab(2); "Total Item Sold:"; "        "; qty;
        Printer.Print Tab(2); "."
        Printer.Print Tab(2); "Total Capital:"; "            "; Format(cap, "Rp\. ###,###,###");
        Printer.Print Tab(2); "."
        Printer.Print Tab(2); "Total Discount:"; "         "; Format(disc, "Rp\. ###,###,###");
        Printer.Print Tab(2); "."
        Printer.Print Tab(2); "Extra Money:"; "           "; Format(em, "Rp\. ###,###,###");
        Printer.Print Tab(2); "."
        Printer.Print Tab(2); "Profit:"; "                       "; Format(pro, "Rp\. ###,###,###");
        Printer.Print Tab(2); "."
        Printer.Print Tab(2); "Total Profit:"; "              "; Format(tot, "Rp\. ###,###,###");
        Printer.Print: Printer.Print
        Printer.Print Tab(2); "=========================================="
        Printer.Print Tab(2); "Important: Please keep this receipt."
        Printer.Print Tab(2); ""
        Printer.Print Tab(2); "."
        Printer.EndDoc
        Print #1, MainForm.SCT1.Text
        Print #1, Tab(2); MainForm.SCT2.Text
        Print #1, Tab(2); "                                 "; "Monthly Sales";
        Print #1, Tab(2); "=========================================="
        Print #1, Tab(2); "Month:        "; Format(Now, "mmmm yyyy")
        Print #1, Tab(2); "Station:      "; LoginForm.LT1.Text
        Print #1, Tab(2); "=========================================="
        Print #1, ""
        Print #1, ""
        Print #1, Tab(2); "Transaction Information:"
        Print #1, Tab(2); "==================="
        Print #1, Tab(2); "Net Sales:"; "                "; Format(ns, "Rp\. ###,###,###");
        Print #1, Tab(2); "."
        Print #1, Tab(2); "Total Item Sold:"; "        "; qty;
        Print #1, Tab(2); "."
        Print #1, Tab(2); "Total Capital:"; "            "; Format(cap, "Rp\. ###,###,###");
        Print #1, Tab(2); "."
        Print #1, Tab(2); "Total Discount:"; "         "; Format(disc, "Rp\. ###,###,###");
        Print #1, Tab(2); "."
        Print #1, Tab(2); "Extra Money:"; "           "; Format(em, "Rp\. ###,###,###");
        Print #1, Tab(2); "."
        Print #1, Tab(2); "Profit:"; "                       "; Format(pro, "Rp\. ###,###,###");
        Print #1, Tab(2); "."
        Print #1, Tab(2); "Total Profit:"; "              "; Format(tot, "Rp\. ###,###,###");
        Print #1, ""
        Print #1, ""
        Print #1, Tab(2); "=========================================="
        Print #1, Tab(2); "Important: Please keep this receipt."
        Print #1, Tab(2); ""
        Print #1, Tab(2); "."
        Close #1
        MainForm.MSCA.Recordset.AddNew
        MainForm.MSCA.Recordset!Date = Format(Now, "mmmm yyyy")
        MainForm.MSCA.Recordset!net = ns
        MainForm.MSCA.Recordset!qty = qty
        MainForm.MSCA.Recordset!capital = cap
        MainForm.MSCA.Recordset!profit = pro
        MainForm.MSCA.Recordset!totprofit = tot
        MainForm.MSCA.Recordset!em = em
        CA3.Recordset.MoveFirst
        CA3.Recordset.Update
        CA3.Recordset!qty = "0"
        CA3.Recordset!capital = "0"
        CA3.Recordset!net = "0"
        CA3.Recordset!profit = "0"
        CA3.Recordset!totprofit = "0"
        CA3.Recordset!em = "0"
        CT1.Enabled = True
        CT1.SetFocus
    End If
    Exit Sub
Err: MsgBox "Error in PRINTING Monthly Closing!", vbOKOnly + vbCritical, "Error!"
End Sub
Sub FuncKeyboardEsc()
    CT1.Text = CA1.Recordset!tbarcode
    CT3.Text = CA1.Recordset!tproduct
    CT2.Text = CA1.Recordset!tprice
    CT1.Enabled = False
    CT4.Enabled = True
    CT4.SetFocus
End Sub
Private Sub CT1_KeyUp(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case Is = vbKeyF1
            CashierForm.Hide
            MainForm.Show
        Case Is = vbKeyF2
            If Not CA2.Recordset!qty = "0" Then
                confirm = MsgBox("Do you want to print Daily Report?", vbYesNo + vbExclamation, "Daily Sales Report")
                If confirm = vbYes Then
                    Call FuncDailyClosing
                End If
            End If
        Case Is = vbKeyF3
            MsgBox "Maintenance!", vbOKOnly + vbExclamation, "Coming Soon!"
        Case Is = vbKeyF4
            If CA1.Recordset.RecordCount > 0 Then
                confirm = MsgBox("Do you want to cancel?", vbYesNo + vbExclamation, "Waiting Confirmation...")
                If confirm = vbYes Then
                    CA1.Recordset.MoveFirst
                    Do Until CA1.Recordset.EOF
                        CA1.Recordset.Delete
                        CA1.Recordset.Update
                        CA1.Recordset.MoveNext
                    Loop
                        Call FuncClear
                        CL1 = "Rp."
                        CT1.SetFocus
                End If
            End If
        Case Is = vbKeyF5
            If CA1.Recordset.RecordCount > 0 Then
                CT1.Enabled = False
                CT5.Enabled = True
                CT5.SetFocus
            End If
        Case Is = vbKeyF6
            If CA1.Recordset.RecordCount > 0 Then
                CT5.Enabled = False
                CT6.Enabled = True
                CT6.SetFocus
            End If
        Case Is = vbKeyF12
            confirm = MsgBox("Do you want to BACKUP THE DATABSE?", vbYesNo + vbExclamation, "Waiting Confirmation...")
            If confirm = vbYes Then
                Call FuncBackup
            End If
        Case Is = vbKeyEscape
            If CA1.Recordset.RecordCount > 0 Then
                CA1.Recordset.MoveLast
                Call FuncKeyboardEsc
                CT1.Enabled = False
                CT4.Enabled = True
                CT4.SetFocus
            End If
    End Select
End Sub
Private Sub CT1_KeyPress(keyascii As Integer)
    On Error GoTo Err
    If keyascii = 13 Then
        MainForm.EPCA.Recordset.Find "BARCODE='" & CT1.Text & "'", , adSearchForward, 1
        If Not MainForm.EPCA.Recordset.EOF Then
            CA1.Recordset.Find "tbarcode='" & CT1.Text & "'", , adSearchForward, 1
            If CA1.Recordset.EOF Then
                If Val(MainForm.EPCA.Recordset!QUANTITY) < 1 Then
                    MsgBox "Out of Stock!", vbOKOnly + vbCritical, "Warning!"
                    CT1.Text = ""
                Else
                    CT3.Text = MainForm.EPCA.Recordset!PRODUCT
                    CT2.Text = MainForm.EPCA.Recordset!PRICE
                    CT4.Text = "1"
                    CA1.Recordset.AddNew
                    CA1.Recordset!tbarcode = CT1.Text
                    CA1.Recordset!tproduct = CT3.Text
                    CA1.Recordset!tquantity = CT4.Text
                    CA1.Recordset!tprice = CT2.Text
                    CA1.Recordset!tdiscount = Val(MainForm.EPCA.Recordset!discount)
                    CA1.Recordset!ttotalprice = Val(CA1.Recordset!tprice * CA1.Recordset!tquantity - CA1.Recordset!tdiscount)
                    Call FuncClear
                    CT1.SetFocus
                End If
            Else
                If Val(MainForm.EPCA.Recordset!QUANTITY) <= Val(CA1.Recordset!tquantity) Then
                    MsgBox "Insufficient Quantity!", vbOKOnly + vbCritical, "Warning!"
                Else
                    CA1.Recordset!tquantity = CA1.Recordset!tquantity + 1
                    CA1.Recordset!tdiscount = Val(CA1.Recordset!tdiscount) + Val(MainForm.EPCA.Recordset!discount)
                    CA1.Recordset!ttotalprice = Val(CA1.Recordset!tprice * CA1.Recordset!tquantity - CA1.Recordset!tdiscount)
                    CA1.Recordset.Update
                    Call FuncClear
                    CT1.SetFocus
                End If
            End If
            Call FuncTotalOutput
        Else
            If Not CT1.Text = "" Then
                MsgBox "Item not found!", vbOKOnly + vbCritical, "Unknown!"
                CT1.Text = ""
            End If
        End If
    End If
    Exit Sub
Err: MsgBox "Error in PROCESSING Product!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub CT1_LostFocus()
    If CashierForm.Visible = True Then
        If CA1.Recordset.RecordCount = 0 Then
            If CF2.Visible = False Then
                CT1.SetFocus
            End If
        End If
    End If
End Sub
Private Sub CT6_KeyUp(KeyCode As Integer, Shift As Integer)
    On Error GoTo Err
    If KeyCode = vbKeyReturn Then
        If Not CT6.Text = "" Then
            CA1.Recordset.MoveFirst
            Do While Not CA1.Recordset.EOF
                tot = tot + Val(CA1.Recordset!ttotalprice)
                CA1.Recordset.MoveNext
            Loop
            bill = Val(CT6.Text) - tot
            confirm = MsgBox("Is the transaction Correct?", vbYesNo + vbExclamation, "Waiting Confirmation...")
            Select Case True
                Case bill = 0
                    If confirm = vbYes Then
                        Call FuncTransaction
                        CT6.Text = ""
                        CT1.Text = ""
                        CT2.Text = ""
                        CT3.Text = ""
                        CT4.Text = ""
                        CL2.Caption = ""
                        CL1.Caption = "Rp.0"
                        CT5.Text = ""
                        CT6.Enabled = False
                        CT1.Enabled = True
                        CT1.SetFocus
                    End If
                Case bill > 0
                    If confirm = vbYes Then
                        ChangeForm.CHL1.Caption = Format(bill, "Rp\. ###,###,###")
                        ChangeForm.Show
                        Call FuncTransaction
                    End If
                Case bill < 0
                    MsgBox "Insufficient Money!", vbOKOnly, "Invalid"
                    CT6.Text = ""
            End Select
        End If
    End If
    If KeyCode = vbKeyEscape Then
        CT6.Enabled = False
        CT1.Enabled = True
        CT1.SetFocus
    End If
    Exit Sub
Err: MsgBox "Error in Payment Confirmation!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub CT4_KeyUp(KeyCode As Integer, Shift As Integer)
    On Error GoTo Err
     If KeyCode = vbKeyEscape Then
        Call FuncClear
        CT4.Enabled = False
        CT1.Enabled = True
        CT1.SetFocus
    End If
    If KeyCode = vbKeyReturn Then
        MainForm.EPCA.Recordset.Find "BARCODE='" & CT1.Text & "'", , adSearchForward, 1
        If CT4.Text = "" Then
        ElseIf CT4.Text = "0" Then
            CA1.Recordset.Delete
            CA1.Recordset.Requery
            CT4.Enabled = False
            CT1.Enabled = True
            CT1.SetFocus
            Call FuncClear
            Call FuncTotalOutput
        Else
            If Val(MainForm.EPCA.Recordset!QUANTITY) + 1 <= CT4.Text Then
                Call FuncClear
                MsgBox "Insufficient Quantity!!", vbOKOnly + vbCritical, "Warning!"
                CT4.Enabled = False
                CT1.Enabled = True
                CT1.SetFocus
            Else
                CA1.Recordset.Update
                CA1.Recordset!tquantity = CT4.Text
                CA1.Recordset!tdiscount = Val(MainForm.EPCA.Recordset!discount) * CT4.Text
                CA1.Recordset!ttotalprice = Val(CA1.Recordset!tprice * CA1.Recordset!tquantity - CA1.Recordset!tdiscount)
                Call FuncClear
                Call FuncTotalOutput
                CT4.Enabled = False
                CT1.Enabled = True
                CT1.SetFocus
            End If
        End If
    End If
    If KeyCode = vbKeyUp Then
        If Not CA1.Recordset.AbsolutePosition = 1 Then
            CA1.Recordset.MovePrevious
            Call FuncKeyboardEsc
        End If
    End If
    If KeyCode = vbKeyDown Then
        If Not CA1.Recordset.AbsolutePosition = CA1.Recordset.RecordCount Then
            CA1.Recordset.MoveNext
            Call FuncKeyboardEsc
        End If
    End If
    If KeyCode = vbKeyDown Then
        If Not CA1.Recordset.AbsolutePosition = CA1.Recordset.RecordCount Then
            CA1.Recordset.MoveNext
            Call FuncKeyboardEsc
        End If
    End If
    Exit Sub
Err: MsgBox "Error in SUMMING UP Product Qty!", vbOKOnly + vbCritical, "Error!"
End Sub
Private Sub CT4_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
End Sub
Private Sub CT5_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        CT5.Enabled = False
        CT6.Enabled = True
        CT6.SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        CT5.Enabled = False
        CT1.Enabled = True
        CT1.SetFocus
    End If
End Sub


'Initial
'Code
Private Sub CT7_KeyPress(keyascii As Integer)
    If (keyascii < 48 Or keyascii > 57) And keyascii <> 8 And keyascii <> 13 Then
        keyascii = 0
    End If
End Sub
Private Sub CT7_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Err
    If KeyCode = vbKeyReturn Then
        If CT7.Text = "" Then
            MsgBox "Please enter the correct amount of ACTUAL CASH!", vbOKOnly + vbCritical, "Warning!"
        Else
            confirm = MsgBox("Are you sure with the amount of money?", vbYesNo + vbExclamation, "Waiting Confirmation...")
            If confirm = vbYes Then
                CT7.Text = CT7.Text - Val(MainForm.SCA3.Recordset!initial)
                CA2.Recordset.MoveFirst
                Printer.Print Tab(2); "Net Sales:"; "                "; Format(Val(CA2.Recordset!net), "Rp\. ###,###,###");
                Printer.Print Tab(2); "."
                Printer.Print Tab(2); "Total Item Sold:"; "        "; Val(CA2.Recordset!qty);
                Printer.Print Tab(2); "."
                Printer.Print Tab(2); "Total Capital:"; "            "; Format(Val(CA2.Recordset!capital), "Rp\. ###,###,###");
                Printer.Print Tab(2); "."
                Printer.Print Tab(2); "Total Discount:"; "         "; Format(Val(CA2.Recordset!totdisc), "Rp\. ###,###,###");
                Printer.Print Tab(2); "."
                Printer.Print Tab(2); "Actual Cash:"; "            "; Format(Val(CT7.Text), "Rp\. ###,###,###");
                Printer.Print Tab(2); "."
                MainForm.SCA3.Recordset.MoveFirst
                Printer.Print Tab(2); "Intial Cash:"; "               "; Format(Val(MainForm.SCA3.Recordset!initial), "Rp\. ###,###,###");
                Printer.Print Tab(2); "."
                em = Val(CT7.Text - CA2.Recordset!net)
                Printer.Print Tab(2); "Extra Money:"; "           "; Format(em, "Rp\. ###,###,###");
                Printer.Print Tab(2); "."
                profito = Val(CT7.Text - CA2.Recordset!capital - em)
                Printer.Print Tab(2); "Profit:"; "                       "; Format(Val(profito), "Rp\. ###,###,###");
                Printer.Print Tab(2); "."
                Printer.Print Tab(2); "Total Profit:"; "              "; Format(Val(profito + em), "Rp\. ###,###,###");
                Printer.Print: Printer.Print
                Printer.Print Tab(2); "=========================================="
                Printer.Print Tab(2); "Important: Please keep this receipt."
                Printer.Print Tab(2); ""
                Printer.Print Tab(2); "."
                Printer.EndDoc
                Print #1, Tab(2); "Net Sales:"; "                "; Format(Val(CA2.Recordset!net), "Rp\. ###,###,###");
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Total Item Sold:"; "        "; Val(CA2.Recordset!qty);
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Total Capital:"; "            "; Format(Val(CA2.Recordset!capital), "Rp\. ###,###,###");
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Total Discount:"; "         "; Format(Val(CA2.Recordset!totdisc), "Rp\. ###,###,###");
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Actual Cash:"; "            "; Format(Val(CT7.Text), "Rp\. ###,###,###");
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Intial Cash:"; "               "; Format(Val(MainForm.SCA3.Recordset!initial), "Rp\. ###,###,###");
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Extra Money:"; "           "; Format(em, "Rp\. ###,###,###");
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Profit:"; "                       "; Format(Val(profito), "Rp\. ###,###,###");
                Print #1, Tab(2); "."
                Print #1, Tab(2); "Total Profit:"; "              "; Format(Val(profito + em), "Rp\. ###,###,###");
                Print #1, ""
                Print #1, ""
                Print #1, Tab(2); "=========================================="
                Print #1, Tab(2); "Important: Please keep this receipt."
                Print #1, Tab(2); ""
                Print #1, Tab(2); "."
                Close #1
                MainForm.DSCA.Recordset!net = CA2.Recordset!net
                MainForm.DSCA.Recordset!qty = CA2.Recordset!qty
                MainForm.DSCA.Recordset!capital = CA2.Recordset!capital
                MainForm.DSCA.Recordset!actual = Val(CT7.Text)
                MainForm.DSCA.Recordset!initial = Val(MainForm.SCA3.Recordset!initial)
                MainForm.DSCA.Recordset!profit = profito
                MainForm.DSCA.Recordset!totprofit = Val(profito + em)
                MainForm.DSCA.Recordset!em = em
                MainForm.DSCA.Recordset!Date = Now
                CA3.Recordset.MoveFirst
                CA3.Recordset.Update
                CA3.Recordset!qty = Val(CA3.Recordset!qty) + Val(CA2.Recordset!qty)
                CA3.Recordset!capital = Val(CA3.Recordset!capital) + Val(CA2.Recordset!capital)
                CA3.Recordset!net = Val(CA3.Recordset!net) + Val(CA2.Recordset!net)
                CA3.Recordset!profit = Val(CA3.Recordset!profit) + Val(profito)
                CA3.Recordset!totprofit = Val(CA3.Recordset!totprofit) + Val(profito + em)
                CA3.Recordset!em = Val(em)
                CA2.Recordset.Update
                CA2.Recordset!qty = "0"
                CA2.Recordset!capital = "0"
                CA2.Recordset!net = "0"
                MainForm.DCL9.Caption = "Rp. 0"
                MainForm.DCL10.Caption = "Rp. 0"
                MainForm.DCL11.Caption = "Rp. 0"
                MainForm.DCL12.Caption = "0"
                CF2.Visible = False
                CT7.Text = ""
                CT1.Enabled = True
                CT1.SetFocus
            End If
        End If
    End If
    Exit Sub
Err: MsgBox "Error in PRINTING Daily Closing!", vbOKOnly + vbCritical, "Error!"
End Sub
