VERSION 4.00
Begin VB.Form Form1 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Tip"
   ClientHeight    =   2490
   ClientLeft      =   4785
   ClientTop       =   3570
   ClientWidth     =   2640
   Height          =   2895
   Left            =   4725
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "TIPFORM.frx":0000
   ScaleHeight     =   2490
   ScaleWidth      =   2640
   ShowInTaskbar   =   0   'False
   Top             =   3225
   Width           =   2760
   Begin VB.CommandButton cmdCalculate 
      Caption         =   "Calculate"
      BeginProperty Font 
         name            =   "Fixedsys"
         charset         =   1
         weight          =   400
         size            =   9
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   1695
   End
   Begin VB.TextBox txtTipPercent 
      BeginProperty Font 
         name            =   "Fixedsys"
         charset         =   1
         weight          =   400
         size            =   9
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   120
      TabIndex        =   2
      Text            =   "15"
      Top             =   1080
      Width           =   2415
   End
   Begin VB.TextBox txtBill 
      BeginProperty Font 
         name            =   "Fixedsys"
         charset         =   1
         weight          =   400
         size            =   9
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   120
      TabIndex        =   0
      Text            =   "0.00"
      Top             =   360
      Width           =   2415
   End
   Begin VB.Label lblTotal 
      BeginProperty Font 
         name            =   "Fixedsys"
         charset         =   1
         weight          =   400
         size            =   9
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   5
      Top             =   1920
      Width           =   2415
   End
   Begin VB.Label Label2 
      Caption         =   "Tip %"
      BeginProperty Font 
         name            =   "Fixedsys"
         charset         =   1
         weight          =   400
         size            =   9
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Bill"
      BeginProperty Font 
         name            =   "Fixedsys"
         charset         =   1
         weight          =   400
         size            =   9
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "Form1"
Attribute VB_Creatable = False
Attribute VB_Exposed = False

' Tip -- (c) Softwave 2026
' https://s0ftwave.net
Private Sub cmdCalculate_Click()
    Dim bill As Double
    Dim tipPercent As Double
    Dim tipAmount As Double
    Dim total As Double
    
    ' Validation
    If Not IsNumeric(txtBill.Text) Or Not IsNumeric(txtTipPercent.Text) Then
        MsgBox "Please enter only numbers!", vbExclamation, "Tip"
        Exit Sub
    End If
    
    bill = CDbl(txtBill.Text)
    tipPercent = CDbl(txtTipPercent.Text)
    tipAmount = bill * (tipPercent / 100)
    total = bill + tipAmount
    
    lblTotal.Caption = "Tip: $" & Format(tipAmount, "0.00") & Chr(13) & Chr(10) & _
                        "Total: $" & Format(total, "0.00")
End Sub


Private Sub Form_Load()
    lblTotal.Caption = "Tip: $0.00" & Chr(13) & Chr(10) & "Total: $0.00"
End Sub


