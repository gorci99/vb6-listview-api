VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Form1 
   Caption         =   "Produtos"
   ClientHeight    =   4950
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7695
   LinkTopic       =   "Form1"
   ScaleHeight     =   4950
   ScaleWidth      =   7695
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Carregar Produtos"
      Height          =   375
      Left            =   5520
      TabIndex        =   1
      Top             =   240
      Width           =   1575
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   3495
      Left            =   600
      TabIndex        =   0
      Top             =   720
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   6165
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Label Label1 
      Caption         =   "Status:"
      Height          =   375
      Left            =   600
      TabIndex        =   2
      Top             =   4320
      Width           =   6495
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const API_URL As String = "https://fakestoreapi.com/products"

Private Sub Form_Load()
    With ListView1
        .ColumnHeaders.Clear
        .View = lvwReport
        .FullRowSelect = True
        .GridLines = True

        .ColumnHeaders.Add , , "Produto", 5000
        .ColumnHeaders.Add , , "Preço", 1500, lvwColumnRight
    End With
End Sub

Private Sub Command1_Click()
    CarregarProdutos
End Sub

Private Sub CarregarProdutos()
    Dim HTTP As Object
    Dim strJSON As String
    Dim produtos As Variant
    Dim produto As Object
    Dim item As MSComctlLib.ListItem

    On Error GoTo erro

    Label1.Caption = "Status: Conectando..."

    Set HTTP = CreateObject("MSXML2.XMLHTTP")
    HTTP.Open "GET", API_URL, False
    HTTP.send

    If HTTP.Status <> 200 Then
        Label1.Caption = "Erro HTTP: " & HTTP.Status
        Exit Sub
    End If

    strJSON = HTTP.responseText
    Set produtos = JsonConverter.ParseJson(strJSON)

    ListView1.ListItems.Clear

    For Each produto In produtos
        Set item = ListView1.ListItems.Add(, , produto("title"))
        item.SubItems(1) = Format(produto("price"), "Currency")
    Next

    Label1.Caption = "Status: " & ListView1.ListItems.Count & " produtos carregados."
    Exit Sub

erro:
    Label1.Caption = "Erro: " & Err.Description
End Sub

