VERSION 5.00
Begin VB.Form frmFichaArticulo 
   Caption         =   "Ficha del Artículo"
   ClientHeight    =   7305
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9960
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   7305
   ScaleWidth      =   9960
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   5535
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   9735
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   375
         Left            =   6960
         TabIndex        =   24
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox txtCodBarras 
         Alignment       =   1  'Right Justify
         Height          =   375
         Left            =   1080
         MaxLength       =   20
         TabIndex        =   23
         Top             =   480
         Width           =   3375
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   375
         Left            =   1080
         MaxLength       =   100
         TabIndex        =   22
         Top             =   1200
         Width           =   7095
      End
      Begin VB.TextBox txtStock 
         Alignment       =   1  'Right Justify
         Height          =   375
         Left            =   1080
         TabIndex        =   21
         Top             =   3240
         Width           =   1095
      End
      Begin VB.ComboBox cmRubro 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   2040
         Width           =   3735
      End
      Begin VB.ComboBox cmMarca 
         Height          =   315
         ItemData        =   "frmFichaClientes.frx":0000
         Left            =   1080
         List            =   "frmFichaClientes.frx":0007
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   2640
         Width           =   3735
      End
      Begin VB.CheckBox chkEtiquetar 
         Alignment       =   1  'Right Justify
         Caption         =   "Etiquetar"
         BeginProperty DataFormat 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "True"
            FalseValue      =   "False"
            NullValue       =   ""
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   11274
            SubFormatType   =   7
         EndProperty
         Height          =   255
         Left            =   285
         TabIndex        =   18
         Top             =   3840
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CommandButton cmdAgregarMarca 
         Height          =   495
         Left            =   4920
         Picture         =   "frmFichaClientes.frx":0014
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   2520
         Width           =   495
      End
      Begin VB.CommandButton cmdAgregarRubro 
         Height          =   495
         Left            =   4920
         Picture         =   "frmFichaClientes.frx":08DE
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   1920
         Width           =   495
      End
      Begin VB.Frame Frame1 
         Caption         =   "Precios"
         Height          =   3375
         Left            =   5640
         TabIndex        =   5
         Top             =   1920
         Width           =   3735
         Begin VB.TextBox txtImpuesto 
            Alignment       =   1  'Right Justify
            Height          =   375
            Left            =   2400
            TabIndex        =   11
            Top             =   1680
            Width           =   1095
         End
         Begin VB.TextBox txtPrecioCosto 
            Alignment       =   1  'Right Justify
            Height          =   375
            Left            =   2400
            TabIndex        =   10
            Top             =   1200
            Width           =   1095
         End
         Begin VB.TextBox txtPrecioVenta 
            Alignment       =   1  'Right Justify
            Height          =   375
            Left            =   2400
            TabIndex        =   9
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox txtPrecioVentaRevendedor 
            Alignment       =   1  'Right Justify
            Height          =   375
            Left            =   2400
            TabIndex        =   8
            Top             =   720
            Width           =   1095
         End
         Begin VB.CheckBox chkSiemprePrecioContado 
            Alignment       =   1  'Right Justify
            Caption         =   "Tomar siempre Precio de Contado"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   11274
               SubFormatType   =   7
            EndProperty
            Height          =   255
            Left            =   240
            TabIndex        =   7
            Top             =   2280
            Width           =   2895
         End
         Begin VB.CheckBox chkMitadIVA 
            Alignment       =   1  'Right Justify
            Caption         =   "Mitad de IVA:"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   11274
               SubFormatType   =   7
            EndProperty
            Height          =   255
            Left            =   1800
            TabIndex        =   6
            Top             =   2760
            Width           =   1335
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Impuesto:"
            Height          =   195
            Left            =   1680
            TabIndex        =   15
            Top             =   1800
            Width           =   690
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Precio de Costo:"
            Height          =   195
            Left            =   1200
            TabIndex        =   14
            Top             =   1320
            Width           =   1170
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Precio de Venta (Público):"
            Height          =   195
            Left            =   480
            TabIndex        =   13
            Top             =   360
            Width           =   1845
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Precio de Venta (Revendedor):"
            Height          =   195
            Left            =   120
            TabIndex        =   12
            Top             =   840
            Width           =   2205
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Código:"
         Height          =   195
         Left            =   6360
         TabIndex        =   31
         Top             =   600
         Width           =   540
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   120
         TabIndex        =   30
         Top             =   1320
         Width           =   885
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Rubro:"
         Height          =   195
         Left            =   480
         TabIndex        =   29
         Top             =   2160
         Width           =   480
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Marca:"
         Height          =   195
         Left            =   480
         TabIndex        =   28
         Top             =   2760
         Width           =   495
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Stock:"
         Height          =   195
         Left            =   480
         TabIndex        =   27
         Top             =   3360
         Width           =   465
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Barras:"
         Height          =   195
         Left            =   480
         TabIndex        =   26
         Top             =   600
         Width           =   495
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Precio de Venta (Público):"
         Height          =   195
         Left            =   5760
         TabIndex        =   25
         Top             =   2760
         Width           =   1845
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   120
      TabIndex        =   1
      Top             =   5760
      Width           =   9735
      Begin VB.CommandButton cmdGuardar 
         Caption         =   "Guardar"
         Height          =   855
         Left            =   2760
         Picture         =   "frmFichaClientes.frx":11A8
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "Cancelar"
         Height          =   855
         Left            =   5280
         Picture         =   "frmFichaClientes.frx":1A72
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Baras:"
      Height          =   195
      Left            =   -240
      TabIndex        =   0
      Top             =   360
      Width           =   105
   End
End
Attribute VB_Name = "frmFichaArticulo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAgregarMarca_Click()
    frmAgregarMarca.Show 1
End Sub

Private Sub cmdAgregarRubro_Click()
    frmAgregarRubro.Show 1
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdGuardar_Click()
    If txtCodBarras.Text = "" Then MsgBox ("Debe especificar una codigo de barras"): Exit Sub
    If txtDescripcion.Text = "" Then MsgBox ("Debe especificar una descripción"): Exit Sub
    If cmRubro.ListIndex < 0 Then MsgBox ("Debe elejir un rubro"): Exit Sub
    If cmMarca.ListIndex < 0 Then MsgBox ("Debe elejir una marca"): Exit Sub
    If IsNumeric(txtPrecioVenta) = False Then MsgBox ("El precio de venta no es válido"): Exit Sub
    If IsNumeric(txtPrecioCosto) = False Then MsgBox ("El precio de costo no es válido"): Exit Sub
    If IsNumeric(txtImpuesto) = False Then MsgBox ("El importe del impuesto no es válido"): Exit Sub
    If IsNumeric(txtPrecioVentaRevendedor) = False Then MsgBox ("El importe de venta Revendedor no es válido"): Exit Sub
    If IsNumeric(txtStock) = False Then MsgBox ("El valor del stock no es valido"): Exit Sub
    Respuesta = MsgBox("¿Esta seguro de guardar el artículo?", vbYesNo, "Guardar")
    If Respuesta = vbNo Then Exit Sub
    cn.Open
    
    If Estado = "Modificando" Then
        cn.Execute ("GuardarArticulo " & Val(txtCodigo) & ",'" & txtCodBarras & "','" & txtDescripcion & "'," & Replace(txtPrecioVenta, ",", ".") & "," & Replace(txtPrecioCosto, ",", ".") & "," & Replace(txtStock, ",", ".") & "," & cmRubro.ItemData(cmRubro.ListIndex) & "," & cmMarca.ItemData(cmMarca.ListIndex) & "," & chkEtiquetar & "," & Replace(txtImpuesto, ",", ".") & "," & Replace(txtPrecioVentaRevendedor, ",", ".") & "," & chkSiemprePrecioContado & "," & chkMitadIVA)
    Else
        cn.Execute ("AgregaArticulo '" & txtCodBarras & "','" & txtDescripcion & "'," & Replace(txtPrecioVenta, ",", ".") & "," & Replace(txtPrecioCosto, ",", ".") & "," & Replace(txtStock, ",", ".") & "," & cmRubro.ItemData(cmRubro.ListIndex) & "," & cmMarca.ItemData(cmMarca.ListIndex) & "," & chkEtiquetar & "," & Replace(txtImpuesto, ",", ".") & "," & Replace(txtPrecioVentaRevendedor, ",", ".") & "," & chkSiemprePrecioContado & "," & chkMitadIVA)
    End If
    cn.Close
    Saltar = 0
    Unload Me
End Sub



Private Sub Form_Load()
    Dim rs As New ADODB.Recordset
    cn.Open
    Set rs = cn.Execute("VerRubros")
    Do While rs.EOF = False
        cmRubro.AddItem (rs!Rubro)
        cmRubro.ItemData(cmRubro.NewIndex) = rs!IdRubro
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    Set rs = cn.Execute("VerMarcas")
    cmMarca.Clear
    Do While rs.EOF = False
        cmMarca.AddItem (rs!Marca)
        cmMarca.ItemData(cmMarca.NewIndex) = rs!idMarca
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    If Estado = "Agregando" Then
        txtCodigo = ""
        txtCodBarras = ""
        txtDescripcion = ""
        txtPrecioVenta = "0.0000"
        txtPrecioVentaRevendedor = "0.0000"
        txtPrecioCosto = "0.0000"
        txtImpuesto = "0.0000"
        txtStock = "0"
        cmRubro.ListIndex = 0
        cmMarca.ListIndex = 0
        chkEtiquetar = 0
    Else
        Set rs = cn.Execute("VerArticulo " & idArticulo)
        If rs.EOF = False Then
            txtCodigo = rs!idArticulo
            txtCodBarras = rs!CodBar
            txtDescripcion = rs!Descripcion
            txtPrecioVenta = Format(rs!Venta, "0.0000")
            txtPrecioVentaRevendedor = Format(rs!VentaRevendedor, "0.0000")
            txtPrecioCosto = Format(rs!Costo, "0.0000")
            txtImpuesto = Format(rs!Impuesto, "0.0000")
            chkSiemprePrecioContado.Value = rs!NoTomarPrecioCtaCte
            chkMitadIVA.Value = rs!IvaMitad
            'MsgBox ("valor " & chkSiemprePrecioContado)
            'chkSiemprePrecioContado.Value = True
            'MsgBox ("valor " & chkSiemprePrecioContado)
            txtStock = rs!Stock
            For i = 0 To cmRubro.ListCount - 1
                If cmRubro.ItemData(i) = rs!IdRubro Then cmRubro.ListIndex = i
            Next i
            For i = 0 To cmMarca.ListCount - 1
                If cmMarca.ItemData(i) = rs!idMarca Then cmMarca.ListIndex = i
            Next i
            chkEtiquetar = 1
        End If
    End If
    cn.Close
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtImpuesto_KeyPress(KeyAscii As Integer)
    If InStr(1, "0123456789." & Chr(13) & Chr(8), Chr(KeyAscii)) = 0 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPrecioCosto_KeyPress(KeyAscii As Integer)
    If InStr(1, "0123456789." & Chr(13) & Chr(8), Chr(KeyAscii)) = 0 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPrecioVenta_KeyPress(KeyAscii As Integer)
    If InStr(1, "0123456789." & Chr(13) & Chr(8), Chr(KeyAscii)) = 0 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPrecioVentaRevendedor_KeyPress(KeyAscii As Integer)
    If InStr(1, "0123456789." & Chr(13) & Chr(8), Chr(KeyAscii)) = 0 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtStock_KeyPress(KeyAscii As Integer)
    If InStr(1, "0123456789." & Chr(13) & Chr(8), Chr(KeyAscii)) = 0 Then
        KeyAscii = 0
    End If
End Sub

Public Sub CargarRubros()
    If cn.State = 0 Then cn.Open
    Set rs = cn.Execute("VerRubros")
    cmRubro.Clear
    Do While rs.EOF = False
        cmRubro.AddItem (rs!Rubro)
        cmRubro.ItemData(cmRubro.NewIndex) = rs!IdRubro
        rs.MoveNext
    Loop
    Set rs = Nothing
    cn.Close
End Sub

Public Sub CargarMarcas()
    If cn.State = 0 Then cn.Open
    Set rs = cn.Execute("VerMarcas")
    cmMarca.Clear
    Do While rs.EOF = False
        cmMarca.AddItem (rs!Marca)
        cmMarca.ItemData(cmMarca.NewIndex) = rs!idMarca
        rs.MoveNext
    Loop
    Set rs = Nothing
    cn.Close
End Sub
