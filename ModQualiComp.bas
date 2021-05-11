Attribute VB_Name = "ModQualiComp"
Option Explicit

Sub SubAjustaPainelCategoria(XLL_CODCATEGORIA As String, _
                             XLI_NIVEIS As Integer)
    Dim XLI_X           As Integer
    Dim XLI_CONTA       As Integer
    Dim XLT_GRUPO       As String
    Dim XLT_CARACTER    As String
    Dim XLO_CATEGORIAS  As ADODB.Recordset
    Dim XLT_CATCONSULTA As String
        
    XLL_CODCATEGORIA = Trim(XLL_CODCATEGORIA)
    If Len(XLL_CODCATEGORIA) > 0 Then
        XLT_GRUPO = ""
        XLI_CONTA = 1
        For XLI_X = 1 To Len(XLL_CODCATEGORIA)
            XLT_CARACTER = Mid(XLL_CODCATEGORIA, XLI_X, 1)
            If XLT_CARACTER <> "." Then
                XLT_GRUPO = XLT_GRUPO + XLT_CARACTER
            End If
            If (XLT_CARACTER = "." And XLI_CONTA < XLI_NIVEIS) Or XLI_X = Len(XLL_CODCATEGORIA) Then
                XLT_CATCONSULTA = Format(XLT_GRUPO, "!" & Replace(pCategoriaMascara, "9", "@"))
                XGT_SQL = funTrataSql("SELECT cate_tx_descricao FROM Categorias WHERE cate_cd_Estruturado = '" & XLT_CATCONSULTA & "'")
                SubQOpenRecordset XLO_CATEGORIAS, XGT_SQL, Estatico
                If Not XLO_CATEGORIAS.EOF Then
                    Formulario.lblCategoria(XLI_CONTA - 1) = XLO_CATEGORIAS!cate_tx_descricao
                Else
                    Formulario.lblCategoria(XLI_CONTA - 1) = ""
                End If
                XLO_CATEGORIAS.Close
                Set XLO_CATEGORIAS = Nothing
                XLI_CONTA = XLI_CONTA + 1
            End If
        Next
    Else
        For XLI_X = 1 To XLI_NIVEIS
            Formulario.lblCategoria(XLI_X - 1) = ""
        Next
    End If
End Sub

