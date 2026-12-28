Attribute VB_Name = "mod_Declaracoes"
Public c_ControleCx As String, n_CodigoCaixa As Integer, n_ObjetoCaixa As Integer
Public Const n_CodigoLoja As Integer = 1
Public maMetodosAuxiliares As New Metodos_Aux.Metodos_Auxiliares
Public maGrid_Cliente As New Metodos_Aux.c_Grid
Public maGrid_Cotacoes As New Metodos_Aux.c_Grid
Public maGrid_FormaPagto As New Metodos_Aux.c_Grid
Public maCapturarValores As New Metodos_Aux.CapturaValores
Public maCapturarCheques As New Metodos_Aux.CapturarCheques
Public ueUnificacao_Entidade As New Unificacao.Entidade
Public urUnificacao_RegrasDeNegocio As New Unificacao.RegrasDeNegocio



