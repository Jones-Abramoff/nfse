Imports System.Configuration
Imports System.Text.RegularExpressions
Imports nfseabrasf.NFeXsd

' Regras municipais da emissão nacional. Códigos municipais não são portáveis.
Public NotInheritable Class NfseMunicipio
    Public Const SaoPaulo As String = "3550308"

    Public Shared Function CriarServico(codigoMunicipio As String, codigoServico As String) As TCCServ
        Dim codigo = If(codigoServico, "").Trim()
        Dim servico As New TCCServ With {.cTribNac = codigo}
        If codigoMunicipio = SaoPaulo Then
            If Regex.IsMatch(codigo, "^[0-9]{1,5}$") Then
                Dim codigoPaulista = codigo.PadLeft(5, "0"c)
                Dim nacional = ConfigurationManager.AppSettings("NFSE_3550308_CTRIBNAC_" & codigoPaulista)
                If String.IsNullOrWhiteSpace(nacional) AndAlso codigoPaulista = "02919" Then
                    ' Suporte técnico em informática, subitem 1.07 (cadastro municipal).
                    nacional = "010701"
                End If
                If String.IsNullOrWhiteSpace(nacional) Then
                    Throw New InvalidOperationException("São Paulo: configure NFSE_3550308_CTRIBNAC_" & codigoPaulista & " com o código nacional correspondente ao serviço municipal " & codigo & ".")
                End If
                codigo = nacional.Trim()
                servico.cTribNac = codigo
            End If
            If Not Regex.IsMatch(codigo, "^[0-9]{6}$") Then
                Throw New InvalidOperationException("São Paulo: o código nacional do serviço deve conter 6 dígitos, preservando os zeros iniciais. Confira ISSCodServ ou o mapeamento NFSE_3550308_CTRIBNAC.")
            End If
            ' Não converter códigos legados do Rio nem presumir desdobramento 001.
            Dim municipal = ConfigurationManager.AppSettings("NFSE_3550308_CTRIBMUN_" & codigo)
            If Not String.IsNullOrWhiteSpace(municipal) Then
                municipal = municipal.Trim()
                If Not Regex.IsMatch(municipal, "^[0-9]{3}$") Then
                    Throw New InvalidOperationException("NFSE_3550308_CTRIBMUN_" & codigo & " deve conter 3 dígitos.")
                End If
                servico.cTribMun = municipal
            End If
            Dim nbs = ConfigurationManager.AppSettings("NFSE_3550308_CNBS_" & codigo)
            If String.IsNullOrWhiteSpace(nbs) AndAlso codigo = "010701" Then
                ' Suporte em TI: NBS 1.1501.30.00, conforme orientação contábil.
                nbs = "115013000"
            End If
            If Not String.IsNullOrWhiteSpace(nbs) Then
                nbs = nbs.Trim().Replace(".", "")
                If Not Regex.IsMatch(nbs, "^[0-9]{9}$") Then
                    Throw New InvalidOperationException("NFSE_3550308_CNBS_" & codigo & " deve conter um NBS de 9 dígitos (com ou sem pontos).")
                End If
                servico.cNBS = nbs
            End If
        Else
            ' Compatibilidade com os códigos já utilizados no Rio de Janeiro.
            Select Case codigo
                Case "010701"
                    servico.cTribMun = "003"
                Case "070298"
                    servico.cTribNac = "070202"
                    servico.cTribMun = "098"
                Case "140613"
                    servico.cTribNac = "140601"
                    servico.cTribMun = "013"
                Case "310105"
                    servico.cTribNac = "310104"
                    servico.cTribMun = "001"
                Case Else
                    servico.cTribMun = "001"
            End Select
        End If
        Return servico
    End Function
End Class
