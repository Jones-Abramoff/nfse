# Emissão de NFS-e

Aplicativo VB.NET / .NET Framework 4.6.2 integrado ao SGE. A operação ativa é
`Envio`; consulta e cancelamento permanecem desativados no formulário.

## São Paulo — Simples Nacional

A emissão usa a mesma API nacional e o mesmo certificado cliente da integração
do Rio. A cidade é identificada pelo código IBGE do endereço da filial:
**3550308** para São Paulo. O cadastro `FiliaisEmpresa.SuperSimples` deve ser `1`.
O regime normal de São Paulo ainda não está implementado neste fluxo.

Antes de usar:

1. Confira cidade, CNPJ, certificado e ambiente da filial no SGE.
2. Mantenha o código municipal de São Paulo em `TributacaoDocItem.ISSCodServ`.
   Para suporte técnico, `2919` ou `02919` é convertido para o código nacional
   `010701` ao gerar a DPS, sem alterar o cadastro. Outros códigos municipais
   exigem um mapeamento explícito no arquivo de configuração:

   ```xml
   <add key="NFSE_3550308_CTRIBNAC_02919" value="010701" />
   ```

   A chave usa o código municipal com cinco dígitos; o valor é o nacional com
   seis dígitos. O mapeamento acima já está incluído como padrão e pode ser
   configurado explicitamente. Códigos nacionais de seis dígitos também são
   aceitos. Códigos municipais sem mapeamento interrompem a emissão.
3. O percentual aproximado dos tributos do Simples (`pTotTribSN`) é enviado
   como **5%**, igual ao Rio, sem configuração por filial.
4. O campo `cTribMun` é omitido por padrão para São Paulo (opcional no XSD).
   Se a parametrização municipal exigir desdobramento, configure
   `NFSE_3550308_CTRIBMUN_<codigo nacional>` com os três dígitos oficiais.
   Não use os códigos do Rio nem presuma `001`.
5. Use `RPSAmbiente = 2` para produção restrita e `1` para produção. A chave
   antiga `NFSE_NACIONAL_URL` não controla o destino: ele vem de `RPSAmbiente`.

Para suporte em TI de São Paulo (`2919`/`02919` ou nacional `010701`), a DPS
envia o NBS **1.1501.30.00** como `cNBS=115013000`, sem pontos. Outros serviços
podem usar a configuração `NFSE_3550308_CNBS_<codigo nacional>` com o NBS
correspondente. Esse padrão de suporte não é aplicado aos demais serviços nem
ao Rio. O código municipal antigo `02919` não é o desdobramento `cTribMun`
de três dígitos: esse desdobramento precisa vir da parametrização oficial de SP.
Alterar a DPS afeta as próximas emissões, sem modificar notas já autorizadas.

O DDD do prestador paulista vem do cadastro, sem assumir o DDD 21. As respostas
simuladas do Rio foram removidas: compilações Debug também usam o retorno real.
O formulário Debug ainda possui empresa/filial/lote fixos; revise-os antes de
executá-lo. Os testes abaixo não iniciam o formulário nem enviam notas.

## Verificação local

Compile com MSBuild do Visual Studio e execute em Windows PowerShell 5.1:

```powershell
& 'C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe' nfseabrasf.vbproj /p:Configuration=Release
powershell.exe -NoProfile -File tests\SaoPaulo.Tests.ps1 -AssemblyPath bin\Release\nfseabrasf.exe
```

Os testes verificam a serialização dos códigos de serviço de São Paulo, os
mapeamentos existentes do Rio e a rejeição de códigos inválidos. A autorização
efetiva depende de homologação com o cadastro, certificado e dados fiscais reais;
não foi feita emissão em produção.

Referências: [migração do Simples em São Paulo](https://notadomilhao.sf.prefeitura.sp.gov.br/noticias/migracao-de-contribuintes-do-simples-nacional-para-o-ambiente-nacional/)
e [documentação nacional](https://www.gov.br/nfse/pt-br/biblioteca/documentacao-tecnica/documentacao-atual).
