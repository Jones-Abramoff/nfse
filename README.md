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
2. Aplique NFSeProdutoServico.sql do Contab e atualize o cadastro de cada serviço antes da emissão.
   Preencha cTribNac (6 dígitos) em ProdutoCNAE e o NBS em Produtos, fora da grade.
   Na linha da cidade da filial, preencha cTribMun (3 dígitos) quando aplicável.
   Em branco, a tag municipal é omitida. O código de serviço anterior continua independente.
   A emissão lê o cadastro atual, inclusive ao gerar novamente uma DPS. Não há conversão
   automática pelo código antigo ou app.config. Serviços com classificações diferentes
   devem ser separados em notas distintas.
3. O percentual aproximado dos tributos do Simples permanece em 5%.
4. Use RPSAmbiente = 2 para produção restrita e 1 para produção.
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

Os testes verificam a serialização e a validação dos códigos do cadastro. A autorização
efetiva depende de homologação com o cadastro, certificado e dados fiscais reais;
não foi feita emissão em produção.

Referências: [migração do Simples em São Paulo](https://notadomilhao.sf.prefeitura.sp.gov.br/noticias/migracao-de-contribuintes-do-simples-nacional-para-o-ambiente-nacional/)
e [documentação nacional](https://www.gov.br/nfse/pt-br/biblioteca/documentacao-tecnica/documentacao-atual).
