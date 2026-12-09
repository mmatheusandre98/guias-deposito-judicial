# Guias de Depósito Judicial

Três botões de favoritos (sem extensão e sem instalar programa):

- `sharepoint.js` – **🏦 Guias BB** (roda no SharePoint RP Pag): acha as PDs sem guia da mesma competência (pasta `RP PENSÃO`), lê o ID e o tipo de justiça na guia mãe, abre a aba do BB com a lista e sobe as guias baixadas na pasta do ano, ao lado da PD, como `… - Guia.pdf`.
- `bb.js` – **▶ Preencher BB** (roda na aba do Depósito Judicial do BB): emite a "Nova parcela de primeiro depósito" de cada item da lista, dentro de um quadro na própria página. O captcha e o clique em Continuar ficam com a pessoa; no comprovante, a pessoa clica em "Imprimir Guia" e baixa (o nome certo fica copiado); o PDF sobe pelo "Subir guias baixadas".
- `caixa.js` – **▶ Preencher CAIXA** (roda na aba novodepositojudicial.caixa.gov.br): para PDs cuja guia mãe é da CAIXA, preenche processo, Garantia de Juízo, depositante (Outros/CNPJ), telefone, vencimento +30 dias, valor e observação. A pessoa marca "Não sou um robô" e "Li e concordo" + Confirmar; o PDF do boleto é salvo com o nome da PD e enviado ao SharePoint.

Página de instalação e tutorial (GitHub Pages): `index.html`. Tutorial resumido: `TUTORIAL.md`.

Feito por Matheus André dos Santos Mendonça – ID 51612119
