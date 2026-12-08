# Guias de Depósito Judicial

Script do Tampermonkey que:

1. acha no SharePoint RP Pag (pasta `RP PENSÃO`) as PDs que ainda não têm guia da mesma competência;
2. lê o ID e o tipo de justiça na guia mãe da pasta do processo;
3. emite a "Nova parcela de primeiro depósito" no site de Depósito Judicial do Banco do Brasil (o captcha e o clique em Gerar ficam com a pessoa);
4. confere o PDF gerado (processo e valor) e sobe `… - Guia.pdf` na pasta do ano, ao lado da PD.

- `index.html`: página de instalação e tutorial (GitHub Pages)
- `TUTORIAL.md`: tutorial resumido
- `guias-deposito.user.js`: o script (roda no SharePoint, em `www63.bb.com.br` e na janela da guia em `depositojudicial.apps.bb.com.br`)

Feito por Matheus André dos Santos Mendonça – ID 51612119
