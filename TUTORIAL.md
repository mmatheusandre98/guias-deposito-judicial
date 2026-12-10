# Tutorial – Guias de Depósito Judicial (BB → SharePoint)

A versão completa, com figuras, está na página do projeto (`index.html`, publicada no GitHub Pages). Não instala nenhum programa: são 2 botões na barra de favoritos.

## 1. Instalar (uma vez só)

1. Mostre a barra de favoritos: `Ctrl` + `Shift` + `B`.
2. Na página do projeto, **arraste** os botões **🏦 Guia**, **▶ Preencher BB** e **▶ Preencher CAIXA** para a barra de favoritos. Não clique neles lá.
3. Na primeira vez que aparecer "pop-up bloqueado" no SharePoint e no site do BB, escolha **Sempre permitir**.

## 2. Emitir

1. No SharePoint RP Pag, clique em **🏦 Guia**. Linha **1 · Buscar**: **🔎 Buscar PDs sem guia** (pasta das Opções, ~30 s), **📂 Só na pasta aberta** (um processo) ou **🗂 Secretaria aberta** (verifica todos os processos da secretaria em que você está no SharePoint, ex.: RP PENSÃO ou SEEDUC). Ao terminar a busca, cada linha já mostra se é **BB** ou **CAIXA**; as etiquetas do resumo (BB, CAIXA, pendentes, com problema…) são clicáveis e filtram a tabela.
2. Linha **2 · Filtrar**: Secretaria, Competência, Banco e Mostrar (pendentes/concluídas/com problema). Marque as PDs. Embaixo aparecem **▶ Emitir BB (n)** e **▶ Emitir CAIXA (n)**, um para cada banco: cada um prepara só as marcadas daquele banco e abre o site dele (o da CAIXA abre direto na página de depósito judicial). Se alguma marcada ainda não tiver banco identificado, aparece **▶ Emitir selecionadas**.
3. Na aba do BB, clique em **▶ Preencher BB**.
4. Para cada guia: faixa **amarela** → marque "Não sou um robô"; faixa **verde** → confira e clique em **CONTINUAR**. No comprovante, **você** clica em **IMPRIMIR GUIA** e baixa pela setinha ⬇ (o nome certo `… - Guia` já fica copiado para colar ao salvar), depois **⏭ Próxima guia**. No fim, suba os PDFs pelo **📥 Subir guias baixadas** do SharePoint. Se a janela da guia mostrar "Erro de Configuração", feche e clique em IMPRIMIR GUIA de novo (não emita de novo).
5. **CAIXA:** PDs de processos da CAIXA (o painel vê pela guia mãe) vão para a fila da CAIXA. Na aba da CAIXA (abre sozinha, ou pelo botão **🟦 Abrir CAIXA**), clique em **▶ Preencher CAIXA**. Se o banco for lido errado, troque na coluna **Banco** da linha. Travas: só usa conta já existente do processo (nunca abre conta nova), confere processo, valor e telefone, e para se a conta for diferente da usada na última guia do processo. Você marca **Não sou um robô** e, na confirmação, **Li e concordo** + **CONFIRMAR**; o resto (Garantia de Juízo, Outros, CNPJ, telefone, vencimento +30 dias, valor, observação) o script preenche, e o PDF sai como `… - Guia.pdf` e sobe ao SharePoint.
6. Cada guia vai para a pasta do ano do processo, ao lado da PD. Na coluna Situação aparecem **📄 abrir guia** e **📂 abrir pasta**; o botão **📑 Guias enviadas** (rodapé) lista todas com os links. Para não enviar ao SharePoint, desmarque a opção em **⚙ Opções**.

## 3. Subir no SharePoint

1. No painel, clique em **📥 Subir guias baixadas** e escolha (ou arraste) os PDFs baixados.
2. Confira para qual PD cada guia vai ("confira" = foi pela ordem de geração) e clique em **⬆ Enviar**.
3. Cada guia vai para a pasta do ano da PD como `… - Guia.pdf` (ou `… - Guia (RP).pdf`).

Para uma guia só, use o 📎 da linha.

## 4. Se algo der errado

| Mensagem | O que fazer |
|---|---|
| O BB pediu para colar uma lista | No painel do SharePoint, clique em **📋 Copiar lista** e cole. |
| Guia mãe da CAIXA – fazer à mão | Guia da Caixa: continua manual. |
| ID não encontrado na guia mãe | Digite o ID (18 dígitos depois de "ID" na guia mãe) na coluna e emita de novo. |
| sem guia mãe | A pasta do processo não tem PDF começando com `GUIA`. |
| O BB não aceitou o ID | Confira a Justiça e o ID e emita de novo. |
| O processo da tela não é o … | Trava de segurança. Nada foi gerado. Confira a guia mãe. |

## 5. Travas

- Pendente = PD sem arquivo "Guia" da mesma competência no processo.
- Antes de emitir, confere de novo no SharePoint (pula se um colega já subiu).
- Confere o processo na tela do BB antes de preencher.
- Captcha e Continuar sempre ficam com você.
- Nunca sobrescreve arquivo no SharePoint.
- Fora do automático: guias da CAIXA e PDs com "Vinc. 1/Vinc. 2" no mesmo mês.

---
Feito por Matheus André dos Santos Mendonça – ID 51612119
