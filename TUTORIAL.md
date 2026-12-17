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
2. O painel **lê cada guia** e liga à PD pelo **processo e valor escritos na guia** (e pelo ID da guia nova, quando o BB mostrou). O nome do arquivo não manda: se você salvou com o nome de outra pessoa, ele ignora o nome e manda para a PD certa. **✔ confere** = processo e valor batem. Guia que não bate com nenhuma PD fica sem destino (escolha à mão).
3. Em cada linha aparece o que confere (**✔ processo · ✔ valor · ✔ nome**), a **pasta para onde vai** (com link) e o nome do arquivo. Clique em **⬆ Enviar**: se alguma guia não bater com a PD, aparece um aviso; depois aparece o resumo de todos os destinos para você confirmar.
   - Antes de cada envio, o painel confere de novo se a pasta é mesmo a da PD (a PD tem que estar nela). Depois de enviar, confere se o arquivo ficou nessa pasta e igual ao enviado. Só então a linha fica **✔ Guia salva e conferida na pasta da PD**.
4. Cada guia vai para a pasta do ano da PD como `… - Guia.pdf` (ou `… - Guia (RP).pdf`).

Para uma guia só, use o 📎 da linha (ele também confere e avisa se não bater).

### 🕘 Histórico

Botão **🕘 Histórico** (linha 1). Escolha em **Mostrar**:
- **Guias emitidas no banco** – cada guia criada no BB/CAIXA (com o ID da guia nova, quando o BB mostra);
- **Guias que subiram para o SharePoint (por mim)** – com link da guia e da pasta, e se substituiu uma errada;
- **Guias que subiram – todos os colegas** – busca no SharePoint, com quem subiu;
- **Correções e exclusões** – guias movidas para a pasta certa ou mandadas para a Lixeira.

Filtre por período (hoje, 7 dias, 30 dias, tudo) e por nome/mês, e marque as linhas que quiser (ou "marcar todas da tela") e use **📋 Copiar as marcadas** (ou **📋 Copiar a lista toda**) para colar no Teams: vai pessoa, mês, valor, quando, o que foi feito e os links da guia e da pasta. "Emitidas" e "por mim" ficam guardados no computador/navegador de quem usou (a partir da v3.7.0).

### ✅ Conferir guias

Depois de uma busca, clique em **✅ Conferir guias** (linha 1). O painel abre cada guia do ano nas pastas da busca e confere o **processo**, o **nome** e o **valor** escritos nela. Mostra:

- **⛔ Guia de outra pessoa/processo** – e de quem ela é (pasta certa). O botão **↪ Pôr as guias trocadas nas pastas certas** move cada uma para a PD dona dela, com o nome certo; o arquivo errado vai para a Lixeira do SharePoint (dá para restaurar).
- **⛔ Valor da guia diferente do da PD** – guia emitida com valor errado: não pague.
- **🔁 Reemitir do jeito certo as guias erradas** – põe as PDs dessas guias na lista, já marcadas (🔁 Reemissão). Emita pelo **▶ Emitir BB / ▶ Emitir CAIXA** como sempre e suba pelo 📥. Quando a guia nova subir (conferida), a errada vai para a Lixeira e a certa fica no lugar, com o mesmo nome.
- **⛔ Mesma guia em mais de uma pasta** e **⚠ Processo diferente (mesmo nome)** – para olhar.
- **Problema** (no topo da lista) – escolha qual problema mostrar (guia de outra pessoa, valor diferente, mesma guia em duas pastas…). "marcar todas da tela" e os botões valem só para o que está aparecendo.
- **🔁 Reemitir as marcadas** – para guia de outra pessoa ou com valor errado: marque a linha e clique. A PD daquela pasta entra na lista já marcada; emita pelo **▶ Emitir BB / CAIXA** e suba pelo 📥. Quando a guia nova (conferida) subir, a errada sai da pasta: se for de outra pessoa e a pasta dela ainda não tiver guia do mês, vai para lá; senão, vai para a Lixeira.
- **🗑 Excluir as marcadas** – manda para a Lixeira do SharePoint as guias marcadas que são de outra pessoa/processo ou com **valor diferente do da PD** (dá para restaurar). Antes, mostra de quem é cada uma; se a dona ainda não tiver essa guia, prefira **↪ Corrigir** (move em vez de apagar). Depois aparece **📋 Copiar as excluídas**: copia, de cada guia excluída, o problema e o link da pasta (que ficou sem guia do mês), para mandar a quem vai verificar e emitir a correta.
- **📋 Copiar as marcadas (sem excluir)** – vale para qualquer problema (outra pessoa, valor, processo diferente, mesma guia em duas pastas). Marque as linhas (ou "marcar todas da tela" / "Marcar só as com erro") e copie; ou use o **📋** no começo da linha para copiar só aquela. Nada é apagado. Vai também o **"O que fazer"** de cada uma: vai o nome do arquivo, o problema, de quem é a guia e os links da guia e da pasta, prontos para colar no Teams ou no e-mail.

## 4. Se algo der errado

| Mensagem | O que fazer |
|---|---|
| O BB pediu para colar uma lista | No painel do SharePoint, clique em **📋 Copiar lista** e cole. |
| Guia mãe em PDF "impresso" (sem texto, ex.: Microsoft Print to PDF) | O painel lê os números da guia mesmo assim: na CAIXA, processo, conta e n.º do documento; no BB, o ID e a Justiça. Se for foto/escaneada, não dá para ler: escolha o banco na coluna Banco. |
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
- Só sobe uma guia se o processo e o valor escritos nela baterem com a PD (ou se você confirmar o aviso).
- No comprovante do BB, confere se aparecem o processo e o valor da PD e guarda o ID da guia nova.
- PDs com "Vinc. 1/Vinc. 2" no mesmo mês: cada vínculo aparece separado, com a sua guia.

---
Feito por Matheus André dos Santos Mendonça – ID 51612119
