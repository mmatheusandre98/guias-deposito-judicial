# Tutorial – Guias de Depósito Judicial (BB → SharePoint)

A versão completa, com figuras, está na página do projeto (`index.html`, publicada no GitHub Pages).

## 1. Instalar (uma vez só)

1. Instale a extensão **Tampermonkey** no Chrome ou no Edge.
2. Abra `chrome://extensions` (ou `edge://extensions`), clique em **Detalhes** no Tampermonkey e ligue **Permitir scripts do usuário**. Se a opção não aparecer, ligue o **Modo do desenvolvedor**.
3. Abra `guias-deposito.user.js` pela página do projeto e clique em **Instalar**.
4. Libere os pop-ups em `https://rioprevidenciarjgovbr.sharepoint.com` e em `https://www63.bb.com.br` (cadeado → Configurações do site → Pop-ups e redirecionamentos → Permitir).
5. Abra o SharePoint RP Pag. O botão **🏦 Guias BB** aparece no canto inferior direito.

## 2. Emitir

1. Clique em **🏦 Guias BB** → **🔎 Buscar PDs sem guia** (cerca de 30 s).
2. Escolha a **Competência** e confira a coluna **Justiça**.
3. Marque as PDs e clique em **▶ Emitir selecionadas**.
4. Na aba do BB, faixa **amarela**: resolva o captcha.
5. Faixa **verde**: confira o valor e clique em **Gerar** (contornado em amarelo).
6. A guia é conferida (processo e valor), salva na pasta do ano ao lado da PD como `… - Guia.pdf` e baixada em Downloads. Depois o script passa para a próxima PD.

## 3. Se algo der errado

| Mensagem | O que fazer |
|---|---|
| A guia foi gerada, mas não consegui pegar o PDF | Baixe na janela do BB (⬇) e use o 📎 da linha. Não emita de novo. |
| Foi gerada e baixada, mas não subiu | O arquivo está em Downloads. Use o 📎 da linha. |
| O BB não aceitou o ID | Confira a Justiça e o ID (18 dígitos depois de "ID" na guia mãe). Corrija na coluna e emita de novo. |
| ID não encontrado na guia mãe | Digite o ID na coluna e emita de novo. |
| sem guia mãe | A pasta do processo não tem PDF começando com `GUIA`. |
| A aba do BB não respondeu | Clique em Emitir de novo. |
| O processo desta tela não é o … | Trava de segurança. Nada foi gerado. Confira a guia mãe. |

## 4. Travas

- Pendente = PD sem arquivo "Guia" da mesma competência no processo.
- Antes de cada guia, confere de novo no SharePoint (pula se um colega já subiu).
- Confere o processo na tela do BB e o processo/valor no PDF gerado.
- Nunca sobrescreve arquivo no SharePoint.
- Captcha e clique em Gerar sempre ficam com você (o Gerar automático é opcional).
- Fora do automático: PDs com "Vinc. 1/Vinc. 2" no mesmo mês e guias da CAIXA.

---
Feito por Matheus André dos Santos Mendonça – ID 51612119
