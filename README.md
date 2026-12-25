# [re]constrói — Conferência de Homens

O site foi desligado em dezembro de 2026, depois da conferência. Só o inquérito continua ativo:

- `inquerito/index.html` (GitHub Pages, mostrado também em `reconstroi-adb.lovable.app/inquerito`) envia as respostas para o Google Apps Script (`apps-script/Code.gs`), que as escreve no separador "Inquérito" da folha Google. Não usa a Cloudflare nem GitHub Actions.
- `index.html` só encaminha para o inquérito. A versão completa do site está no histórico do Git.
- `assets/` mantém-se porque o inquérito e os emails já enviados usam estas imagens e PDFs.
- Os workflows das inscrições, do monitor e dos emails estão desativados no GitHub (separador Actions). O Worker (`worker/`) só servia as inscrições e o envio de emails.
