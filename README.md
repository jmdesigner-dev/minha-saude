# Minha Saúde

App pessoal para controle de:
- **Início (Dashboard de Emergência):** ficha médica rápida (tipo sanguíneo, alergias, condições, plano de saúde e contato de emergência clicável) e resumo dos remédios e cirurgias.
- **Horários de hoje:** doses do dia organizadas por horário, com baixa automática no estoque ao marcar como tomada.
- **Meus remédios & Estoque:** miligramagem, quantidade por dose, duração estimada e alertas de quais estão acabando.
- **Reposição:** lista priorizada, botão rápido de reposição e histórico.
- **Receitas:** armazena foto ou PDF das receitas originais, com validade e vínculo aos remédios.
- **Cirurgias:** linha do tempo com datas, hospital, médico e observações.

> Todos os dados ficam salvos localmente no navegador (`localStorage`), com opção de exportar e restaurar backup em JSON.

## Como publicar no GitHub Pages (e instalar no celular)

1. Crie um repositório no GitHub (ex.: `minha-saude`).
2. Envie estes 4 arquivos para a raiz do repositório:
   - `index.html`
   - `manifest.json`
   - `icon.svg`
   - `sw.js`
3. No repositório, vá em **Settings → Pages**.
4. Em **Source**, escolha **Deploy from a branch**, selecione `main` e `/ (root)`, e clique em **Save**.
5. Em poucos minutos seu link `https://<seu-usuario>.github.io/minha-saude/` estará no ar.
6. Abra o link no celular:
   - **Android (Chrome):** menu `⋮` → **Adicionar à tela inicial**.
   - **iPhone (Safari):** **Compartilhar** → **Adicionar à Tela de Início**.
