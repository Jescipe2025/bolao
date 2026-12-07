# Bolão: tela de envio de aposta

O participante abre o link, digita o **valor** e a **senha** (o próprio celular, sem DDD) e toca em **Enviar**.
O envio vai para a aba **Lançamentos** com data, nome, celular, valor e cotas, sempre como *Pendente*.
Quando você muda o status para **Validado**, o valor é copiado sozinho para a coluna **APOSTA** da aba Mega-Sena, na linha da pessoa.

## 1. Apps Script

1. Abra a planilha e vá em **Extensões → Apps Script**.
2. Apague o que estiver no arquivo e cole o conteúdo de `apps-script/Codigo.gs`.
3. Confira o `CONFIG` no topo do arquivo:
   - `DESCRICAO` e `DETALHE` são os textos que aparecem na caixa laranja da tela;
   - `ABA_BOLAO`, `COL_NOME` e `COL_APOSTA` dizem onde ficam os nomes (coluna C = 3) e a coluna APOSTA (D = 4).
4. Escolha a função **`configurar`** e clique em **Executar**. Na primeira vez, autorize o acesso.
   Ela cria a aba **Participantes** (oculta) e a aba **Lançamentos**.
5. Abra a aba Participantes (**Ver → Páginas ocultas**) e **preencha o celular de cada pessoa** na coluna B (com ou sem DDD, tanto faz: a senha confere os 8 últimos números).
6. Vá em **Implantar → Nova implantação → App da Web**, com **Executar como: Eu** e **Quem tem acesso: Qualquer pessoa**. Copie a URL que termina em `/exec`.

## 2. Página no GitHub

1. Abra o `index.html` e troque `COLE_AQUI_A_URL_DO_APP_DA_WEB` pela URL `/exec`.
   Você já pode testar abrindo o arquivo no seu computador, usando o seu próprio celular como senha.
2. Crie um repositório no GitHub e envie só o `index.html`.
3. Vá em **Settings → Pages → Branch: main / (root) → Save**. O link sai no formato `https://SEU-USUARIO.github.io/NOME-DO-REPO/`.
4. Mande esse link no grupo.

## Dia a dia

- **Validar:** na aba Lançamentos, mude o status para *Validado* depois de conferir o PIX. Se o nome não for encontrado na aba Mega-Sena, a célula ganha uma nota avisando.
- **Rodada nova:** rode **`zerarApostas`** para zerar a coluna APOSTA. Ajuste `DESCRICAO` e publique uma nova versão do script.
- **Mudou o script?** Vá em **Implantar → Gerenciar implantações → lápis → Nova versão**.
- **Mais de um envio da mesma pessoa:** ao validar, o valor **substitui** o que estava na coluna APOSTA. Não soma.
