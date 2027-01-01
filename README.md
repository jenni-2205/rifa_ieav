# J.E.A.V · Rifa (Flask)

App para controlar a rifa: login por responsável, venda, ranking, sorteador e área do administrador.

## Como rodar

```bash
pip install -r requirements.txt
python app.py
```

Abra http://127.0.0.1:5000. Para os responsáveis acessarem pelo celular na mesma rede:

```bash
JEAV_HOST=0.0.0.0 python app.py          # Linux/Mac
set JEAV_HOST=0.0.0.0 && python app.py   # Windows (cmd)
```

Para uso em servidor, prefira o waitress: `waitress-serve --port=5000 app:app`.

## Acessos iniciais

| Quem | Usuário | Senha |
|---|---|---|
| Todos os responsáveis | o próprio nome (ex.: Naely, Lúcia Cristina) | JEAV123 |
| Administrador | Alan | Petz123 |

Maiúsculas e acentos não importam no login. Cada pessoa pode trocar a senha clicando no próprio nome, no topo.

## Telas

- **Vender**: o responsável vem do login. Informe nome e contato de quem comprou e o valor. Cada R$ 5,00 vira uma linha no banco: R$ 10,00 = 2 linhas de R$ 5,00. O valor precisa ser múltiplo de 5.
- **Ranking**: quantidade de números por responsável, total arrecadado e progresso da meta.
- **Sorteador**: só o admin sorteia. Sorteia entre os números ainda não sorteados e guarda o histórico.
- **Usuários** (admin): criar usuário (senha padrão JEAV123), resetar senha, desativar.
- **Banco** (admin): todas as vendas, com busca, filtros, confirmar, excluir, meta e CSV.
- **Importar** (admin): cole a lista atualizada no formato do WhatsApp e confira antes de aplicar.

## Importar a lista

Formato:

```
*Naely*
Bruno Reis 2X ✅
Marli Santos 4X ✅
```

- A lista sempre é o estado completo: o que sumir dela sai do ranking. Vendas feitas direto no app não são afetadas.
- Os números já existentes são mantidos; só a diferença é adicionada ou removida.
- Linhas sem ✅ podem ou não contar no ranking (caixa de seleção na conferência).
- Na primeira execução o app já carrega `lista_inicial.txt`.

## Arquivos

- `app.py`: toda a lógica (rotas, banco SQLite, importação)
- `templates/` e `static/`: telas, CSS e JS do sorteador
- `jeav.db`: banco, criado na primeira execução (faça backup)
- `.secret_key`: chave das sessões, criada automaticamente (não compartilhe)
