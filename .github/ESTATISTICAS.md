# Estatísticas de acesso

Uma automação do próprio GitHub (aba **Actions** > *Estatísticas diárias*) roda todo dia às 06:17 e guarda o histórico na pasta **`estatisticas/`**, que aparece na página inicial do repositório:

| Arquivo | Conteúdo |
|---|---|
| `RESUMO.md` | Total de downloads, downloads dos últimos 7 e 30 dias, visitas e origens |
| `downloads.csv` | Downloads acumulados de cada versão, dia a dia |
| `visitas.csv` | Visitas e visitantes únicos por dia (histórico completo) |
| `origens.csv` | De onde vieram as visitas (sites, buscadores) |

Para ver: na página inicial do repositório, clique na pasta **estatisticas** e depois em **RESUMO.md**. Os arquivos `.csv` abrem no Excel.

## Downloads

Funcionam sem nenhuma configuração.

## Visitas, clones e origens (opcional)

O GitHub só libera esses dados com uma chave de acesso do dono do repositório. Para ativar, uma única vez:

1. Em **github.com > foto do perfil > Settings > Developer settings > Personal access tokens > Fine-grained tokens**, clique em **Generate new token**.
2. Nome: `estatisticas`. Validade: a maior disponível. Em **Repository access**, escolha **Only select repositories** > `conversor-processos`.
3. Em **Permissions > Repository permissions**, marque **Administration: Read-only** (é a permissão que dá acesso ao tráfego; não permite alterar nada).
4. Gere e copie a chave.
5. No repositório: **Settings > Secrets and variables > Actions > New repository secret**. Nome: `TRAFFIC_TOKEN`. Valor: a chave copiada.

Quando a chave vencer, gere outra e atualize o segredo.

## Observações

- O GitHub conta **downloads**, não pessoas: a mesma pessoa baixando duas vezes conta duas.
- Não é possível saber **quem** baixou.
- Como o repositório é público, a pasta `estatisticas` também pode ser vista por outras pessoas.
