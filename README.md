# Controle de Gastos - Instruções

Instalação e execução (Windows PowerShell):

```powershell
python -m venv venv
venv\Scripts\Activate
pip install -r requirements.txt

# Rodar diretamente (usa app.run):
python app.py

# Ou usar Flask CLI (PowerShell):
Set-Item -Path Env:FLASK_APP -Value 'app.py'
flask run
```

Observações:
- Coloque a planilha `Controle de Despesas - TI.xlsx` na mesma pasta do projeto (já encontrada).
- O app lê `.csv`, `.xlsx` ou `.xls`. Formatos de data esperados: `dd/mm/YYYY`.

## Atualização automática

O aplicativo tenta reimportar o arquivo assim que ele é gravado no disco. **Não há como detectar alterações que ainda não foram salvas pelo Excel**; o sistema operacional não tem acesso a dados não escritos. Para garantir que as modificações sejam carregadas:

1. Salve o arquivo após editar.
2. O sistema, agora utilizando a biblioteca `watchdog`, receberá um evento instantâneo e executará `importar_planilha()` imediatamente (além da verificação de 5 em 5 minutos que já existia).

### Atualização manual

Se por algum motivo você preferir forçar a leitura manual sem aguardar o salvamento ou a sincronização automática, abra o site e clique no botão **"🔄 Atualizar agora"** acima dos relatórios. Ele dispara uma requisição para a rota `/atualizar` que relê a planilha e redireciona de volta com uma mensagem de confirmação.

> **Nota:** o pacote `watchdog` é apenas uma melhoria opcional. Se não estiver instalado, o aplicativo continuará funcionando — apenas não terá a reimportação instantânea; dependerá do agendador de 5 minutos.

## Organização do projeto

Para facilitar a manutenção e deixar a interface mais limpa para uso empresarial, o código agora utiliza um layout base e arquivos estáticos dedicados:

- `templates/base.html` contém a estrutura principal do HTML, incluindo o cabeçalho com **navbar** e blocos `{% block %}` para título, conteúdo e scripts.
- `templates/index.html` herda de `base.html` e concentra apenas o conteúdo específico da página inicial.
- `static/css/style.css` agrupa todas as regras de estilo customizadas; não há mais grandes blocos `<style>` embutidos.

Esse padrão torna mais fácil adicionar novas páginas, ajustar o visual corporativo e aplicar temas sem repetir código.

## Filtro de lançamentos

Na página principal há um pequeno formulário no topo permitindo filtrar rapidamente as despesas:

- **Tudo** – mostra todas as faturas válidas do ano.
- **Faturas vencidas** – exibe apenas os itens em atraso.

Para tornar a interface ainda mais enxuta, a seção de resumo (cartões com contadores e total geral) foi removida; o foco agora está diretamente na tabela e no filtro. Basta selecionar a opção desejada e clicar em **Aplicar**; o sistema recarrega com o parâmetro `?filtrar=` na URL. Um aviso aparece quando o filtro estiver ativo.

