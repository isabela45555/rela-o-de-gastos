import pandas as pd

path = 'Controle de Despesas - TI.xlsx'
try:
    df = pd.read_excel(path)
except Exception as e:
    print('Erro ao ler Excel:', e)
    raise SystemExit(1)

# limpeza mínima
orig_len = len(df)
df = df.dropna(how='all')
print('linhas originais:', orig_len)
print('linhas após dropna(how=all):', len(df))

# Data de Vencimento
if 'Data de Vencimento' in df.columns:
    df['Data de Vencimento'] = pd.to_datetime(df['Data de Vencimento'], dayfirst=True, errors='coerce')
    hoje = pd.Timestamp.today().normalize()
    vencidas = df[df['Data de Vencimento'] < hoje]
    proximas = df[(df['Data de Vencimento'] - hoje).dt.days.between(0, 30)]
    print('vencidas (por data):', len(vencidas))
    print('proximas (0-30 dias):', len(proximas))
else:
    print('Coluna Data de Vencimento não encontrada')

# Enviado para Pagamento?
col = 'Enviado para Pagamento?'
if col in df.columns:
    s = df[col].astype(str).str.strip().str.lower()
    print(f"col '{col}' unique non-null:", df[col].dropna().unique()[:50])
    print("count == 'sim':", int((s == 'sim').sum()))
    print("count == 'não' or 'nao':", int(((s == 'não') | (s == 'nao')).sum()))
else:
    print(f"col '{col}' não encontrada")

print('\nMostrando as primeiras 5 linhas de vencidas:')
if 'vencidas' in locals():
    print(vencidas.head(5).to_string(index=False))
else:
    print('Nenhuma')
