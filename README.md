# Robô Menor Preço

Consulta produtos no app Menor Preço em um emulador Android no Windows.

Crie o ambiente e instale as dependências.

```powershell
py -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements_v2.txt
.venv\Scripts\python.exe robo_menor_preco_v2.py --fila fila_exemplo.csv
```

O último comando apenas planeja a busca. Para executar, instale as Android SDK Platform-Tools no local padrão, abra a tela de pesquisa do app no emulador e acrescente `--executar`. Consulte [LEIA_ME_V2.txt](LEIA_ME_V2.txt) para as opções disponíveis.
