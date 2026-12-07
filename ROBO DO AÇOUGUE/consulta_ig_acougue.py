"""Executa o coletor do IG para o departamento de açougue."""

import os
import sys
from pathlib import Path
from urllib.error import URLError


if __name__ == "__main__":
    pasta = Path(__file__).resolve().parent
    sys.path.insert(0, str(pasta.parent))
    import robo_ig

    robo_ig.SAIDA = pasta / "RESULTADOS"
    sys.argv[1:] = ["--departamento", "açougue"]
    sys.stdout.reconfigure(errors="replace")
    os.system("")
    try:
        sys.exit(robo_ig.main())
    except URLError:
        print("Abra o Chrome no emulador Android e acesse o site do IG.", file=sys.stderr)
        sys.exit(2)
    except RuntimeError as erro:
        print(f"Falha na consulta ao IG: {erro}", file=sys.stderr)
        sys.exit(2)
