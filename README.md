# AnalisaDocs CLI

MVP de CLI que varre a pasta `entrada/`, envia lotes de arquivos para a IA local (Ollama) e gera um PDF consolidado em `relatorios_gerados/` com uma análise humanizada.

```bash
python analisa_docs_cli.py --max-chars 2000 --max-batch-chars 6000
```

Pastas principais:
- `entrada/` *(usar para soltar os arquivos a analisar)*
- `relatorios_gerados/` *(saída dos relatórios)*
- `logs/` *(log da aplicação)*
