# onenote-para-obsidian

Exporta um caderno do OneNote para Markdown (Obsidian) usando a Microsoft Graph API.

## Preparar o ambiente

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Em um terminal novo, basta `source .venv/bin/activate`.

## Gerar o token

1. Abra o [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer) e faça login com a conta do OneNote.
2. Rode `GET https://graph.microsoft.com/v1.0/me/onenote/notebooks`.
3. Se der erro 40001 ou 403, abra a aba "Modify permissions", dê "Consent" em `Notes.Read` e rode de novo até listar o caderno. Se o erro persistir, recarregue a página ou saia e entre de novo na conta.
4. Na aba "Access token", use o botão de copiar e grave direto da área de transferência:

```
pbpaste > token.txt
```

O token vale cerca de 1 hora e dá acesso de leitura às notas. Apague o `token.txt` ao terminar.

## Exportar

```
python exportar.py PASTA_DE_DESTINO
```

Opções:

- `--caderno NOME`: necessário se a conta tiver mais de um caderno.
- `--token-file CAMINHO`: caminho do token (padrão: `token.txt` na pasta atual).

A pasta de destino é criada se não existir.

Se o script parar com "Token recusado", gere outro token e rode de novo: páginas já exportadas são puladas.

## Resultado

- Seções e grupos de seções viram pastas.
- Página só com texto vira `Página.md`.
- Página com imagens ou anexos vira a pasta `Página/` com `notas.md` e os arquivos dentro.

```
Seção/
├── Texto.md
└── Com arquivos/
    ├── notas.md
    ├── Com arquivos-img1.png
    └── documento.pdf
```

## Limitações

- Subpáginas ficam no mesmo nível das outras páginas da seção.
- Checkboxes de tarefa não viram `- [ ]`; fica só o texto.
- Desenhos à mão (ink) não vêm pela API.
- Páginas já exportadas não são atualizadas nem reorganizadas; para exportar tudo de novo, use uma pasta vazia.
