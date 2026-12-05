"""Exporta um caderno do OneNote para Markdown (Obsidian) via Microsoft Graph.

Uso:
    python exportar.py SAIDA [--caderno NOME] [--token-file token.txt]

Grupos de seções e seções viram pastas, páginas viram arquivos .md.
Página só com texto vira um .md.
Página com imagens ou anexos vira uma pasta com notas.md e os arquivos dentro.
Páginas já exportadas são puladas, então dá para rodar de novo quando o token expirar.
"""

import argparse
import mimetypes
import re
import time
from pathlib import Path
from urllib.parse import quote, urlparse

import requests
from bs4 import BeautifulSoup
from markdownify import markdownify

API = "https://graph.microsoft.com/v1.0/me/onenote"
MAX_TENTATIVAS = 5
NOTA_COM_ARQUIVOS = "notas.md"

sessao = requests.Session()


def get(url, params=None):
    for _ in range(MAX_TENTATIVAS):
        resposta = sessao.get(url, params=params, timeout=120)
        if resposta.status_code == 401:
            raise SystemExit(
                "Token recusado (expirado ou sem a permissão Notes.Read). "
                f"Gere outro e rode de novo.\nResposta da API: {resposta.text}"
            )
        if resposta.status_code == 429 or resposta.status_code >= 500:
            espera = int(resposta.headers.get("Retry-After", 15))
            print(f"  HTTP {resposta.status_code}, aguardando {espera}s...")
            time.sleep(espera)
            continue
        resposta.raise_for_status()
        return resposta
    raise SystemExit(f"Falhou após {MAX_TENTATIVAS} tentativas: {url}")


def listar(url, params=None):
    while url:
        dados = get(url, params).json()
        yield from dados["value"]
        url = dados.get("@odata.nextLink")
        params = None  # o nextLink já traz os parâmetros


def limpar_nome(nome):
    nome = re.sub(r'[\\/:*?"<>|#^\[\]]', " ", nome or "")
    nome = re.sub(r"\s+", " ", nome).strip(" .")
    return nome or "Sem título"


def nome_unico(nome, usados):
    """Devolve `nome` ou `nome (2)`, `nome (3)`... se já estiver em uso na pasta."""
    caminho = Path(nome)
    candidato = nome
    n = 2
    while candidato.lower() in usados:
        candidato = f"{caminho.stem} ({n}){caminho.suffix}"
        n += 1
    usados.add(candidato.lower())
    return candidato


def eh_do_graph(url):
    return bool(url) and urlparse(url).hostname == "graph.microsoft.com"


def baixar_imagens(soup, pasta, nome_pagina):
    for i, img in enumerate(soup.find_all("img"), 1):
        url = img.get("data-fullres-src") or img.get("src")
        if not eh_do_graph(url):
            continue
        resposta = get(url)
        tipo = resposta.headers.get("Content-Type", "").split(";")[0]
        extensao = mimetypes.guess_extension(tipo) or ".png"
        arquivo = f"{nome_pagina}-img{i}{extensao}"
        (pasta / arquivo).write_bytes(resposta.content)
        img["src"] = quote(arquivo)


def baixar_anexos(soup, pasta, usados):
    for obj in soup.find_all("object"):
        url = obj.get("data")
        if not eh_do_graph(url):
            continue
        arquivo = nome_unico(limpar_nome(obj.get("data-attachment")), usados)
        (pasta / arquivo).write_bytes(get(url).content)
        link = soup.new_tag("a", href=quote(arquivo))
        link.string = arquivo
        obj.replace_with(link)


def tem_arquivos(soup):
    """Indica se a página tem imagens ou anexos a baixar."""
    urls = [obj.get("data") for obj in soup.find_all("object")]
    urls += [img.get("data-fullres-src") or img.get("src") for img in soup.find_all("img")]
    return any(eh_do_graph(url) for url in urls)


def exportar_pagina(pagina, pasta, arquivo_md):
    """Só texto: `pasta/Página.md`. Com imagens/anexos: `pasta/Página/notas.md` + arquivos."""
    html = get(f"{API}/pages/{pagina['id']}/content").text
    soup = BeautifulSoup(html, "html.parser")
    nome_pagina = Path(arquivo_md).stem
    if tem_arquivos(soup):
        pasta = pasta / nome_pagina
        pasta.mkdir(exist_ok=True)
        arquivo_md = NOTA_COM_ARQUIVOS
    baixar_imagens(soup, pasta, nome_pagina)
    baixar_anexos(soup, pasta, usados={arquivo_md.lower()})
    markdown = markdownify(
        str(soup.body or soup),
        heading_style="ATX",
        keep_inline_images_in=["td", "th"],
    )
    markdown = re.sub(r"\n{3,}", "\n\n", markdown).strip() + "\n"
    # o .md é escrito por último: se existe, a página foi exportada por completo
    (pasta / arquivo_md).write_text(markdown, encoding="utf-8")


def exportar_secao(secao, pasta):
    pasta.mkdir(parents=True, exist_ok=True)
    paginas = listar(
        f"{API}/sections/{secao['id']}/pages",
        {"$select": "id,title", "$orderby": "createdDateTime", "$top": 100},
    )
    usados = set()
    for pagina in paginas:
        arquivo_md = nome_unico(limpar_nome(pagina.get("title")) + ".md", usados)
        pasta_com_arquivos = pasta / Path(arquivo_md).stem
        if (pasta / arquivo_md).exists() or (pasta_com_arquivos / NOTA_COM_ARQUIVOS).exists():
            continue
        print(f"  {pasta / arquivo_md}")
        exportar_pagina(pagina, pasta, arquivo_md)


def exportar_grupo(url, pasta):
    """`url` aponta para um caderno ou grupo de seções."""
    for secao in listar(f"{url}/sections", {"$select": "id,displayName"}):
        exportar_secao(secao, pasta / limpar_nome(secao["displayName"]))
    for grupo in listar(f"{url}/sectionGroups", {"$select": "id,displayName"}):
        exportar_grupo(
            f"{API}/sectionGroups/{grupo['id']}",
            pasta / limpar_nome(grupo["displayName"]),
        )


def escolher_caderno(nome):
    cadernos = list(listar(f"{API}/notebooks", {"$select": "id,displayName"}))
    if nome:
        cadernos = [c for c in cadernos if c["displayName"].lower() == nome.lower()]
    if len(cadernos) != 1:
        nomes = ", ".join(c["displayName"] for c in cadernos) or "nenhum"
        raise SystemExit(f"Informe o caderno com --caderno. Encontrados: {nomes}")
    return cadernos[0]


def main():
    parser = argparse.ArgumentParser(description="Exporta um caderno do OneNote para Markdown.")
    parser.add_argument("saida", type=Path, help="pasta de destino (ex.: o vault do Obsidian)")
    parser.add_argument("--caderno", help="nome do caderno (dispensável se só houver um)")
    parser.add_argument("--token-file", type=Path, default=Path("token.txt"))
    args = parser.parse_args()

    args.saida.mkdir(parents=True, exist_ok=True)
    token = args.token_file.read_text().strip()
    sessao.headers["Authorization"] = f"Bearer {token}"

    caderno = escolher_caderno(args.caderno)
    print(f"Caderno: {caderno['displayName']}")
    exportar_grupo(f"{API}/notebooks/{caderno['id']}", args.saida)
    print("Concluído.")


if __name__ == "__main__":
    main()
