"""
Acompanha processos no portal de serviços do TJRJ (Consultas Processuais): lê a "Fase atual" ou a
"Última movimentação" de cada processo, registra num Google Doc por processo e manda um e-mail
quando ela muda.

Caminho no site: "Consultas Processuais" > digita o número (NNNNNNN-DD.AAAA .8.19. OOOO) >
"Pesquisar" > clica no processo na tabela de resultados (coluna Código CNJ) > lê "Fase atual" ou
"Última movimentação" (o que aparecer), sem clicar em mais nada.

É a mesma ideia do consulta_eproc.py. O que muda:
  - o site, os botões clicados e o que é lido da tela: tudo fica no bloco "PREENCHER" abaixo;
  - no Google Drive, a pasta de acompanhamento é só deste site (NOME_PASTA_DRIVE), separada da do eproc;
  - os arquivos locais ficam em Downloads/processos/<NOME_SITE>, também separados do eproc;
  - o Chrome do robô usa outro perfil e outra porta (não se mistura com os outros robôs).

Depois de ler cada processo:
  - compara o texto lido com o da execução anterior (guardado no estado.json); mudou = novidade;
  - no Drive, dentro de NOME_PASTA_DRIVE, cada processo tem a sua pasta "Processo <número>" com o
    Google Doc do processo; cada mudança entra no topo do Doc;
  - no fim, manda UM e-mail (para EMAIL_DESTINO) com o que mudou e os links (EMAIL_SEMPRE = True:
    sai mesmo sem mudanças, com o resumo de cada processo).
No site só lê: não peticiona, não marca nada e não altera nada.

Precisa do Google Chrome instalado e de:
  pip install playwright pymupdf google-api-python-client google-auth-oauthlib

Google: usa o mesmo arquivo de acesso (client_secret_...json) e a mesma autorização do robô do
eproc, se já existirem em Downloads/processos/eproc/google. Não precisa configurar de novo.
  USAR_GOOGLE_DOCS = False  só o e-mail (sem Google Doc e sem Drive).
  USAR_GOOGLE = False       nada do Google: só o relatório .txt, sem e-mail.

Uso:
  python consulta_site.py            acompanha os processos digitados
  python consulta_site.py --mapear   abre o site e salva o HTML + print de cada tela em que você
                                     estiver (para descobrir os seletores e preencher o bloco abaixo)

Arquivos (em Downloads/processos/<NOME_SITE>):
  estado.json                 movimentações já vistas de cada processo e ids do Google (a "memória")
  relatorios/relatorio_*.txt  um relatório por execução
  relatorios/email_*.html     cópia de cada e-mail montado
  documentos/<processo>/      cópia dos documentos das movimentações novas
  mapeamento/                 telas salvas pelo --mapear
  google/token.json           autorização da conta (se não houver, usa a do eproc)
"""
import base64
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urljoin
from urllib.request import urlopen

# ===========================================================================
# PREENCHER: dados do site (quando tiver a URL e as telas)
# ===========================================================================

# Nome curto do site. Vai no nome das pastas, no Drive e no assunto do e-mail.
NOME_SITE = "portal_tjrj"
# Endereço inicial do site: a tela de login. Depois do login, o robô guarda o endereço da página que
# tem o botão "Consultas Processuais" e volta para ela quando precisar.
URL_SITE = "https://www3.tjrj.jus.br/idserverjus-front/#/login"

# Botão "Consultas Processuais" (div.btn-submenu com <h6 class="caption">Consultas Processuais</h6>).
SELETOR_MENU_CONSULTA = "div.btn-submenu:has(h6.caption:text-is('Consultas Processuais'))"
# Cliques, em ordem, da página inicial até a tela de busca.
PASSOS_ATE_CONSULTA: list[str] = [SELETOR_MENU_CONSULTA]
# Campo "Número do processo" (1ª parte: NNNNNNN-DD.AAAA). Depois dele vem o ".8.19." fixo e
# um 2º campo com os 4 últimos dígitos (a origem).
SELETOR_CAMPO = "input[name='numeroProcesso']"
# O robô começa quando aparece o botão "Consultas Processuais" ou o campo do número
# (se o site pedir login, ele espera você entrar).
SELETOR_LOGADO = f"{SELETOR_MENU_CONSULTA}, {SELETOR_CAMPO}"
# Botão "Pesquisar".
SELETOR_BOTAO = "button#botaoPesquisarProcesso"
# Link do processo na tabela de resultados (coluna "Codigo CNJ").
SELETOR_LINK_PROCESSO = "td[headers='Codigo CNJ'] a"

# O que é lido na tela do processo (sem clicar em mais nada). Cada processo mostra um ou outro:
# o robô procura o texto do rótulo na tela e pega o que está escrito ao lado/abaixo dele.
CAMPOS_LIDOS = ["Fase atual", "Última movimentação"]

# Voltar à tela de busca pelo endereço guardado (mais rápido). Se não der certo, o robô volta
# para a página de depois do login e refaz os cliques sozinho.
VOLTAR_PELO_ENDERECO = True

# ===========================================================================
# Configuração geral (igual à do eproc)
# ===========================================================================

PASTA_PROCESSOS = Path.home() / "Downloads" / "processos"
PASTA_BASE = PASTA_PROCESSOS / re.sub(r"[^\w.-]+", "_", NOME_SITE)
PASTA_PERFIL_CHROME = PASTA_PROCESSOS / f"perfil_chrome_{re.sub(r'[^\w.-]+', '_', NOME_SITE)}"
ARQUIVO_ESTADO = PASTA_BASE / "estado.json"
PASTA_RELATORIOS = PASTA_BASE / "relatorios"
PASTA_DOCUMENTOS = PASTA_BASE / "documentos"
PASTA_MAPEAMENTO = PASTA_BASE / "mapeamento"
PORTA_CHROME = 9224  # e-SISREC usa 9222 e eproc 9223: cada robô com a sua

USAR_GOOGLE = True
USAR_GOOGLE_DOCS = True
PASTA_GOOGLE = PASTA_BASE / "google"
# Onde está o acesso ao Google do robô do eproc (reaproveitado se este não tiver o seu).
PASTA_GOOGLE_EPROC = PASTA_PROCESSOS / "eproc" / "google"
# Pasta de acompanhamento SÓ deste site no Drive.
NOME_PASTA_DRIVE = f"Acompanhamento {NOME_SITE}"
EMAIL_DESTINO: list[str] = ["vitorribeiro0123@gmail.com", "glauco.wamburg@gmail.com"]
EMAIL_NA_PRIMEIRA_VEZ = False
EMAIL_SEMPRE = True

ESPERA_MS = 60_000
# Na primeira vez que um processo é consultado, quantas das últimas movimentações entram no relatório.
PRIMEIRA_VEZ_REGISTROS = 1
# Máximo de caracteres do texto de cada documento no relatório (0 = sem limite).
LIMITE_TEXTO = 8000


def agora() -> str:
    return datetime.now().strftime("%d/%m/%Y %H:%M:%S")


def erro_curto(e: Exception) -> str:
    """Só a 1ª linha do erro (o Playwright junta um 'Call log' enorme)."""
    return (str(e).strip().splitlines() or [type(e).__name__])[0]


def so_digitos(texto: str) -> str:
    return re.sub(r"\D", "", texto or "")


def verificar_configuracao():
    """Avisa o que falta preencher no bloco PREENCHER antes de abrir qualquer coisa."""
    if not URL_SITE:
        raise SystemExit("Falta preencher URL_SITE no começo do arquivo (bloco PREENCHER): o endereço "
                         "da página que tem o botão 'Consultas Processuais'.")


# ---------------------------------------------------------------------------
# Chrome
# ---------------------------------------------------------------------------

def encontrar_chrome() -> str | None:
    """Caminho do Chrome (ou do Edge, se não houver Chrome). CHROME_PATH tem prioridade."""
    candidatos = [os.getenv("CHROME_PATH"), shutil.which("chrome"), shutil.which("msedge")]
    for base in (os.getenv("PROGRAMFILES"), os.getenv("PROGRAMFILES(X86)"), os.getenv("LOCALAPPDATA")):
        if base:
            candidatos.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
    for base in (os.getenv("PROGRAMFILES(X86)"), os.getenv("PROGRAMFILES")):
        if base:
            candidatos.append(os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"))
    return next((c for c in candidatos if c and os.path.isfile(c)), None)


def endereco_chrome() -> str | None:
    """Endereço da porta de conexão do Chrome do robô, ou None se ele não estiver aberto."""
    for host in ("127.0.0.1", "[::1]"):
        endereco = f"http://{host}:{PORTA_CHROME}"
        try:
            with urlopen(f"{endereco}/json/version", timeout=2):
                return endereco
        except Exception:
            pass
    return None


def abrir_chrome():
    """Abre um Chrome normal (não controlado pelo robô) já no site, para você fazer o login."""
    if endereco_chrome():
        print(f"Chrome do robô já está aberto (porta {PORTA_CHROME}); usando ele.")
        return
    chrome = encontrar_chrome()
    if not chrome:
        raise SystemExit("Chrome não encontrado. Instale o Google Chrome ou defina CHROME_PATH "
                         "com o caminho do chrome.exe.")
    PASTA_PERFIL_CHROME.mkdir(parents=True, exist_ok=True)
    subprocess.Popen([chrome,
                      f"--remote-debugging-port={PORTA_CHROME}",  # só aceita conexões deste computador
                      f"--user-data-dir={PASTA_PERFIL_CHROME}",
                      "--no-first-run", "--no-default-browser-check",
                      URL_SITE])
    limite = time.monotonic() + 30
    while not endereco_chrome():
        if time.monotonic() > limite:
            raise SystemExit(f"O Chrome abriu, mas a porta {PORTA_CHROME} não respondeu. Se já havia "
                             f"um Chrome com este perfil aberto, feche-o e rode de novo.")
        time.sleep(0.5)


def esperar_login(context):
    """Espera, sem limite de tempo, alguma aba mostrar o SELETOR_LOGADO."""
    print("=" * 60)
    print("Se o site pedir login, entre na janela do Chrome que abriu.")
    print("O robô continua sozinho quando aparecer o botão 'Consultas Processuais'.")
    print("=" * 60)
    while True:
        for page in list(context.pages):
            try:
                if page.locator(SELETOR_LOGADO).count() > 0:
                    print("Login detectado.")
                    return page
            except Exception:
                pass  # a aba estava trocando de página
        try:
            (context.pages[0] if context.pages else context.new_page()).wait_for_timeout(1000)
        except Exception:
            time.sleep(1)


# ---------------------------------------------------------------------------
# Consulta
# ---------------------------------------------------------------------------

class Robo:
    def __init__(self, page):
        self.page = page
        self.url_inicio = page.url  # a página de depois do login (com "Consultas Processuais")
        self.url_consulta: str | None = None  # endereço da tela de busca, guardado na 1ª vez
        self.campos_lidos: list[dict] = []

    def abrir_consulta(self):
        """Chega à tela de busca: pelo endereço guardado ou clicando em 'Consultas Processuais'."""
        page = self.page
        campo = page.locator(SELETOR_CAMPO).first
        if self.url_consulta:
            try:
                page.goto(self.url_consulta)
                campo.wait_for(state="visible", timeout=15_000)
                return
            except Exception:
                self.url_consulta = None  # o endereço não leva direto à busca: refaz os cliques
        if not campo.is_visible() and page.locator(PASSOS_ATE_CONSULTA[0]).count() == 0:
            page.goto(self.url_inicio)
        for seletor in PASSOS_ATE_CONSULTA:
            if campo.is_visible():
                break
            page.locator(seletor).first.click(timeout=ESPERA_MS)
        campo.wait_for(state="visible", timeout=ESPERA_MS)
        if VOLTAR_PELO_ENDERECO:
            self.url_consulta = page.url

    def digitar_numero(self, numero: str):
        """O campo tem duas partes: NNNNNNN-DD.AAAA  .8.19.  OOOO. Digita a 1ª no campo do número e
        os 4 últimos dígitos no campo seguinte (se o número vier completo, com 20 dígitos)."""
        page = self.page
        digitos = so_digitos(numero)
        campo = page.locator(SELETOR_CAMPO).first
        origem = campo.locator("xpath=following::input[1]")
        if len(digitos) == 20 and origem.count():
            partes = [(campo, digitos[:13]), (origem, digitos[16:])]  # pula o 8 e o 19 (fixos)
        else:
            partes = [(campo, digitos or numero)]
        for entrada, valor in partes:
            entrada.click()
            entrada.fill("")
            entrada.press_sequentially(valor, delay=40)  # digita tecla a tecla, por causa da máscara
            if so_digitos(entrada.input_value()) != valor:
                entrada.fill(valor)

    def ler_campos(self) -> list[dict]:
        return self.page.evaluate(JS_CAMPOS, CAMPOS_LIDOS)

    def esperar_campos(self, segundos: float) -> list[dict]:
        limite = time.monotonic() + segundos
        while True:
            campos = self.ler_campos()
            if campos or time.monotonic() > limite:
                return campos
            self.page.wait_for_timeout(500)

    def abrir_processo(self, numero: str):
        """Digita o número, clica em Pesquisar, abre o processo na tabela de resultados e lê a
        Fase atual / Última movimentação."""
        principal = page = self.page
        self.abrir_consulta()
        self.digitar_numero(numero)
        page.locator(SELETOR_BOTAO).first.click()

        # Espera a tabela de resultados (ou o processo, se o site abrir direto).
        links = page.locator(SELETOR_LINK_PROCESSO)
        limite = time.monotonic() + ESPERA_MS / 1000
        while links.count() == 0:
            if self.ler_campos():
                self.campos_lidos = self.ler_campos()
                return
            if time.monotonic() > limite:
                raise RuntimeError("processo não encontrado (a pesquisa não mostrou resultados). "
                                   "Confira o número.")
            page.wait_for_timeout(500)

        alvo = links.first
        for i in range(links.count()):
            if so_digitos(numero) and so_digitos(numero) in so_digitos(links.nth(i).inner_text()):
                alvo = links.nth(i)
                break
        abas_antes = len(page.context.pages)
        alvo.click()
        page.wait_for_timeout(1000)
        if len(page.context.pages) > abas_antes:  # o processo abriu numa aba nova
            self.page = page.context.pages[-1]
            self.page.wait_for_load_state()
        try:
            self.campos_lidos = self.esperar_campos(ESPERA_MS / 1000)
        finally:
            if self.page is not principal:
                self.page.close()
                self.page = principal
        if not self.campos_lidos:
            raise RuntimeError("abri o processo, mas não achei " + " nem ".join(f"'{c}'" for c in CAMPOS_LIDOS) +
                               " na tela.")

    def ler_registros(self) -> list[dict]:
        """O que foi lido na tela do processo (Fase atual / Última movimentação)."""
        return montar_registros(self.campos_lidos)

    def baixar(self, url: str) -> tuple[bytes, str]:
        """Baixa um endereço com o login do navegador. Devolve (conteúdo, content-type)."""
        return resultado_download(self.page.evaluate(JS_BAIXAR, url))


# Código que roda dentro da página: acha cada rótulo (ex.: "Fase atual") e pega o valor ao lado
# dele (no elemento seguinte, ou no mesmo bloco, ou no mesmo texto depois dos dois-pontos).
JS_CAMPOS = """rotulos => {
    const norm = s => (s || '').normalize('NFD').replace(/[\\u0300-\\u036f]/g, '')
        .replace(/\\s+/g, ' ').trim().toLowerCase().replace(/\\s*:$/, '');
    const visiveis = [...document.querySelectorAll('body *')]
        .filter(el => el.getClientRects().length && !['SCRIPT', 'STYLE'].includes(el.tagName));
    const saida = [];
    for (const rotulo of rotulos) {
        const alvo = norm(rotulo);
        let valor = '';
        const label = visiveis.find(el => norm(el.innerText) === alvo);
        if (label) {
            for (let s = label.nextElementSibling; s && !valor; s = s.nextElementSibling)
                valor = s.innerText.trim();
            for (let p = label.parentElement, i = 0; p && !valor && i < 3; p = p.parentElement, i++)
                valor = p.innerText.replace(label.innerText, '').trim().replace(/^:\\s*/, '');
        } else {
            // "Fase atual: Conclusão" num elemento só: pega o menor elemento que começa pelo rótulo.
            const juntos = visiveis.filter(el => norm(el.innerText).startsWith(alvo + ':'))
                .sort((a, b) => a.innerText.length - b.innerText.length);
            if (juntos.length)
                valor = juntos[0].innerText.trim().replace(/^[^:]*:\\s*/, '');
        }
        if (valor) saida.push({rotulo, valor: valor.slice(0, 2000)});
    }
    return saida;
}"""

# O download é feito de dentro da própria aba do site, para ir com o seu login.
JS_BAIXAR = """async url => {
    const r = await fetch(url, {credentials: 'include'});
    const bytes = new Uint8Array(await r.arrayBuffer());
    let bin = '';
    for (let i = 0; i < bytes.length; i += 32768)
        bin += String.fromCharCode(...bytes.subarray(i, i + 32768));
    return {ok: r.ok, status: r.status, tipo: r.headers.get('content-type') || '', b64: btoa(bin)};
}"""

PADRAO_DATA = r"\d{2}/\d{2}/\d{4}( \d{2}:\d{2}(:\d{2})?)?"


def montar_registros(campos: list[dict]) -> list[dict]:
    """Um registro por campo lido (Fase atual / Última movimentação). A 'chave' muda quando o texto
    muda: é assim que o robô percebe a mudança de uma execução para outra."""
    registros = []
    for i, campo in enumerate(campos, 1):
        valor = campo["valor"]
        data = (re.search(PADRAO_DATA, valor) or [""])[0]
        chave = hashlib.sha1(f"{campo['rotulo']}|{' '.join(valor.split())}".encode("utf-8")).hexdigest()[:16]
        registros.append({"chave": chave, "rotulo": campo["rotulo"], "data": data,
                          "descricao": f"{campo['rotulo']}: {valor}", "docs": [], "ordem": i})
    return registros


def resultado_download(resultado: dict) -> tuple[bytes, str]:
    if resultado.get("erro"):
        raise RuntimeError(f"falha ao baixar: {resultado['erro']}")
    if not resultado["ok"]:
        raise RuntimeError(f"o site respondeu HTTP {resultado['status']}")
    return base64.b64decode(resultado["b64"]), resultado["tipo"]


# ---------------------------------------------------------------------------
# Modo de mapeamento (para descobrir os seletores)
# ---------------------------------------------------------------------------

def mapear():
    """Abre o site e, a cada Enter, salva o HTML e um print de cada aba aberta."""
    from playwright.sync_api import sync_playwright

    verificar_configuracao()
    abrir_chrome()
    PASTA_MAPEAMENTO.mkdir(parents=True, exist_ok=True)
    print("=" * 60)
    print("Faça o login e vá passando pelas telas (busca, resultado, processo, documento).")
    print("Em cada tela, volte aqui e aperte Enter: o robô salva o HTML e um print dela.")
    print("Digite 'sair' para terminar.")
    print("=" * 60)
    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(endereco_chrome())
        try:
            n = 0
            while input("Enter = salvar a tela / sair: ").strip().lower() != "sair":
                n += 1
                for i, page in enumerate(browser.contexts[0].pages, 1):
                    if page.url.startswith(("about:", "chrome:", "devtools:")):
                        continue
                    base = PASTA_MAPEAMENTO / f"tela{n:02d}_aba{i}"
                    partes = [f"<!-- {page.url} -->\n", page.content()]
                    for j, quadro in enumerate(page.frames[1:], 1):  # iframes (o site pode usar)
                        try:
                            partes.append(f"\n\n<!-- ===== IFRAME {j}: {quadro.url} ===== -->\n{quadro.content()}")
                        except Exception:
                            pass
                    base.with_suffix(".html").write_text("".join(partes), encoding="utf-8")
                    try:
                        page.screenshot(path=str(base.with_suffix(".png")), full_page=True)
                    except Exception:
                        pass
                    print(f"  salvo: {base.name} ({page.url})")
        finally:
            try:
                browser.close()  # só desconecta; o Chrome continua aberto
            except Exception:
                pass
    print(f"Telas salvas em: {PASTA_MAPEAMENTO}")
    try:
        os.startfile(PASTA_MAPEAMENTO)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Texto dos documentos
# ---------------------------------------------------------------------------

class TextoHTML(HTMLParser):
    """Tira o texto de uma página HTML e anota os iframes/embeds (onde o documento pode estar)."""

    IGNORAR = {"script", "style", "head", "title"}
    BLOCOS = {"p", "div", "br", "tr", "li", "h1", "h2", "h3", "h4", "table", "section"}

    def __init__(self):
        super().__init__()
        self.partes: list[str] = []
        self.quadros: list[str] = []
        self._ignorando = 0

    def handle_starttag(self, tag, attrs):
        if tag in self.IGNORAR:
            self._ignorando += 1
        if tag in self.BLOCOS:
            self.partes.append("\n")
        if tag in ("iframe", "embed", "frame", "object"):
            a = dict(attrs)
            src = a.get("src") or a.get("data")
            if src and not src.startswith(("about:", "javascript:")):
                self.quadros.append(src)

    def handle_endtag(self, tag):
        if tag in self.IGNORAR and self._ignorando:
            self._ignorando -= 1

    def handle_data(self, data):
        if not self._ignorando:
            self.partes.append(data)

    def texto(self) -> str:
        texto = "".join(self.partes)
        texto = re.sub(r"[ \t\xa0]+", " ", texto)
        return re.sub(r"\n\s*\n+", "\n\n", texto).strip()


def decodificar(conteudo: bytes, tipo: str) -> str:
    m = re.search(r"charset=([\w-]+)", tipo, re.I)
    for cod in ([m.group(1)] if m else []) + ["utf-8", "latin-1"]:
        try:
            return conteudo.decode(cod)
        except (UnicodeDecodeError, LookupError):
            pass
    return conteudo.decode("latin-1", errors="replace")


def texto_pdf(conteudo: bytes) -> str:
    import pymupdf
    with pymupdf.open(stream=conteudo, filetype="pdf") as pdf:
        texto = "\n".join(pagina.get_text() for pagina in pdf).strip()
    return texto or "(PDF sem texto: provavelmente é digitalizado/imagem. Veja o arquivo salvo.)"


def nome_arquivo(texto: str) -> str:
    return re.sub(r"[^\w.-]+", "_", texto).strip("_")[:80] or "documento"


def ler_documento(robo: Robo, url: str, destino_sem_ext: Path, profundidade: int = 0) -> tuple[str, Path]:
    """Baixa o documento, salva uma cópia e devolve (texto, arquivo salvo). Se a página só embrulha
    o documento num iframe, segue o iframe."""
    conteudo, tipo = robo.baixar(url)
    if conteudo[:4] == b"%PDF" or "pdf" in tipo.lower():
        arquivo = destino_sem_ext.with_suffix(".pdf")
        arquivo.write_bytes(conteudo)
        return texto_pdf(conteudo), arquivo

    if "html" in tipo.lower() or conteudo.lstrip()[:1] == b"<":
        html = decodificar(conteudo, tipo)
        leitor = TextoHTML()
        leitor.feed(html)
        texto = leitor.texto()
        if leitor.quadros and profundidade < 2 and len(texto) < 300:
            return ler_documento(robo, urljoin(url, leitor.quadros[0]), destino_sem_ext, profundidade + 1)
        arquivo = destino_sem_ext.with_suffix(".html")
        arquivo.write_bytes(conteudo)
        return texto, arquivo

    extensao = {"image/jpeg": ".jpg", "image/png": ".png"}.get(tipo.split(";")[0].strip(), ".bin")
    arquivo = destino_sem_ext.with_suffix(extensao)
    arquivo.write_bytes(conteudo)
    return f"(Arquivo do tipo '{tipo or 'desconhecido'}': sem texto. Veja o arquivo salvo.)", arquivo


# ---------------------------------------------------------------------------
# Estado e textos
# ---------------------------------------------------------------------------

def carregar_estado() -> dict:
    if not ARQUIVO_ESTADO.exists():
        return {}
    try:
        return json.loads(ARQUIVO_ESTADO.read_text(encoding="utf-8"))
    except Exception as e:
        raise SystemExit(f"Não consegui ler {ARQUIVO_ESTADO} ({e}). Restaure uma cópia; não apague, "
                         f"senão o robô esquece o que já foi visto.")


def salvar_estado(estado: dict):
    ARQUIVO_ESTADO.parent.mkdir(parents=True, exist_ok=True)
    temporario = ARQUIVO_ESTADO.with_suffix(".tmp")
    temporario.write_text(json.dumps(estado, ensure_ascii=False, indent=2), encoding="utf-8")
    temporario.replace(ARQUIVO_ESTADO)


def recortar(texto: str) -> str:
    if LIMITE_TEXTO and len(texto) > LIMITE_TEXTO:
        return texto[:LIMITE_TEXTO] + f"\n[... texto cortado em {LIMITE_TEXTO} caracteres; veja o arquivo]"
    return texto


def recuar(texto: str, espacos: int) -> str:
    return "\n".join(" " * espacos + linha for linha in texto.splitlines())


def rotulo_doc(doc: dict) -> str:
    rotulo = doc["nome"] or "documento"
    if doc["titulo"] and doc["titulo"] != rotulo:
        rotulo += f" ({doc['titulo']})"
    return rotulo


def primeira_linha(texto: str) -> str:
    return next((l.strip() for l in texto.splitlines() if l.strip()), "")


def titulo_registro(registro: dict) -> str:
    data = f" - {registro['data']}" if registro["data"] else ""
    return f"{registro['rotulo']}{data} (visto em {registro.get('visto_em') or agora()[:10]})"


# ---------------------------------------------------------------------------
# Consulta de um processo
# ---------------------------------------------------------------------------

def ler_documentos_registro(robo, numero: str, registro: dict):
    """Abre os documentos da movimentação, salva uma cópia e guarda o texto em registro['lidos']."""
    pasta = PASTA_DOCUMENTOS / nome_arquivo(numero)
    registro["lidos"] = []
    for doc in registro["docs"]:
        lido = {"rotulo": rotulo_doc(doc), "texto": "", "arquivo": None, "erro": None, "link": None}
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            data = so_digitos(registro["data"])[:8] or registro["chave"]
            lido["texto"], lido["arquivo"] = ler_documento(
                robo, doc["href"], pasta / nome_arquivo(f"{data}_{registro['chave'][:6]}_{doc['nome']}"))
        except Exception as e:
            lido["erro"] = erro_curto(e)
            print(f"  ERRO no documento {lido['rotulo']}: {lido['erro']}")
        registro["lidos"].append(lido)


def acompanhar(robo, numero: str, estado: dict, ler_ultimo: bool = False) -> dict:
    """Consulta um processo e lê os documentos das movimentações novas. NÃO grava o estado: quem
    chama grava depois que o Google Doc for atualizado (se o Google falhar, tenta de novo depois).
    ler_ultimo: lê também os documentos da última movimentação mesmo sem mudança (para criar o Doc)."""
    robo.abrir_processo(numero)
    registros = robo.ler_registros()
    if not registros:
        raise RuntimeError("não encontrei nenhuma movimentação na tela do processo")

    vistos = estado.get(numero, {}).get("vistos")
    if vistos is None:
        situacao = "primeira"
        novos = registros[-PRIMEIRA_VEZ_REGISTROS:] if PRIMEIRA_VEZ_REGISTROS else []
    else:
        vistos = set(vistos)
        novos = [r for r in registros if r["chave"] not in vistos]
        situacao = "novos" if novos else "sem_mudanca"

    for registro in novos:
        ler_documentos_registro(robo, numero, registro)
    if ler_ultimo and not novos:
        ler_documentos_registro(robo, numero, registros[-1])

    return {"numero": numero, "situacao": situacao, "registros": registros, "novos": novos,
            "total": len(registros)}


def resumo(r: dict) -> str:
    numero = r["numero"]
    if r["situacao"] == "erro":
        return f"PROCESSO {numero}: {r['mensagem']}"
    ultima = primeira_linha(r["registros"][-1]["descricao"]) if r.get("registros") else ""
    if r["situacao"] == "primeira":
        return f"PROCESSO {numero}: primeira consulta ({ultima})."
    if r["situacao"] == "sem_mudanca":
        return f"PROCESSO {numero}: sem mudanças ({ultima})."
    return f"PROCESSO {numero}: mudou ({ultima})."


def linhas_relatorio(r: dict) -> list[str]:
    """Relatório em texto (cópia local, em relatorios/)."""
    linhas = [resumo(r)]
    if r.get("link_doc"):
        linhas.append(f"  Google Doc: {r['link_doc']}")
    if r.get("link_pasta"):
        linhas.append(f"  Pasta no Drive: {r['link_pasta']}")
    if r.get("erro_google"):
        linhas.append(f"  ERRO no Google: {r['erro_google']} (vai ser tentado de novo na próxima vez)")
    for registro in sorted(r.get("novos", []), key=lambda e: e["ordem"], reverse=True):
        linhas += ["", "  " + titulo_registro(registro), recuar(registro["descricao"], 4)]
        for lido in registro.get("lidos", []):
            linhas += ["", f"    >> Documento {lido['rotulo']}"]
            if lido["erro"]:
                linhas.append(f"       ERRO ao abrir o documento: {lido['erro']}")
                continue
            linhas.append(f"       Arquivo: {lido['arquivo']}")
            if lido["link"]:
                linhas.append(f"       No Drive: {lido['link']}")
            linhas.append(recuar(recortar(lido["texto"]), 7))
    return linhas


# ---------------------------------------------------------------------------
# Google (Docs, Drive e Gmail) — mesma lógica do eproc, com a pasta só deste site
# ---------------------------------------------------------------------------

# drive.file: o robô só enxerga os arquivos que ele mesmo criou (não lê o resto do seu Drive).
ESCOPOS_GOOGLE = ["https://www.googleapis.com/auth/drive.file",
                  "https://www.googleapis.com/auth/gmail.send"]
TIPO_DOC = "application/vnd.google-apps.document"
TIPO_PASTA = "application/vnd.google-apps.folder"
MARCADOR_REGISTROS = "Movimentações (mais recentes primeiro)"

INSTRUCOES_GOOGLE = """
Falta o arquivo de acesso ao Google (client_secret_....json).

Se o robô do eproc já funciona, copie o arquivo dele de:
  {pasta_eproc}
(o robô procura lá sozinho; se não achou, é porque não está lá).

Senão, crie um (uma vez só, logado na conta Google que vai mandar os e-mails):
  1. Entre em https://console.cloud.google.com e crie um projeto (ex.: "Robo processos").
  2. Em "APIs e serviços" > "Biblioteca", ative: Google Drive API, Google Docs API e Gmail API.
  3. Em "APIs e serviços" > "Tela de consentimento OAuth": tipo Externo, preencha o nome do app e o
     seu e-mail, e em "Usuários de teste" adicione a conta Google que vai ser usada.
  4. Em "APIs e serviços" > "Credenciais" > "Criar credenciais" > "ID do cliente OAuth",
     tipo "App para computador". Baixe o JSON.
  5. Salve o JSON nesta pasta: {pasta}
  6. Rode o robô de novo. O navegador abre: entre com a conta que vai MANDAR os e-mails e autorize.

Para rodar sem o Google (só o relatório .txt), ponha USAR_GOOGLE = False no começo do arquivo.
"""


def achar_arquivo_cliente() -> Path | None:
    for pasta in (PASTA_GOOGLE, PASTA_GOOGLE_EPROC):
        if (pasta / "credentials.json").exists():
            return pasta / "credentials.json"
        baixados = sorted(pasta.glob("client_secret*.json")) if pasta.exists() else []
        if baixados:
            return baixados[-1]
    return None


def credenciais_google():
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow

    arquivo_token = PASTA_GOOGLE / "token.json"
    # Sem autorização própria, reaproveita a do robô do eproc (mesma conta, mesmos escopos).
    origem_token = arquivo_token if arquivo_token.exists() else PASTA_GOOGLE_EPROC / "token.json"
    creds = None
    if origem_token.exists():
        creds = Credentials.from_authorized_user_file(str(origem_token), ESCOPOS_GOOGLE)
    if creds and creds.valid:
        return creds
    if creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
            PASTA_GOOGLE.mkdir(parents=True, exist_ok=True)
            arquivo_token.write_text(creds.to_json(), encoding="utf-8")
            return creds
        except Exception:
            print("A autorização do Google expirou; é preciso entrar na conta de novo.")
    arquivo_cliente = achar_arquivo_cliente()
    if not arquivo_cliente:
        PASTA_GOOGLE.mkdir(parents=True, exist_ok=True)
        raise SystemExit(INSTRUCOES_GOOGLE.format(pasta=PASTA_GOOGLE, pasta_eproc=PASTA_GOOGLE_EPROC))
    print("Abrindo o navegador para você entrar na conta Google e autorizar o robô...")
    fluxo = InstalledAppFlow.from_client_secrets_file(str(arquivo_cliente), ESCOPOS_GOOGLE)
    creds = fluxo.run_local_server(port=0, prompt="consent")
    PASTA_GOOGLE.mkdir(parents=True, exist_ok=True)
    arquivo_token.write_text(creds.to_json(), encoding="utf-8")
    return creds


def tamanho_docs(texto: str) -> int:
    """O Google Docs conta posições em unidades UTF-16 (um emoji vale 2)."""
    return len(texto.encode("utf-16-le")) // 2


def limpar_docs(texto: str) -> str:
    """Tira caracteres de controle que o Google Docs recusa; cada bloco vira uma linha só."""
    texto = texto.replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f￾￿]", "", texto)


def requisicoes_insercao(indice: int, blocos: list[tuple[str, str, str | None]],
                         quebra_antes: bool = False) -> list[dict]:
    """Pedidos ao Google Docs para inserir os blocos (texto, estilo, link) a partir de `indice`.
    Cada bloco vira um parágrafo com o estilo dado (TITLE, HEADING_1, NORMAL_TEXT...)."""
    blocos = [(limpar_docs(t), estilo, link) for t, estilo, link in blocos]
    texto = ("\n" if quebra_antes else "") + "".join(t + "\n" for t, _, _ in blocos)
    pedidos = [
        {"insertText": {"location": {"index": indice}, "text": texto}},
        # O texto inserido herdaria o estilo do vizinho (negrito, link...): zera.
        {"updateTextStyle": {"range": {"startIndex": indice, "endIndex": indice + tamanho_docs(texto)},
                             "textStyle": {}, "fields": "bold,italic,underline,link"}},
    ]
    pos = indice + (1 if quebra_antes else 0)
    for t, estilo, link in blocos:
        fim = pos + tamanho_docs(t) + 1
        pedidos.append({"updateParagraphStyle": {"range": {"startIndex": pos, "endIndex": fim},
                                                 "paragraphStyle": {"namedStyleType": estilo},
                                                 "fields": "namedStyleType"}})
        if link and t:
            pedidos.append({"updateTextStyle": {"range": {"startIndex": pos, "endIndex": fim - 1},
                                                "textStyle": {"link": {"url": link}}, "fields": "link"}})
        pos = fim
    return pedidos


def blocos_registro(registro: dict) -> list[tuple[str, str, str | None]]:
    blocos = [(titulo_registro(registro), "HEADING_2", None)]
    blocos += [(linha, "NORMAL_TEXT", None) for linha in registro["descricao"].splitlines() if linha.strip()]
    if "lidos" in registro:
        for lido in registro["lidos"]:
            blocos.append((f"Documento {lido['rotulo']}", "HEADING_3", lido["link"]))
            if lido["erro"]:
                blocos.append((f"Erro ao abrir o documento: {lido['erro']}", "NORMAL_TEXT", None))
            else:
                blocos += [(linha, "NORMAL_TEXT", None) for linha in recortar(lido["texto"]).splitlines()]
    elif registro["docs"]:
        blocos.append(("Documentos: " + ", ".join(rotulo_doc(d) for d in registro["docs"]), "NORMAL_TEXT", None))
    blocos.append(("", "NORMAL_TEXT", None))
    return blocos


def link_doc(doc_id: str) -> str:
    return f"https://docs.google.com/document/d/{doc_id}/edit"


def link_pasta(pasta_id: str | None) -> str | None:
    return f"https://drive.google.com/drive/folders/{pasta_id}" if pasta_id else None


class Google:
    def __init__(self):
        from googleapiclient.discovery import build
        creds = credenciais_google()
        self.drive = build("drive", "v3", credentials=creds, cache_discovery=False)
        self.docs = build("docs", "v1", credentials=creds, cache_discovery=False)
        self.gmail = build("gmail", "v1", credentials=creds, cache_discovery=False)

    def existe(self, arquivo_id: str | None) -> bool:
        if not arquivo_id:
            return False
        try:
            return not self.drive.files().get(fileId=arquivo_id, fields="trashed").execute().get("trashed")
        except Exception as e:
            if getattr(getattr(e, "resp", None), "status", None) in (403, 404):
                return False  # apagado, ou não é mais acessível
            raise

    def pasta(self, nome: str, pai: str | None = None) -> str:
        """Id da pasta com esse nome (cria se não existir)."""
        nome_q = nome.replace("\\", "\\\\").replace("'", "\\'")
        q = f"mimeType='{TIPO_PASTA}' and name='{nome_q}' and trashed=false"
        if pai:
            q += f" and '{pai}' in parents"
        achadas = self.drive.files().list(q=q, fields="files(id)", pageSize=1).execute().get("files", [])
        if achadas:
            return achadas[0]["id"]
        corpo = {"name": nome, "mimeType": TIPO_PASTA}
        if pai:
            corpo["parents"] = [pai]
        return self.drive.files().create(body=corpo, fields="id").execute()["id"]

    def criar_doc(self, titulo: str, pasta_id: str) -> str:
        doc_id = self.drive.files().create(
            body={"name": titulo, "mimeType": TIPO_DOC, "parents": [pasta_id]}, fields="id").execute()["id"]
        cabecalho = [(titulo, "TITLE", None),
                     (f"Acompanhamento automático ({NOME_SITE}). Cada movimentação nova entra logo "
                      "abaixo, a mais recente primeiro. O que você escrever aqui é mantido.", "NORMAL_TEXT", None),
                     (MARCADOR_REGISTROS, "HEADING_1", None)]
        self.docs.documents().batchUpdate(
            documentId=doc_id, body={"requests": requisicoes_insercao(1, cabecalho)}).execute()
        return doc_id

    def ponto_de_insercao(self, doc_id: str) -> tuple[int, bool]:
        """Logo abaixo do título das movimentações. Se ele foi apagado, no fim."""
        doc = self.docs.documents().get(documentId=doc_id).execute()
        conteudo = doc["body"]["content"]
        for i, el in enumerate(conteudo):
            par = el.get("paragraph")
            if not par:
                continue
            texto = "".join(e.get("textRun", {}).get("content", "") for e in par.get("elements", []))
            if texto.strip() == MARCADOR_REGISTROS and i < len(conteudo) - 1:
                return el["endIndex"], False
        return conteudo[-1]["endIndex"] - 1, True

    def inserir(self, doc_id: str, blocos):
        indice, quebra = self.ponto_de_insercao(doc_id)
        self.docs.documents().batchUpdate(
            documentId=doc_id, body={"requests": requisicoes_insercao(indice, blocos, quebra)}).execute()

    def subir(self, caminho: Path, pasta_id: str) -> str:
        import mimetypes
        from googleapiclient.http import MediaFileUpload
        tipo = mimetypes.guess_type(caminho.name)[0] or "application/octet-stream"
        arquivo = self.drive.files().create(
            body={"name": caminho.name, "parents": [pasta_id]},
            media_body=MediaFileUpload(str(caminho), mimetype=tipo, resumable=False),
            fields="id,webViewLink").execute()
        return arquivo["webViewLink"]

    def enviar_email(self, destinos: list[str], assunto: str, html: str):
        from email.message import EmailMessage
        msg = EmailMessage()
        msg["To"] = ", ".join(destinos)
        msg["Subject"] = assunto
        msg.set_content("Este e-mail tem a versão completa em HTML.")
        msg.add_alternative(html, subtype="html")
        bruto = base64.urlsafe_b64encode(msg.as_bytes()).decode()
        self.gmail.users().messages().send(userId="me", body={"raw": bruto}).execute()


def preparar_pasta_raiz(google: Google, estado: dict) -> str:
    """A pasta de acompanhamento deste site no Drive (NOME_PASTA_DRIVE)."""
    g = estado.setdefault("__google__", {})
    if not google.existe(g.get("pasta")):
        g["pasta"] = google.pasta(NOME_PASTA_DRIVE)
    return g["pasta"]


def sincronizar_google(google: Google, r: dict, estado: dict, pasta_raiz: str) -> dict:
    """Atualiza a pasta do processo no Drive ("Processo <número>", dentro de NOME_PASTA_DRIVE):
      - o Google Doc do processo: criado na 1ª vez só com a última movimentação; depois, cada
        movimentação nova é acrescentada no mesmo Doc;
      - os documentos das movimentações novas, salvos na mesma pasta.
    Devolve o que deve ir para o estado do processo."""
    numero = r["numero"]
    proc = estado.get(numero, {})
    doc_id = proc.get("doc_id")
    pasta = proc.get("pasta_processo")
    if r["situacao"] == "sem_mudanca" and pasta and google.existe(doc_id):
        return {"doc_id": doc_id, "link_doc": link_doc(doc_id),  # nada a fazer
                "pasta_processo": pasta, "link_pasta": link_pasta(pasta)}

    if not google.existe(pasta):
        pasta = google.pasta(f"Processo {numero}", pasta_raiz)

    if google.existe(doc_id):
        registros_doc = r["novos"]
    else:
        doc_id = google.criar_doc(f"Processo {numero}", pasta)
        # Doc novo: só a última movimentação (ou as novas, se houver), não o histórico todo.
        registros_doc = r["novos"] or r["registros"][-1:]

    lidos = [l for e in registros_doc for l in e.get("lidos", []) if l["arquivo"]]
    # Arquivos já enviados (se o Google falhou no meio da vez anterior, não sobe de novo).
    enviados = estado.setdefault("__google__", {}).setdefault("enviados", {})
    for lido in lidos:
        chave = str(lido["arquivo"])
        if chave not in enviados:
            enviados[chave] = google.subir(Path(lido["arquivo"]), pasta)
            salvar_estado(estado)
        lido["link"] = enviados[chave]

    blocos = []
    for registro in sorted(registros_doc, key=lambda e: e["ordem"], reverse=True):
        blocos += blocos_registro(registro)
    if blocos:
        google.inserir(doc_id, blocos)
    return {"doc_id": doc_id, "link_doc": link_doc(doc_id),
            "pasta_processo": pasta, "link_pasta": link_pasta(pasta)}


def montar_email(resultados: list[dict]) -> tuple[str, str] | None:
    """(assunto, html) do e-mail. Com EMAIL_SEMPRE, sai mesmo sem mudanças (com o resumo de cada
    processo); sem ele, None se nada mudou."""
    from html import escape

    def paragrafos(texto: str) -> str:
        return escape(texto).replace("\n", "<br>")

    def links(r: dict) -> str:
        saida = ""
        if r.get("link_doc"):
            saida += f" &middot; <a href='{escape(r['link_doc'])}'>Google Doc</a>"
        if r.get("link_pasta"):
            saida += f" &middot; <a href='{escape(r['link_pasta'])}'>pasta no Drive</a>"
        return saida

    mudaram = [r for r in resultados if not r.get("erro_google") and
               (r["situacao"] == "novos" or (EMAIL_NA_PRIMEIRA_VEZ and r["situacao"] == "primeira"))]
    sem_mudanca = [r for r in resultados if not r.get("erro_google") and r not in mudaram
                   and r["situacao"] in ("sem_mudanca", "primeira")]
    if not mudaram and not (EMAIL_SEMPRE and resultados):
        return None
    data = f"{datetime.now():%d/%m/%Y %H:%M}"
    if mudaram:
        total = sum(len(r["novos"]) for r in mudaram)
        assunto = f"{NOME_SITE}: {total} movimentação(ões) nova(s) em {len(mudaram)} processo(s) - {data}"
        abertura = f"Movimentações novas encontradas no {NOME_SITE} em {agora()}."
    else:
        assunto = f"{NOME_SITE}: sem movimentações novas - {data}"
        abertura = (f"Consulta feita no {NOME_SITE} em {agora()}: nenhum dos {len(resultados)} "
                    f"processo(s) teve movimentação nova.")
    partes = ["<div style='font-family:Arial,sans-serif;font-size:14px;color:#222'>",
              f"<p>{escape(abertura)}</p>"]
    for r in mudaram:
        partes.append(f"<h2 style='margin-top:28px;border-bottom:1px solid #ccc'>Processo {escape(r['numero'])}</h2>")
        partes.append(f"<p>{escape(resumo(r).split(': ', 1)[1])}")
        if r.get("link_doc"):
            partes.append(f" &middot; <a href='{escape(r['link_doc'])}'>Abrir o Google Doc do processo</a>")
        if r.get("link_pasta"):
            partes.append(f" &middot; <a href='{escape(r['link_pasta'])}'>Abrir a pasta do processo</a>")
        partes.append("</p>")
        for registro in sorted(r["novos"], key=lambda e: e["ordem"], reverse=True):
            partes.append(f"<h3 style='margin-bottom:4px'>{escape(titulo_registro(registro))}</h3>")
            partes.append(f"<p style='margin-top:0'>{paragrafos(registro['descricao'])}</p>")
            for lido in registro.get("lidos", []):
                link = f" (<a href='{escape(lido['link'])}'>abrir no Drive</a>)" if lido["link"] else ""
                partes.append(f"<p><b>Documento {escape(lido['rotulo'])}</b>{link}</p>")
                if lido["erro"]:
                    partes.append(f"<p style='color:#b00'>Erro ao abrir o documento: {escape(lido['erro'])}</p>")
                else:
                    partes.append("<div style='white-space:pre-wrap;border-left:3px solid #ccc;"
                                  f"padding-left:10px;color:#333'>{escape(recortar(lido['texto']))}</div>")
    if sem_mudanca:
        partes.append("<h3 style='margin-top:28px'>Processos sem movimentação nova</h3><ul>")
        for r in sem_mudanca:
            ultimo = r["registros"][-1]
            partes.append(f"<li><b>{escape(r['numero'])}</b>: última movimentação "
                          f"({escape(ultimo['data'] or 'sem data')}) - {escape(primeira_linha(ultimo['descricao']))}"
                          f"{links(r)}</li>")
        partes.append("</ul>")
    erros = [r for r in resultados if r["situacao"] == "erro" or r.get("erro_google")]
    if erros:
        partes.append("<h3 style='color:#b00'>Processos que deram erro</h3><ul>")
        partes += [f"<li>{escape(r['numero'])}: {escape(r.get('mensagem') or 'Google: ' + r['erro_google'])}</li>"
                   for r in erros]
        partes.append("</ul>")
    partes.append("</div>")
    return assunto, "".join(partes)


# ---------------------------------------------------------------------------
# Execução
# ---------------------------------------------------------------------------

def pedir_processos() -> list[str]:
    print("\nDigite ou cole os números dos processos (linha vazia termina):")
    numeros: list[str] = []
    while True:
        linha = input("> ").strip()
        if not linha:
            break
        for parte in re.split(r"[,;\s]+", linha):
            if parte and parte not in numeros:
                numeros.append(parte)
    return numeros


def consultar_todos(robo, numeros: list[str], estado: dict, google: Google | None) -> list[dict]:
    pasta_raiz = None
    resultados = []
    for i, numero in enumerate(numeros, 1):
        print(f"[{i}/{len(numeros)}] {numero}")
        try:
            # Se o Doc do processo ainda não existe, ele vai ser criado com a última movimentação:
            # então lê os documentos dela mesmo sem mudança.
            ler_ultimo = False
            if google and USAR_GOOGLE_DOCS:
                try:
                    ler_ultimo = not google.existe(estado.get(numero, {}).get("doc_id"))
                except Exception:
                    ler_ultimo = True
            r = acompanhar(robo, numero, estado, ler_ultimo)
        except Exception as e:
            r = {"numero": numero, "situacao": "erro", "mensagem": f"ERRO na consulta: {erro_curto(e)}"}
            print(f"  ERRO: {erro_curto(e)}")
            resultados.append(r)
            continue

        novo = dict(estado.get(numero, {}))
        # Guarda só o que está na tela agora: se a fase mudar e depois voltar, também avisa.
        novo.update(vistos=[reg["chave"] for reg in r["registros"]], consultado=agora(),
                    ultima=f"{r['registros'][-1]['data']} - {primeira_linha(r['registros'][-1]['descricao'])}")
        if google and USAR_GOOGLE_DOCS:
            try:
                pasta_raiz = pasta_raiz or preparar_pasta_raiz(google, estado)
                novo.update(sincronizar_google(google, r, estado, pasta_raiz))
                r["link_doc"] = novo["link_doc"]
                r["link_pasta"] = novo.get("link_pasta")
            except Exception as e:
                # Não grava o estado: na próxima vez o robô vê estas movimentações como novas de novo.
                r["erro_google"] = erro_curto(e)
                print(f"  ERRO no Google: {r['erro_google']} (vai ser tentado de novo na próxima vez)")
                resultados.append(r)
                continue
        estado[numero] = novo
        salvar_estado(estado)  # a cada processo, para não perder nada se cair
        print("  " + resumo(r))
        resultados.append(r)
    return resultados


def rodar_chrome(numeros, estado, google):
    from playwright.sync_api import sync_playwright

    abrir_chrome()
    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(endereco_chrome())
        try:
            page = esperar_login(browser.contexts[0])
            page.bring_to_front()
            page.set_default_timeout(ESPERA_MS)
            return consultar_todos(Robo(page), numeros, estado, google)
        finally:
            try:
                browser.close()  # só desconecta; o Chrome continua aberto
            except Exception:
                pass


def conectar_google() -> Google | None:
    if not USAR_GOOGLE:
        return None
    try:
        import googleapiclient  # noqa: F401
        import google_auth_oauthlib  # noqa: F401
    except ImportError:
        raise SystemExit("Faltam as bibliotecas do Google. Rode:\n"
                         "  pip install google-api-python-client google-auth-oauthlib\n"
                         "(ou ponha USAR_GOOGLE = False para rodar sem o Google)")
    google = Google()
    print("Conta Google conectada.")
    if not EMAIL_DESTINO:
        print("AVISO: EMAIL_DESTINO está vazio no começo do arquivo; o e-mail não vai ser enviado.")
    return google


def enviar_email_mudancas(google: Google | None, resultados: list[dict]):
    email = montar_email(resultados)
    if not email:
        print("Nenhuma movimentação nova: e-mail não enviado (EMAIL_SEMPRE = False).")
        return
    assunto, html = email
    PASTA_RELATORIOS.mkdir(parents=True, exist_ok=True)
    copia = PASTA_RELATORIOS / f"email_{datetime.now():%Y-%m-%d_%H%M%S}.html"
    copia.write_text(html, encoding="utf-8")  # cópia do e-mail, para conferir
    if not google or not EMAIL_DESTINO:
        print(f"E-mail não enviado (sem Google ou sem EMAIL_DESTINO). Cópia em: {copia}")
        return
    try:
        google.enviar_email(EMAIL_DESTINO, assunto, html)
        print(f"E-mail enviado para {', '.join(EMAIL_DESTINO)}.")
    except Exception as e:
        print(f"ERRO ao enviar o e-mail: {erro_curto(e)}. Cópia em: {copia}")


def main():
    if "--mapear" in sys.argv[1:]:
        mapear()
        return
    verificar_configuracao()
    numeros = pedir_processos()
    if not numeros:
        print("Nenhum processo digitado.")
        return
    estado = carregar_estado()
    google = conectar_google()  # antes do site: se faltar algo do Google, avisa logo

    inicio = agora()
    resultados = rodar_chrome(numeros, estado, google)

    relatorio = [f"RELATÓRIO {NOME_SITE} - {inicio}", "=" * 70]
    for r in resultados:
        relatorio += linhas_relatorio(r) + ["", "-" * 70]
    erros = [r["numero"] for r in resultados if r["situacao"] == "erro" or r.get("erro_google")]
    if erros:
        relatorio.append("Processos com erro (rode de novo só com eles): " + ", ".join(erros))
    PASTA_RELATORIOS.mkdir(parents=True, exist_ok=True)
    arquivo = PASTA_RELATORIOS / f"relatorio_{datetime.now():%Y-%m-%d_%H%M%S}.txt"
    arquivo.write_text("\n".join(relatorio) + "\n", encoding="utf-8")
    print(f"\nRelatório salvo em: {arquivo}")

    enviar_email_mudancas(google, resultados)
    if not google or not USAR_GOOGLE_DOCS:
        try:
            os.startfile(arquivo)  # sem o Google Doc, abre o relatório no Bloco de Notas
        except Exception:
            pass


if __name__ == "__main__":
    main()
