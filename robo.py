"""FotoBot Visual — pesquisa pelo navegador visível e gravação local."""
from __future__ import annotations
import csv
import json
import os
import subprocess
import sys
import hashlib
import io
import queue
import re
import threading
import time
import unicodedata
import urllib.request
import urllib.parse
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
from dataclasses import dataclass
from openpyxl import load_workbook
from PIL import Image, ImageOps

BRANDS = ["Avon", "Eudora", "Natura", "O Boticário", "QDB", "O.U.I"]
ORDER = {b: i for i,b in enumerate(BRANDS)}
ALIASES = {
    "QDB": r"\b(?:qdb|quem disse[,]? berenice)\b",
    "O.U.I": r"(?<!\w)(?:o[.\s]*u[.\s]*i\.?|oui paris)(?!\w)",
    "O Boticário": r"\b(?:o\s*)?boticario\b",
    "Avon": r"\bavon\b", "Eudora": r"\beudora\b", "Natura": r"\bnatura\b",
}
DOMAINS = {"Avon": ["avon.com.br"], "Eudora": ["eudora.com.br"],
           "Natura": ["natura.com.br"], "O Boticário": ["boticario.com.br"],
           "O.U.I": ["ouiparis.com"], "QDB": ["quemdisseberenice.com.br"]}
HEAD_PRODUCT = {"produto","nome","nome do produto","descricao","descricao do produto","item","nome produto","produtos","mercadoria"}
HEAD_BRAND = {"marca","fabricante","brand","marca do produto"}
HEAD_CODE = {"codigo","cod","sku","referencia","codigo do produto"}
MAX_BYTES = 15 * 1024 * 1024
Image.MAX_IMAGE_PIXELS = 35_000_000

def norm(value):
    return re.sub(r"\s+", " ", "".join(c for c in unicodedata.normalize("NFKD", str(value or "")) if not unicodedata.combining(c)).lower()).strip()

def brand_of(value):
    s = norm(value)
    for brand, pattern in ALIASES.items():
        if re.search(pattern, s): return brand
    return None

def clean(value):
    return str(value).strip() if value is not None else ""

@dataclass(frozen=True)
class Product:
    name: str
    brand: str | None
    code: str
    sheet: str
    row: int

def product_header(value):
    return value in HEAD_PRODUCT or any(value.startswith(h+" ") and brand_of(value[len(h):]) for h in ("produto","produtos"))

def parse_rows(rows, sheet):
    rows = list(rows)
    header = None
    for i, row in enumerate(rows[:30]):
        names = [norm(x) for x in row]
        if any(product_header(n) for n in names):
            header = i
            pcol = next(j for j,n in enumerate(names) if product_header(n))
            bcol = next((j for j,n in enumerate(names) if n in HEAD_BRAND), None)
            ccol = next((j for j,n in enumerate(names) if n in HEAD_CODE), None)
            break
    if header is None:
        raise ValueError(f"Aba '{sheet}': não encontrei uma coluna Produto ou Nome do produto.")
    def cell(row, col):
        return clean(row[col]) if col is not None and col < len(row) else ""
    current = brand_of(sheet)
    for i, row in enumerate(rows[header+1:], header+2):
        name, brand_text, code = cell(row,pcol), cell(row,bcol), cell(row,ccol)
        if brand_text:
            current = brand_of(brand_text)
        if not name:
            continue
        if norm(name) in HEAD_PRODUCT:
            continue
        if brand_of(name) and re.fullmatch(ALIASES[brand_of(name)], norm(name)):
            current = brand_of(name)
            continue
        direct = brand_of(name)
        explicit = brand_of(brand_text)
        # O.U.I deve prevalecer sobre a menção ao grupo Boticário.
        brand = "O.U.I" if "O.U.I" in (direct, explicit) else explicit or direct or current
        yield Product(name, brand, code, sheet, i)

def load_products(path, all_sheets=True):
    path = Path(path)
    warnings = []
    products = []
    if path.suffix.lower() == ".csv":
        for enc in ("utf-8-sig","cp1252"):
            try:
                content = path.read_text(encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError("Não foi possível ler a codificação do CSV.")
        try: dialect = csv.Sniffer().sniff(content[:8192], delimiters=";,\t")
        except csv.Error: dialect = csv.excel
        products.extend(parse_rows(csv.reader(io.StringIO(content), dialect), path.stem))
    elif path.suffix.lower() in (".xlsx",".xlsm"):
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in (list(wb) if all_sheets else [wb.worksheets[0]]):
                try: products.extend(parse_rows(ws.values, ws.title))
                except ValueError as exc: warnings.append(str(exc))
        finally: wb.close()
    else:
        raise ValueError("Escolha uma planilha .xlsx, .xlsm ou .csv.")
    if not products:
        raise ValueError("Nenhum produto encontrado. Confira o cabeçalho 'Produto'. " + " ".join(warnings))
    unique = {}
    for p in products:
        key = (p.brand, norm(p.name), norm(p.code))
        unique.setdefault(key, p)
    duplicates=len(products)-len(unique)
    if duplicates: warnings.append(f"{duplicates} linha(s) duplicada(s) ignorada(s).")
    return sorted(unique.values(), key=lambda p: ORDER.get(p.brand,99)), warnings

def filename(product):
    stem = re.sub(r"[^a-z0-9]+","-",norm(product.name)).strip("-")[:110] or "produto"
    if product.code:
        code = re.sub(r"[^a-z0-9]+","-",norm(product.code)).strip("-")[:30]
        if code: stem += "-" + code
    signature = hashlib.sha256(f"{norm(product.name)}|{norm(product.code)}".encode()).hexdigest()[:8]
    return f"{stem}-{signature}.jpg"

def terms(value):
    value = re.sub(r"(\d)(ml|mg|kg|g|l)\b", r"\1 \2", norm(value))
    return set(re.findall(r"[a-z0-9]+", value)) - {"o","a","de","da","do","das","dos","e","para","com","ml","g","avon","natura","eudora","boticario","oui","u","i","foto","produto","original"}

def rank(product, result):
    title = norm(result.get("title"))
    page = result.get("url") or result.get("source") or ""
    host = urllib.parse.urlsplit(page).hostname or ""
    official = any(host == d or host.endswith("." + d) for d in DOMAINS.get(product.brand, []))
    title_brand = brand_of(title)
    if title_brand and title_brand != product.brand:
        if not (product.brand == "O.U.I" and title_brand == "O Boticário"):
            return -1
    expected = terms(product.name)
    if not expected: return -1
    actual = terms(title)
    coverage = len(expected & actual) / len(expected)
    if coverage < 0.6 or not (official or title_brand == product.brand):
        return -1
    # Evita aceitar um volume diferente se o título informar volume.
    volumes = lambda v: set(re.findall(r"\b(\d+(?:[,.]\d+)?)\s*(ml|g|kg|l)\b",norm(v)))
    wanted, found = volumes(product.name), volumes(title)
    if wanted and found and not wanted.issubset(found): return -1
    # Quando a planilha especifica número de cor, evita fotos de outro tom.
    shade=re.search(r"\bcor\s+(\d+)\b",norm(product.name))
    if shade and not re.search(r"\b"+re.escape(shade.group(1))+r"\b",title): return -1
    return coverage * 10 + (3 if official else 0)

def search_query(product):
    return " ".join(f"{product.brand} {product.name} {product.code} foto produto".split())

def open_local(path):
    path = Path(path).resolve()
    if sys.platform == "win32":
        os.startfile(str(path))
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])

def official_domain(brand, url):
    host=(urllib.parse.urlsplit(url).hostname or "").lower()
    return any(host==d or host.endswith("."+d) for d in DOMAINS.get(brand,[]))

def extract_google_images(entries, base="https://www.google.com"):
    results=[]
    for entry in entries:
        href=urllib.parse.urljoin(base,entry.get("href") or "")
        params=urllib.parse.parse_qs(urllib.parse.urlsplit(href).query)
        img=(params.get("imgurl") or [""])[0]
        source=(params.get("imgrefurl") or [""])[0]
        if img.startswith(("https://","http://")) and source.startswith(("https://","http://")):
            results.append({"title":entry.get("title") or "", "image":img,"url":source})
    return results

def extract_product_images(data, page_url):
    """Lê apenas imagens do objeto Product; metadados de página como alternativa."""
    result=[]
    def walk(obj):
        if isinstance(obj,list):
            for value in obj: yield from walk(value)
        elif isinstance(obj,dict):
            types=obj.get("@type",[])
            if isinstance(types,str): types=[types]
            if any(t=="Product" or t.endswith("/Product") for t in types): yield obj
            for key in ("@graph","mainEntity","itemListElement"):
                if key in obj: yield from walk(obj[key])
    def add(name, imgs):
        if not isinstance(imgs,list): imgs=[imgs]
        for img in imgs:
            if isinstance(img,dict): img=img.get("contentUrl") or img.get("url")
            if isinstance(img,str):
                url=urllib.parse.urljoin(page_url,img)
                if url.startswith(("https://","http://")):
                    result.append({"title":name,"image":url,"url":page_url})
    for script in data.get("jsonld",[]):
        try:
            for item in walk(json.loads(script)):
                add(item.get("name") or data.get("h1") or data.get("title") or "",item.get("image",[]))
        except (ValueError,TypeError,AttributeError): continue
    if not result and (data.get("h1") or data.get("type")=="product"):
        add(data.get("h1") or data.get("title") or "",data.get("og") or [])
    return result

def brand_folder(root, brand):
    return root/"O Boticário"/"QDB" if brand=="QDB" else root/brand

def google_verification(url, title="", text="", challenge_form=False):
    combined = norm(title+" "+text)
    url=urllib.parse.urlsplit(url)
    host=(url.hostname or "").lower()
    return (host.startswith("consent.google.") or "/sorry/" in url.path.lower()
            or challenge_form or any(x in combined for x in (
                "unusual traffic", "trafego incomum", "nao sou um robo",
                "i am not a robot", "verifique se voce e humano", "verify you are human",
                "verify that you're not a robot", "verificacao de seguranca")))

def guest_context(pw, log):
    """Abre sessão sem conta pessoal e valida uma única aba antes de iniciar."""
    options={"headless":False,"slow_mo":150,"locale":"pt-BR","timeout":15000}
    modes=[
        ("Visitante do Chrome",{"channel":"chrome","args":["--guest"]}),
        ("Chrome em perfil temporário isolado",{"channel":"chrome"}),
        ("Chromium em perfil temporário isolado",{}),
    ]
    last_error=None
    for label, settings in modes:
        context=None
        try:
            log("Tentando abrir: "+label)
            context=pw.chromium.launch_persistent_context("",**settings,**options)
            # O modo Visitante às vezes impede Target.createTarget no Windows.
            # Reutiliza a aba inicial, valida que está acessível e não abre outra.
            page=next((p for p in context.pages if not p.is_closed()),None)
            if page is None:
                page=context.new_page()
            page.goto("about:blank",wait_until="domcontentloaded",timeout=10000)
            page.bring_to_front()
            log("Navegador pronto: "+label+" (sem conta pessoal).")
            return context,page
        except Exception as exc:
            last_error=exc
            log(f"{label} indisponível: {exc}")
            if context is not None:
                try: context.close()
                except Exception: pass
    raise RuntimeError(f"Não foi possível iniciar um navegador compatível. Feche o robô, execute INSTALAR_E_ABRIR.bat e tente novamente. Detalhe: {last_error}")

class VisibleBrowser:
    """Navegação real, com Chromium visível e prévia dos arquivos salvos."""
    def __init__(self, context, page, log, stop, pause):
        self.log, self.stop, self.pause = log, stop, pause
        self.context = context
        self.page = page
        self.page.bring_to_front()
        self.results = []
        self.active_brand = None

    def show_brand(self, brand, folder):
        if not brand or brand == self.active_brand:
            return
        self.active_brand = brand
        self.log(f"ABRINDO PASTA DA MARCA: {folder}")
        try:
            open_local(folder)
        except Exception as exc:
            self.log(f"Não foi possível abrir o Explorer: {exc}")
        self.stop.wait(self.pause)

    def show_saved(self, target):
        """Mostra o arquivo recém-gravado selecionado no Explorador do Windows."""
        self.log(f"EXPLORADOR: mostrando {target}")
        try:
            if sys.platform=="win32":
                subprocess.Popen(["explorer.exe", f"/select,{target.resolve()}"])
            else:
                open_local(target.parent)
            self.stop.wait(self.pause)
        except Exception as exc:
            self.log(f"Não foi possível selecionar o arquivo no Explorador: {exc}")

    def google(self, query, images=False):
        self.page.bring_to_front()
        params={"q":query,"hl":"pt-BR"}
        if images: params["tbm"]="isch"
        self.log("GOOGLE "+("IMAGENS" if images else "PESQUISA")+": "+query)
        self.page.goto("https://www.google.com/search?"+urllib.parse.urlencode(params),
                       wait_until="domcontentloaded",timeout=30000)
        self.stop.wait(self.pause)
        if self.stop.is_set(): return False
        if self.verification_pending():
            self.log("ATENÇÃO: Google pediu consentimento ou verificação humana.")
            self.log("Resolva manualmente no navegador aberto. O robô aguarda até 5 minutos, sem enviar novas pesquisas.")
            self.page.bring_to_front()
            deadline=time.monotonic()+300
            while time.monotonic()<deadline and not self.stop.is_set():
                # Mantém o Playwright processando eventos da página enquanto o usuário interage.
                self.page.wait_for_timeout(1000)
                if not self.verification_pending() and self.is_search_page():
                    self.log("Verificação concluída. Continuando a pesquisa.")
                    return True
            if not self.stop.is_set():
                self.log("Tempo de espera esgotado. A busca foi pausada; reinicie quando puder acessar o Google.")
            self.stop.set()
            return False
        return True

    def is_search_page(self):
        current=urllib.parse.urlsplit(self.page.url)
        return (current.hostname or "").startswith("www.google.") and current.path=="/search"

    def verification_pending(self):
        try:
            data=self.page.evaluate("""() => ({
                title: document.title || '',
                text: (document.body?.innerText || '').slice(0, 3500),
                form: !!document.querySelector('form#captcha-form, #recaptcha, iframe[src*="recaptcha/api2/anchor"]')
            })""")
            return google_verification(self.page.url,data.get("title",""),data.get("text",""),data.get("form",False))
        except Exception:
            return google_verification(self.page.url)


    def web_links(self):
        return self.page.locator("a:has(h3)").evaluate_all("""
            els => els.slice(0,15).map(a => ({url:a.href,title:a.querySelector('h3')?.innerText||''}))
        """)

    def product_page(self, product, link, official_only):
        url=link["url"]
        if official_only and not official_domain(product.brand,url): return []
        # URL e texto devem ser relevantes antes de abrir.
        if rank(product,link)<0: return []
        try:
            check_url(url)
            self.log("ABRINDO SITE "+("OFICIAL" if official_domain(product.brand,url) else "DE ORIGEM")+": "+url)
            self.page.goto(url,wait_until="domcontentloaded",timeout=20000)
            if official_only and not official_domain(product.brand,self.page.url): return []
            self.stop.wait(self.pause)
            data=self.page.evaluate("""() => ({
                h1: document.querySelector('h1')?.innerText || '',
                title: document.querySelector('meta[property="og:title"]')?.content || document.title,
                type: document.querySelector('meta[property="og:type"]')?.content || '',
                og: Array.from(document.querySelectorAll('meta[property="og:image"]')).map(e=>e.content),
                jsonld: Array.from(document.querySelectorAll('script[type="application/ld+json"]')).map(e=>e.textContent)
            })""")
            result=extract_product_images(data,self.page.url)
            return [r for r in result if rank(product,r)>=0]
        except Exception as exc:
            self.log(f"Página indisponível: {exc}")
            return []

    def search(self, product):
        domain=DOMAINS[product.brand][0]
        query=f"{product.brand} {product.name} {product.code} site:{domain}"
        if not self.google(query): return []
        links=self.web_links()
        found=[]
        for link in links:
            if self.stop.is_set(): break
            if not official_domain(product.brand,link["url"]): continue
            found.extend(self.product_page(product,link,True))
            if found: break
        self.results=sorted(found,key=lambda r:rank(product,r),reverse=True)
        return self.results

    def fallback(self, product):
        if self.stop.is_set(): return []
        if not self.google(search_query(product),images=True): return []
        entries=self.page.locator('a[href*="imgurl="]').evaluate_all("""
            els=>els.slice(0,60).map(a=>({href:a.href,title:a.innerText||a.querySelector('img')?.alt||a.getAttribute('aria-label')||''}))
        """)
        results=[r for r in extract_google_images(entries) if rank(product,r)>=0]
        # Layouts recentes podem mostrar o link completo somente após clicar na miniatura.
        if not results:
            thumbnails=self.page.locator('img')
            indices=thumbnails.evaluate_all("""els=>els.map((e,i)=>({i,title:e.alt||'',w:e.width,h:e.height})).filter(e=>e.w>=80&&e.h>=70&&e.title).slice(0,60)""")
            promising=[x for x in indices if len(terms(x['title']) & terms(product.name))>=max(1,len(terms(product.name))*0.65)]
            for item in promising[:5]:
                if self.stop.is_set(): break
                try:
                    thumbnail=thumbnails.nth(item["i"])
                    thumbnail.scroll_into_view_if_needed(timeout=3000)
                    thumbnail.click(timeout=3000)
                    self.stop.wait(self.pause)
                    entries=self.page.locator('a[href*="imgurl="]').evaluate_all("""
                        els=>els.slice(0,60).map(a=>({href:a.href,title:a.innerText||a.querySelector('img')?.alt||a.getAttribute('aria-label')||''}))
                    """)
                    results.extend(r for r in extract_google_images(entries) if rank(product,r)>=0)
                    if results: break
                except Exception: continue
        # Se Google Imagens não fornece URL original, use páginas de produto indexadas pelo Google.
        if not results and not self.stop.is_set():
            self.log("Google Imagens não expôs a foto original; buscando páginas de produto no Google.")
            if self.google(search_query(product)):
                for link in self.web_links()[:6]:
                    if self.stop.is_set(): break
                    results.extend(self.product_page(product,link,False))
                    if results: break
        self.results=sorted(results,key=lambda r:rank(product,r),reverse=True)
        return self.results

    def download(self, url, target):
        self.page.bring_to_front()
        result = next((r for r in self.results if r["image"] == url), None)
        if result is not None:
            self.log("IMAGEM SELECIONADA: "+result.get("title",""))
            try:
                check_url(url)
                self.page.goto(url,wait_until="domcontentloaded",timeout=12000)
                self.page.bring_to_front()
            except Exception: pass
        self.log("Observe a imagem selecionada na busca.")
        if self.stop.wait(self.pause):
            raise InterruptedError("Pesquisa interrompida.")
        download_image(url, target)
        # Abre o arquivo local já validado, não uma página externa desconhecida.
        try:
            self.page.goto(target.resolve().as_uri(), wait_until="domcontentloaded", timeout=10000)
            self.page.bring_to_front()
            self.log(f"PRÉVIA DA FOTO SALVA: {target}")
            self.stop.wait(self.pause)
        except Exception as exc:
            self.log(f"Imagem salva; prévia não abriu: {exc}")

def check_url(url):
    import socket, ipaddress
    parts = urllib.parse.urlsplit(url)
    if parts.scheme not in ("https","http") or not parts.hostname or parts.username or parts.password:
        raise ValueError("URL inválida")
    addresses = socket.getaddrinfo(parts.hostname, parts.port or (443 if parts.scheme=="https" else 80))
    if not addresses or any(not ipaddress.ip_address(x[4][0]).is_global for x in addresses):
        raise ValueError("Endereço não público")
    return url

class SafeRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        check_url(newurl)
        return super().redirect_request(req,fp,code,msg,headers,newurl)

def download_image(url, target):
    opener = urllib.request.build_opener(SafeRedirect())
    req = urllib.request.Request(check_url(url), headers={"User-Agent":"Mozilla/5.0 ProductPhotoDownloader/1.0","Accept":"image/*"})
    with opener.open(req, timeout=15) as response:
        declared = response.headers.get("Content-Length")
        if declared and int(declared) > MAX_BYTES: raise ValueError("Imagem muito grande")
        content = response.read(MAX_BYTES+1)
    if len(content)>MAX_BYTES: raise ValueError("Imagem muito grande")
    with Image.open(io.BytesIO(content)) as im:
        if im.width*im.height > Image.MAX_IMAGE_PIXELS: raise ValueError("Imagem muito grande")
        if min(im.size)<240: raise ValueError("Resolução insuficiente")
        im = ImageOps.exif_transpose(im)
        im.thumbnail((2200,2200))
        rgba = im.convert("RGBA")
        white = Image.new("RGB",rgba.size,"white")
        white.paste(rgba,mask=rgba.getchannel("A"))
        tmp = target.with_suffix(".tmp")
        try:
            white.save(tmp,"JPEG",quality=93,optimize=True)
            tmp.replace(target)
        finally:
            tmp.unlink(missing_ok=True)

def valid_existing(path):
    try:
        with Image.open(path) as im:
            im.verify()
        return True
    except Exception:
        return False

def csv_safe(value):
    s = str(value or "")
    return "'" + s if s.startswith(("=","+","-","@","\t","\r")) else s

def run_job(products, root, log, progress, stop, delay=2.5, search=None, download=download_image, on_brand=None, on_saved=None, fallback_search=None):
    if search is None:
        raise ValueError("Configure o navegador de pesquisa.")
    root=Path(root)
    root.mkdir(parents=True,exist_ok=True)
    for brand in BRANDS: brand_folder(root,brand).mkdir(parents=True,exist_ok=True)
    report=root/f"relatorio_{time.strftime('%Y%m%d_%H%M%S')}_{time.time_ns()%1000000:06d}.csv"
    totals={"Baixada":0,"Já existe":0,"Revisar":0,"Erro":0}
    with report.open("w",encoding="utf-8-sig",newline="") as file:
        writer=csv.writer(file,delimiter=";")
        writer.writerow(["Marca","Produto","Código","Aba","Linha","Status","Arquivo","Página de origem","URL da imagem","Observação"])
        for i,p in enumerate(products,1):
            if stop.is_set(): break
            status="Revisar"; saved=source=url=""; note=""
            log(f"[{i}/{len(products)}] {p.brand or 'Sem marca'} | {p.name}")
            if not p.brand:
                note="Informe uma marca reconhecida na planilha."
            else:
                if on_brand: on_brand(p.brand, brand_folder(root,p.brand))
                if stop.is_set(): break
                target=brand_folder(root,p.brand)/filename(p)
                if valid_existing(target):
                    status="Já existe"; saved=str(target)
                    log(f"    Arquivo existente: {target}")
                else:
                    try:
                        log(f"    Pesquisando: {search_query(p)}")
                        candidates=search(p)
                        log(f"    {len(candidates)} resultado(s) compatível(is) após a filtragem.")
                        def attempts():
                            yield from candidates[:6]
                            if fallback_search and not stop.is_set():
                                log("    Sem foto oficial válida; tentando o Google Imagens.")
                                yield from fallback_search(p)[:6]
                        if not candidates and not fallback_search:
                            note="Nenhum resultado com marca e nome suficientemente compatíveis."
                        else:
                            for attempt, result in enumerate(attempts(), 1):
                                if stop.is_set(): break
                                img_url=result.get("image")
                                if not img_url: continue
                                log(f"    Tentativa {attempt}: {result.get('title') or 'Imagem sem título'}")
                                log(f"    URL: {img_url}")
                                try:
                                    log("    Baixando e validando resolução...")
                                    download(img_url,target)
                                    log(f"    SALVO: {target}")
                                    if on_saved: on_saved(target)
                                    status="Baixada"; saved=str(target)
                                    source=result.get("url") or result.get("source") or ""
                                    url=img_url
                                    note="Correspondência textual; confira embalagem/variante antes de publicar."
                                    break
                                except Exception as exc:
                                    note=f"Falha no download: {exc}"
                                    log(f"    {note}")
                            if status!="Baixada" and not stop.is_set():
                                status="Erro" if note else "Revisar"
                                if not note: note="Nenhuma imagem suficientemente compatível."
                    except Exception as exc:
                        status="Erro"; note=f"Pesquisa indisponível: {exc}"
                    if stop.is_set() and status!="Baixada":
                        status="Revisar"; note="Interrompido."
                    if not stop.is_set(): stop.wait(delay)
            totals[status]+=1
            writer.writerow([csv_safe(v) for v in (p.brand,p.name,p.code,p.sheet,p.row,status,saved,source,url,note)])
            file.flush()
            log(f"    {status}" + (f" — {note}" if status in ("Erro","Revisar") else ""))
            progress(i,len(products),totals.copy())
    return report,totals

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FotoBot Visual | Navegador e downloads ao vivo")
        self.geometry("860x650"); self.minsize(640,520)
        self.configure(bg="#f4f6fa")
        self.events=queue.Queue(); self.stop=threading.Event(); self.worker=None
        self.file=tk.StringVar(); self.folder=tk.StringVar(value=str(Path.home()/"Pictures"/"Fotos de Produtos"))
        self.pause=tk.StringVar(value="3"); self.show_folders=tk.BooleanVar(value=True); self.show_files=tk.BooleanVar(value=True); self.all_sheets=tk.BooleanVar(value=False)
        style=ttk.Style(self); style.theme_use("clam")
        style.configure("TFrame",background="#f4f6fa"); style.configure("TLabel",background="#f4f6fa",font=("Segoe UI",10))
        style.configure("Title.TLabel",font=("Segoe UI",24,"bold"),foreground="#172554")
        style.configure("TButton",font=("Segoe UI",10),padding=7)
        frame=ttk.Frame(self,padding=24); frame.pack(fill="both",expand=True)
        ttk.Label(frame,text="FotoBot",style="Title.TLabel").pack(anchor="w")
        ttk.Label(frame,text="Excel → Google e sites oficiais → foto → Explorer").pack(anchor="w",pady=(0,18))
        for title,var,fn in (("1. Escolha a planilha",self.file,self.choose_file),("2. Pasta de destino",self.folder,self.choose_folder)):
            ttk.Label(frame,text=title).pack(anchor="w")
            row=ttk.Frame(frame); row.pack(fill="x",pady=(4,12))
            ttk.Entry(row,textvariable=var).pack(side="left",fill="x",expand=True)
            ttk.Button(row,text="Procurar",command=fn).pack(side="right",padx=(8,0))
        ttk.Label(frame,text="Ordem: Avon • Eudora • Natura • O Boticário (QDB) • O.U.I").pack(anchor="w")
        settings=ttk.Frame(frame); settings.pack(fill="x",pady=(8,0))
        ttk.Label(settings,text="Tempo para observar cada etapa (segundos):").pack(side="left")
        ttk.Combobox(settings,textvariable=self.pause,values=("1","2","3","5","8"),state="readonly",width=4).pack(side="left",padx=8)
        ttk.Checkbutton(frame,text="Abrir o Explorador ao mudar de marca",variable=self.show_folders).pack(anchor="w")
        ttk.Checkbutton(frame,text="Mostrar cada imagem salva no Explorador (pode abrir várias janelas)",variable=self.show_files).pack(anchor="w")
        ttk.Checkbutton(frame,text="Ler todas as abas (remove duplicados exatos)",variable=self.all_sheets).pack(anchor="w")
        actions=ttk.Frame(frame); actions.pack(fill="x",pady=12)
        self.start_btn=ttk.Button(actions,text="Iniciar pesquisa",command=self.start); self.start_btn.pack(side="left")
        self.stop_btn=ttk.Button(actions,text="Pausar / parar",command=self.stop.set,state="disabled"); self.stop_btn.pack(side="left",padx=8)
        ttk.Button(actions,text="Abrir pasta",command=self.open_folder).pack(side="right")
        self.bar=ttk.Progressbar(frame,mode="determinate"); self.bar.pack(fill="x")
        self.stats=ttk.Label(frame,text="Aguardando planilha."); self.stats.pack(anchor="w",pady=8)
        log_frame=ttk.Frame(frame); log_frame.pack(fill="both",expand=True)
        self.log=tk.Text(log_frame,wrap="word",height=13,font=("Consolas",10),bg="#ffffff",fg="#172554",relief="flat",padx=10,pady=10,state="disabled")
        scroll=ttk.Scrollbar(log_frame,orient="vertical",command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right",fill="y"); self.log.pack(side="left",fill="both",expand=True)
        self.protocol("WM_DELETE_WINDOW",self.close)
        self.after(100,self.poll)
    def choose_file(self):
        p=filedialog.askopenfilename(filetypes=[("Planilhas","*.xlsx *.xlsm *.csv"),("Todos","*.*")])
        if p: self.file.set(p)
    def choose_folder(self):
        p=filedialog.askdirectory()
        if p: self.folder.set(p)
    def open_folder(self):
        import os, sys, subprocess
        p=Path(self.folder.get())
        if not p.is_dir(): messagebox.showinfo("Pasta","A pasta ainda não existe."); return
        if sys.platform=="win32": os.startfile(p)
        elif sys.platform=="darwin": subprocess.Popen(["open",str(p)])
        else: subprocess.Popen(["xdg-open",str(p)])
    def append(self,s):
        self.log.configure(state="normal"); self.log.insert("end",s+"\n"); self.log.see("end"); self.log.configure(state="disabled")
    def start(self):
        if not self.file.get().strip() or not Path(self.file.get()).is_file() or not self.folder.get().strip():
            messagebox.showerror("Atenção","Selecione uma planilha válida e a pasta de destino."); return
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            messagebox.showerror("Dependência","Execute INSTALAR_E_ABRIR.bat para instalar o Playwright e o Chromium."); return
        self.stop.clear(); self.bar["value"]=0
        self.start_btn["state"]="disabled"; self.stop_btn["state"]="normal"
        path=self.file.get(); folder=self.folder.get()
        self.worker=threading.Thread(target=self.work,args=(path,folder,int(self.pause.get()),self.show_folders.get(),self.show_files.get(),self.all_sheets.get()),daemon=True); self.worker.start()
    def work(self,path,folder,pause,show_folders,show_files,all_sheets):
        try:
            from playwright.sync_api import sync_playwright
            log=lambda s:self.events.put(("log",s))
            log(f"ABRINDO PLANILHA: {path}")
            try:
                open_local(path)
            except Exception as exc:
                log(f"Não foi possível abrir o aplicativo da planilha: {exc}")
            self.stop.wait(pause)
            products,warnings=load_products(path,all_sheets=all_sheets)
            for w in warnings: log(w)
            log(f"PLANILHA LIDA: {len(products)} produtos encontrados.")
            if self.stop.is_set():
                self.events.put(("done","Não iniciado",{},True)); return
            log("INICIANDO GOOGLE CHROME EM MODO VISITANTE...")
            with sync_playwright() as pw:
                context,page=guest_context(pw,log)
                try:
                    visual=VisibleBrowser(context,page,log,self.stop,pause)
                    report,totals=run_job(products,folder,log,
                        lambda i,n,t:self.events.put(("progress",i,n,t)),self.stop,
                        delay=1,search=visual.search,download=visual.download,
                        on_brand=visual.show_brand if show_folders else None,
                        on_saved=visual.show_saved if show_files else None, fallback_search=visual.fallback)
                    if show_folders:
                        try: open_local(folder)
                        except Exception: pass
                    log("Finalizando. O relatório e as imagens ficam na pasta de destino.")
                    self.stop.wait(pause)
                finally:
                    context.close()
            self.events.put(("done",str(report),totals,self.stop.is_set()))
        except Exception as exc:
            self.events.put(("error",str(exc)))
    def poll(self):
        try:
            while True:
                event=self.events.get_nowait()
                kind,*args=event
                if kind=="log": self.append(args[0])
                elif kind=="progress":
                    i,n,t=args; self.bar["maximum"]=n; self.bar["value"]=i
                    self.stats.configure(text=f"{i}/{n} | Baixadas: {t['Baixada']} | Existentes: {t['Já existe']} | Revisar: {t['Revisar']} | Erros: {t['Erro']}")
                elif kind in ("done","error"):
                    self.start_btn["state"]="normal"; self.stop_btn["state"]="disabled"
                    if kind=="error": self.append("ERRO: "+args[0]); messagebox.showerror("Erro",args[0])
                    else:
                        report,totals,stopped=args
                        self.append(("Interrompido." if stopped else "Concluído.")+" Relatório: "+report)
                        messagebox.showinfo("Resultado",("Interrompido" if stopped else "Concluído")+"\n"+ "\n".join(f"{k}: {v}" for k,v in totals.items())+"\n\nRelatório salvo na pasta de destino.")
        except queue.Empty: pass
        self.after(100,self.poll)
    def close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno("Pesquisa em andamento","Deseja parar e fechar? As fotos já salvas serão mantidas."): return
            self.stop.set()
            self.append("Aguardando a operação atual finalizar...")
            self.after(200,self.wait_close)
        else: self.destroy()
    def wait_close(self):
        if self.worker and self.worker.is_alive(): self.after(200,self.wait_close)
        else: self.destroy()

if __name__=="__main__": App().mainloop()
