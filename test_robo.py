import tempfile
import threading
import unittest
from pathlib import Path
from PIL import Image
from openpyxl import Workbook
from robo import *

class TestRobo(unittest.TestCase):
    def test_planilha(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"p.xlsx"; w=Workbook();s=w.active;s.title="Produtos"
            s.append(["Estoque"]);s.append(["Marca","Produto","Código"])
            s.append(["Natura","Tododia 400 ml",7]);s.append(["Avon","Far Away 50 ml",8])
            s.append(["Eudora","Instance 400 ml",9]);s.append(["O Boticário (O.U.I)","Scapin 245 75 ml",10])
            s.append(["O Boticário","Malbec 100 ml",11]);s.append(["QDB","Batom cor 90",13]);s.append(["Outra","Creme desconhecido",12])
            w.create_sheet("Sem cabeçalho").append(["Observação"])
            w.save(p)
            products,warnings=load_products(p)
            self.assertEqual([x.brand for x in products],BRANDS+[None]);self.assertEqual(len(warnings),1)
            self.assertEqual(products[0].code,"8")
    def test_csv(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"e.csv";p.write_text("Marca;Nome do produto\nNatura;Sabonete Tododia\nAvon;Far Away\n",encoding="utf-8")
            self.assertEqual([x.brand for x in load_products(p)[0]],["Avon","Natura"])
    def test_rank(self):
        p=Product("Malbec Colônia 100 ml","O Boticário","","A",2)
        self.assertGreater(rank(p,{"title":"O Boticário Malbec Colônia 100 ml","url":"https://www.boticario.com.br/produto"}),0)
        self.assertLess(rank(p,{"title":"O Boticário Malbec Colônia 50 ml","url":"https://www.boticario.com.br/produto"}),0)
        self.assertLess(rank(p,{"title":"Avon Malbec Colônia 100 ml","url":"https://example.com"}),0)
    def test_job(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d); p=Product("Far Away 50 ml","Avon","","Produtos",2)
            u=Product("Sem marca",None,"","Produtos",3)
            def search(_): return [{"image":"https://example.com/image.jpg","url":"https://example.com/product"}]
            def download(_,target): Image.new("RGB",(300,300),"white").save(target)
            args=([p,u],root,lambda x:None,lambda *x:None,threading.Event())
            r,t=run_job(*args,delay=0,search=search,download=download)
            self.assertEqual(t["Baixada"],1);self.assertEqual(t["Revisar"],1)
            self.assertTrue(r.is_file()); self.assertTrue((root/"Avon"/filename(p)).exists())
            r,t=run_job(*args,delay=0,search=search,download=download)
            self.assertEqual(t["Já existe"],1)
    def test_google_metadata(self):
        query=urllib.parse.urlencode({"imgurl":"https://example.com/a.jpg","imgrefurl":"https://example.com/p"})
        r=extract_google_images([{"href":"/imgres?"+query,"title":"Avon Far Away"},{"href":"invalid"}])
        self.assertEqual(len(r),1)
        self.assertEqual(r[0]["image"],"https://example.com/a.jpg")
    def test_official_product_data(self):
        data={"jsonld":[json.dumps({"@graph":[{"@type":"Product","name":"Base Niina Secrets cor 25","image":["https://cdn.example.com/foto.jpg"]}]})]}
        r=extract_product_images(data,"https://www.eudora.com.br/base")
        self.assertEqual(r[0]["image"],"https://cdn.example.com/foto.jpg")
        p=Product("Base Niina Secrets cor 25","Eudora","","Produtos",2)
        self.assertGreater(rank(p,r[0]),0)
        self.assertLess(rank(p,dict(r[0],title="Base Niina Secrets cor 10")),0)
    def test_qdb_folder(self):
        root=Path("fotos")
        self.assertEqual(brand_folder(root,"QDB"),root/"O Boticário"/"QDB")
        self.assertEqual(brand_of("QDB"),"QDB")
    def test_fallback_after_failed_official_photo(self):
        with tempfile.TemporaryDirectory() as d:
            p=Product("Far Away 50 ml","Avon","","A",2)
            calls=[]
            def download(url,target):
                if "official" in url: raise ValueError("indisponível")
                Image.new("RGB",(300,300),"white").save(target)
            def fallback(_):
                calls.append(True)
                return [{"image":"https://example.com/fallback.jpg"}]
            _, totals=run_job([p],Path(d),lambda x:None,lambda *x:None,threading.Event(),delay=0,
                 search=lambda _: [{"image":"https://example.com/official.jpg"}],download=download,fallback_search=fallback)
            self.assertEqual(totals["Baixada"],1)
            self.assertEqual(calls,[True])
    def test_header_branded_and_dedup(self):
        with tempfile.TemporaryDirectory() as d:
            path=Path(d)/"p.xlsx"; w=Workbook(); w.active.title="Página1"
            for s in [w.active,w.create_sheet("Avon")]:
                s.append(["MARCA","Quant.",None,"Produtos AVON"])
                s.append(["Avon",1,None,"Pur Blanca 75ml"])
            w.save(path)
            products,warnings=load_products(path)
            self.assertEqual(len(products),1)
            self.assertTrue(warnings)
    def test_visible_callbacks(self):
        with tempfile.TemporaryDirectory() as d:
            p=Product("Far Away 50 ml","Avon","","A",2)
            brand_seen=[]; file_seen=[]
            def download(_,target): Image.new("RGB",(300,300),"white").save(target)
            _, totals=run_job([p],Path(d),lambda x:None,lambda *x:None,threading.Event(),delay=0,
              search=lambda _: [{"image":"https://example.com/a.jpg","title":"Avon Far Away"}],download=download,
              on_brand=lambda b,f:brand_seen.append((b,f)),on_saved=file_seen.append)
            self.assertEqual(totals["Baixada"],1)
            self.assertEqual(brand_seen[0][0],"Avon")
            self.assertTrue(file_seen[0].is_file())
    def test_google_verification(self):
        self.assertTrue(google_verification("https://www.google.com/sorry/index"))
        self.assertTrue(google_verification("https://consent.google.com/m"))
        self.assertTrue(google_verification("https://www.google.com/search",text="Tráfego incomum"))
        self.assertTrue(google_verification("https://www.google.com/search",challenge_form=True))
        self.assertFalse(google_verification("https://www.google.com/search?q=Avon","Avon - Google Search"))
    def test_guest_context_options(self):
        class Page:
            def is_closed(self): return False
            def goto(self,url,**kwargs): self.url=url
            def bring_to_front(self): pass
        class Context:
            def __init__(self): self.pages=[Page()]
            def new_page(self): raise AssertionError("Não deve abrir segunda aba")
            def close(self): pass
        class Chromium:
            def __init__(self): self.calls=[]
            def launch_persistent_context(self,*args,**kwargs):
                self.calls.append((args,kwargs))
                return Context()
        class PW:
            chromium=Chromium()
        ctx,page=guest_context(PW(),lambda _:None)
        self.assertIs(page,ctx.pages[0])
        self.assertEqual(page.url,"about:blank")
        args,kwargs=PW.chromium.calls[0]
        self.assertEqual(args,("",))
        self.assertEqual(kwargs["channel"],"chrome")
        self.assertIn("--guest",kwargs["args"])
        self.assertFalse(kwargs["headless"])
        visual=VisibleBrowser(ctx,page,lambda _:None,threading.Event(),0)
        self.assertIs(visual.page,page)
    def test_guest_target_error_fallback(self):
        class Page:
            def is_closed(self): return False
            def goto(self,url,**kwargs): pass
            def bring_to_front(self): pass
        class BrokenContext:
            pages=[]
            closed=False
            def new_page(self):
                raise RuntimeError("Protocol error (Target.createTarget): Failed to open a new tab")
            def close(self): self.closed=True
        class GoodContext:
            pages=[Page()]
        class Chromium:
            def __init__(self): self.calls=[]; self.broken=BrokenContext()
            def launch_persistent_context(self,*args,**kwargs):
                self.calls.append(kwargs)
                return self.broken if "args" in kwargs else GoodContext()
        class PW:
            chromium=Chromium()
        ctx,page=guest_context(PW(),lambda _:None)
        self.assertTrue(PW.chromium.broken.closed)
        self.assertEqual(len(PW.chromium.calls),2)
        self.assertEqual(PW.chromium.calls[1]["channel"],"chrome")
        self.assertNotIn("args",PW.chromium.calls[1])
        self.assertIs(page,ctx.pages[0])
    def test_sheets(self):
        rows=[["Produto"],["Malbec 100 ml"]]
        self.assertEqual(list(parse_rows(rows,"O Boticário"))[0].brand,"O Boticário")
if __name__=="__main__":unittest.main()
