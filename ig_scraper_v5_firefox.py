"""
ig_scraper_v5_firefox.py  —  Selenium + Firefox  —  Arch Linux
======================================================================
v5 — Correcoes e novas metricas:
  - Classificacao correta: Imagem / Reel (video curto) / Video / Carrossel
  - Deteccao por media_type + is_video + typename + product_type
  - Novas metricas: media de likes, media de comentarios, taxa de engajamento
    por tipo, melhor dia da semana, frequencia de postagem, top hashtags,
    alcance estimado e mais.

INSTALACAO:
    sudo pacman -S geckodriver
    pip install selenium openpyxl

USO:
    python ig_scraper_v5_firefox.py
"""

TARGET_USERNAME = "incra.oficial"
IG_USERNAME     = ""
IG_PASSWORD     = ""
OUTPUT_FILE     = "incra_insights.xlsx"
MAX_POSTS       = 50
HEADLESS        = False

import time, random, json, re, sys
from datetime import datetime
from collections import Counter

try:
    from selenium import webdriver
    from selenium.webdriver.firefox.options import Options as FirefoxOptions
    from selenium.webdriver.firefox.service import Service as FirefoxService
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.common.keys import Keys
except ImportError:
    print("[ERRO] Execute: pip install selenium openpyxl"); sys.exit(1)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

C_DARK="1A237E"; C_ACC="3949AB"; C_LIGHT="E8EAF6"; C_ALT="F5F5FF"
C_WHT="FFFFFF";  C_TXT="FFFFFF"; C_GRN="1B5E20";   C_GL="E8F5E9"
C_ORG="E65100";  C_PRP="4A148C"; C_PL="F3E5F5";    C_TEAL="004D40"
C_TL="E0F2F1";   C_RED="B71C1C"; C_RL="FCE4EC"
thin=Side(style="thin",color="BDBDBD"); BRD=Border(left=thin,right=thin,top=thin,bottom=thin)
med=Side(style="medium",color="FFFFFF"); WBRD=Border(left=med,right=med,top=med,bottom=med)

def hdr(ws,ref,txt,bg=C_ACC):
    c=ws[ref]; c.value=txt; c.font=Font(bold=True,color=C_TXT,name="Arial",size=11)
    c.fill=PatternFill("solid",fgColor=bg)
    c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=WBRD

def val(ws,ref,v,bg=C_WHT,bold=False,fmt=None,align="left"):
    c=ws[ref]; c.value=v; c.font=Font(name="Arial",size=10,bold=bold)
    c.fill=PatternFill("solid",fgColor=bg)
    c.alignment=Alignment(horizontal=align,vertical="center",wrap_text=True)
    c.border=BRD
    if fmt: c.number_format=fmt

def titulo(ws,row,c1,c2,txt,bg=C_ACC):
    ws.merge_cells(start_row=row,start_column=c1,end_row=row,end_column=c2)
    c=ws.cell(row=row,column=c1); c.value=txt
    c.font=Font(bold=True,color=C_TXT,name="Arial",size=12)
    c.fill=PatternFill("solid",fgColor=bg)
    c.alignment=Alignment(horizontal="center",vertical="center"); ws.row_dimensions[row].height=22

def banner(ws,merge,txt,bg=C_DARK,sz=14):
    ws.merge_cells(merge); cell=merge.split(":")[0]; c=ws[cell]; c.value=txt
    c.font=Font(bold=True,color=C_TXT,name="Arial",size=sz)
    c.fill=PatternFill("solid",fgColor=bg)
    c.alignment=Alignment(horizontal="left",vertical="center")
    ws.row_dimensions[int("".join(filter(str.isdigit,cell)))].height=36

def pausa(a=2.0,b=3.0):
    time.sleep(a + random.uniform(0,b))

# ── CLASSIFICACAO DE TIPO ─────────────────────────────────────
def classificar_tipo(src_trecho="", media_type=None, typename="", product_type="", is_video=None):
    """
    Logica de classificacao:
      media_type 1  = Imagem estatica
      media_type 2  = Video (pode ser Reel se product_type=='clips')
      media_type 8  = Carrossel (album com imagens e/ou videos)
      product_type 'clips' = Reel (video curto vertical)
    """
    # Prioridade 1: product_type explicito
    if product_type:
        pt = product_type.lower()
        if pt in ("clips","reel","reels"): return "Reel"
        if pt == "carousel_container":     return "Carrossel"
        if pt in ("feed","igtv"):          return "Video" if (is_video or media_type==2) else "Imagem"

    # Prioridade 2: media_type numerico
    if media_type is not None:
        if media_type == 8: return "Carrossel"
        if media_type == 2:
            # Distingue Reel de Video normal pelo product_type ou sinais no src
            if "clips" in src_trecho.lower() or '"product_type":"clips"' in src_trecho:
                return "Reel"
            return "Video"
        if media_type == 1: return "Imagem"

    # Prioridade 3: __typename GraphQL
    if typename == "GraphSidecar":  return "Carrossel"
    if typename == "GraphVideo":
        if "clips" in src_trecho.lower(): return "Reel"
        return "Video"
    if typename == "GraphImage":    return "Imagem"

    # Prioridade 4: sinais no HTML
    if '"GraphSidecar"' in src_trecho or '"media_type":8' in src_trecho: return "Carrossel"
    if '"product_type":"clips"' in src_trecho or '"is_clips":true' in src_trecho: return "Reel"
    if '"is_video":true' in src_trecho or '"media_type":2' in src_trecho: return "Video"

    return "Imagem"

# ── DRIVER ────────────────────────────────────────────────────
def criar_driver(headless=False):
    import shutil
    if not shutil.which("geckodriver"):
        print("[ERRO] geckodriver nao encontrado.\nInstale: sudo pacman -S geckodriver"); sys.exit(1)
    opts = FirefoxOptions()
    if headless: opts.add_argument("--headless")
    opts.set_preference("general.useragent.override",
        "Mozilla/5.0 (X11; Linux x86_64; rv:124.0) Gecko/20100101 Firefox/124.0")
    opts.set_preference("dom.webdriver.enabled", False)
    opts.set_preference("useAutomationExtension", False)
    service = FirefoxService(log_output="/dev/null")
    driver  = webdriver.Firefox(options=opts, service=service)
    driver.set_window_size(1280, 900)
    driver.set_script_timeout(25)
    driver.set_page_load_timeout(30)
    print("[+] Firefox iniciado")
    return driver

# ── LOGIN ─────────────────────────────────────────────────────
def fazer_login(driver, username, password):
    if not username or not password:
        print("[*] Sem credenciais — faca login manual e pressione ENTER..."); input(); return True
    print(f"[*] Login como @{username}...")
    driver.get("https://www.instagram.com/accounts/login/"); pausa(4,2)
    for xpath in ["//button[contains(text(),'Allow all')]","//button[contains(text(),'Aceitar')]","//button[contains(text(),'Accept All')]"]:
        try: WebDriverWait(driver,4).until(EC.element_to_be_clickable((By.XPATH,xpath))).click(); pausa(1,1); break
        except: pass
    campo_user=None
    for sel in [(By.XPATH,"//input[@name='username']"),(By.CSS_SELECTOR,"input[name='username']"),
                (By.XPATH,"//input[@autocomplete='username']"),(By.XPATH,"//input[@type='text']")]:
        try: campo_user=WebDriverWait(driver,6).until(EC.element_to_be_clickable(sel)); break
        except: pass
    if not campo_user:
        print("    [!] Faca login manualmente e pressione ENTER..."); input(); return True
    campo_user.click(); campo_user.clear()
    for ch in username: campo_user.send_keys(ch); time.sleep(random.uniform(0.07,0.16))
    pausa(0.7,0.4)
    campo_pass=None
    for sel in [(By.XPATH,"//input[@name='password']"),(By.CSS_SELECTOR,"input[type='password']")]:
        try: campo_pass=WebDriverWait(driver,5).until(EC.element_to_be_clickable(sel)); break
        except: pass
    if not campo_pass:
        print("    [!] Campo senha nao encontrado. Login manual..."); input(); return True
    campo_pass.click()
    for ch in password: campo_pass.send_keys(ch); time.sleep(random.uniform(0.07,0.16))
    pausa(0.7,0.4); campo_pass.send_keys(Keys.RETURN); pausa(5,3)
    if "login" not in driver.current_url:
        print("    [+] Login OK!")
        for xpath in ["//button[contains(text(),'Not Now')]","//button[contains(text(),'Agora nao')]"]:
            for _ in range(2):
                try: WebDriverWait(driver,3).until(EC.element_to_be_clickable((By.XPATH,xpath))).click(); pausa(1,0.5)
                except: break
        return True
    elif "challenge" in driver.current_url:
        print("    [!] Verificacao de seguranca. Complete e pressione ENTER..."); input(); return True
    else:
        print("    [!] Login falhou. Faca manualmente e pressione ENTER..."); input(); return True

# ── PERFIL ────────────────────────────────────────────────────
def coletar_perfil(driver, username):
    print(f"[*] Acessando @{username}...")
    driver.get(f"https://www.instagram.com/{username}/"); pausa(5,3)
    print("    [*] API v1...")
    try:
        result=driver.execute_async_script("""
            var cb=arguments[arguments.length-1]; var u=arguments[0];
            var csrf=(document.cookie.match(/csrftoken=([^;]+)/)||[])[1]||'';
            fetch('https://www.instagram.com/api/v1/users/web_profile_info/?username='+u,{
                headers:{'X-IG-App-ID':'936619743392459','X-Requested-With':'XMLHttpRequest','X-CSRFToken':csrf},
                credentials:'include'
            }).then(function(r){return r.json();}).then(function(d){cb(d);}).catch(function(e){cb({error:String(e)});});
        """, username)
        if result and not result.get("error") and result.get("data",{}).get("user"):
            info=_parse_v1(result["data"]["user"],username)
            print(f"    [+] API OK — seguidores: {info['seguidores']:,}"); return info
        print(f"    [-] API: {str(result)[:100]}")
    except Exception as e: print(f"    [-] {e}")
    print("    [*] Fallback page_source...")
    return _parse_page_source(driver,username)

def _parse_v1(u,username):
    return {"username":u.get("username",username),"nome":u.get("full_name",""),
            "bio":u.get("biography",""),
            "seguidores":u.get("edge_followed_by",{}).get("count",0),
            "seguindo":u.get("edge_follow",{}).get("count",0),
            "total_posts":u.get("edge_owner_to_timeline_media",{}).get("count",0),
            "verificado":u.get("is_verified",False),"privado":u.get("is_private",False),
            "categoria":u.get("category_name") or u.get("business_category_name") or "N/A",
            "url_externa":u.get("external_url") or "N/A",
            "user_id":str(u.get("id","") or u.get("pk","")),
            "data_coleta":datetime.now().strftime("%d/%m/%Y %H:%M"),
            "_raw_media":u.get("edge_owner_to_timeline_media",{})}

def _parse_page_source(driver,username):
    src=driver.page_source
    def ex(pat,d=""): m=re.search(pat,src); return m.group(1) if m else d
    raw={}
    try:
        idx=src.find('"edge_owner_to_timeline_media":{')
        if idx!=-1:
            t=src[idx+len('"edge_owner_to_timeline_media":'):]; depth=0; end=0
            for i,ch in enumerate(t):
                if ch=='{': depth+=1
                elif ch=='}':
                    depth-=1
                    if depth==0: end=i+1; break
            raw=json.loads(t[:end])
    except: pass
    bio_m=re.search(r'"biography":"((?:[^"\\]|\\.)*)"',src)
    bio=bio_m.group(1).replace("\\n"," ") if bio_m else ""
    seg=int(ex(r'"edge_followed_by":\{"count":(\d+)\}',"0"))
    print(f"    [+] page_source: seg={seg}")
    return {"username":username,"nome":ex(r'"full_name":"([^"]+)"',username),
            "bio":bio,"seguidores":seg,
            "seguindo":int(ex(r'"edge_follow":\{"count":(\d+)\}',"0")),
            "total_posts":int(ex(r'"edge_owner_to_timeline_media":\{"count":(\d+)',"0")),
            "verificado":'"is_verified":true' in src,"privado":'"is_private":true' in src,
            "categoria":"N/A","url_externa":ex(r'"external_url":"([^"]+)"',"N/A"),
            "user_id":ex(r'"id":"(\d{7,})"',""),
            "data_coleta":datetime.now().strftime("%d/%m/%Y %H:%M"),"_raw_media":raw}

# ── POSTS ─────────────────────────────────────────────────────
def _shortcode_para_id(sc):
    alph="ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_"
    n=0
    for ch in sc: n=n*64+alph.index(ch)
    return str(n)

def coletar_posts(driver,info,max_posts=50):
    posts=[]; username=info["username"]; user_id=info.get("user_id","")
    print(f"[*] Coletando posts de @{username}...")
    for edge in info.get("_raw_media",{}).get("edges",[]):
        p=_parse_post_node(edge.get("node",{}))
        if p: posts.append(p)
    print(f"    Posts carga inicial: {len(posts)}")
    cursor=None; pi=info.get("_raw_media",{}).get("page_info",{})
    if pi.get("has_next_page"): cursor=pi.get("end_cursor")
    if user_id and cursor and (max_posts is None or len(posts)<max_posts):
        posts=_paginar_graphql(driver,user_id,username,posts,cursor,max_posts)
    if len(posts)==0:
        print("    [*] Fallback: scroll + DOM de cada post...")
        posts=_coletar_via_scroll_dom(driver,username,max_posts)
    if max_posts: posts=posts[:max_posts]
    print(f"[+] Total: {len(posts)} posts")
    return posts

def _paginar_graphql(driver,user_id,username,posts,cursor,max_posts):
    falhas=0; print("    [*] Paginando via GraphQL...")
    while True:
        if max_posts and len(posts)>=max_posts: break
        if falhas>=3: print("    [!] 3 falhas. Parando."); break
        pausa(4,3)
        variables=json.dumps({"id":user_id,"first":12,"after":cursor})
        qh="e769aa130647d2354c40ea6a439bfc08"
        try:
            result=driver.execute_async_script("""
                var cb=arguments[arguments.length-1]; var vars=arguments[0]; var qh=arguments[1];
                var csrf=(document.cookie.match(/csrftoken=([^;]+)/)||[])[1]||'';
                fetch('/graphql/query/?query_hash='+qh+'&variables='+encodeURIComponent(vars),{
                    headers:{'X-IG-App-ID':'936619743392459','X-Requested-With':'XMLHttpRequest','X-CSRFToken':csrf},
                    credentials:'include'
                }).then(function(r){return r.json();}).then(function(d){cb(d);}).catch(function(e){cb({error:String(e)});});
            """,variables,qh)
            if not result or result.get("error"): print(f"    [-] {result}"); falhas+=1; pausa(5,3); continue
            media=result.get("data",{}).get("user",{}).get("edge_owner_to_timeline_media",{})
            if not media: falhas+=1; continue
            falhas=0; novos=0
            for edge in media.get("edges",[]):
                p=_parse_post_node(edge.get("node",{}))
                if p: posts.append(p); novos+=1
                if max_posts and len(posts)>=max_posts: break
            npi=media.get("page_info",{})
            print(f"    +{novos} posts (total:{len(posts)})")
            if not npi.get("has_next_page"): break
            cursor=npi.get("end_cursor")
        except Exception as e:
            print(f"    [-] {e}"); falhas+=1; pausa(6,4)
    return posts

def _coletar_via_scroll_dom(driver,username,max_posts=50):
    if username not in driver.current_url:
        driver.get(f"https://www.instagram.com/{username}/"); pausa(4,2)
    shortcodes=[]; vistos=set()
    max_scrolls=max((max_posts or 50)//9+4,8)
    print(f"    Scroll ({max_scrolls} passagens)...")
    for _ in range(max_scrolls):
        for el in driver.find_elements(By.XPATH,"//a[contains(@href,'/p/')]"):
            href=el.get_attribute("href") or ""
            m=re.search(r'/p/([A-Za-z0-9_-]+)/',href)
            if m and m.group(1) not in vistos:
                vistos.add(m.group(1)); shortcodes.append(m.group(1))
        if max_posts and len(shortcodes)>=max_posts: break
        driver.execute_script("window.scrollBy(0,800);"); pausa(1.5,1.5)
    limite=min(len(shortcodes),max_posts or len(shortcodes))
    print(f"    {len(shortcodes)} shortcodes. Visitando {limite} paginas...")
    posts=[]
    for i,sc in enumerate(shortcodes[:limite]):
        p=_enriquecer_via_dom(driver,sc)
        posts.append(p)
        if (i+1)%5==0:
            print(f"    {i+1}/{limite}  curtidas={posts[-1]['curtidas']}  tipo={posts[-1]['tipo']}")
            pausa(1.5,1.5)
    return posts

def _enriquecer_via_dom(driver, shortcode):
    """Visita a pagina do post e extrai todos os dados + tipo correto."""
    base={"shortcode":shortcode,"data":"N/A","tipo":"Imagem","curtidas":0,
          "comentarios":0,"visualizacoes":0,"legenda":"","hashtags":"","mencoes":"",
          "url":f"https://www.instagram.com/p/{shortcode}/","engagement":0,
          "salvamentos":0,"alcance_estimado":0}
    try:
        driver.get(f"https://www.instagram.com/p/{shortcode}/"); pausa(2.5,1.5)
        src=driver.page_source

        # ── Tipo (logica completa) ──
        mt_m=re.search(r'"media_type":(\d+)',src)
        mt=int(mt_m.group(1)) if mt_m else None
        tn_m=re.search(r'"__typename":"(Graph\w+)"',src)
        tn=tn_m.group(1) if tn_m else ""
        pt_m=re.search(r'"product_type":"([^"]+)"',src)
        pt=pt_m.group(1) if pt_m else ""
        is_vid='"is_video":true' in src
        base["tipo"]=classificar_tipo(src_trecho=src,media_type=mt,typename=tn,product_type=pt,is_video=is_vid)

        # ── Curtidas ──
        for pat in [r'"like_count":(\d+)',r'"edge_media_preview_like":\{"count":(\d+)\}',r'"edge_liked_by":\{"count":(\d+)\}']:
            m=re.search(pat,src)
            if m: base["curtidas"]=int(m.group(1)); break

        # ── Comentarios ──
        for pat in [r'"comment_count":(\d+)',r'"edge_media_to_comment":\{"count":(\d+)\}']:
            m=re.search(pat,src)
            if m: base["comentarios"]=int(m.group(1)); break

        # ── Visualizacoes (videos/reels) ──
        for pat in [r'"video_view_count":(\d+)',r'"view_count":(\d+)',r'"play_count":(\d+)']:
            m=re.search(pat,src)
            if m: base["visualizacoes"]=int(m.group(1)); break

        # ── Salvamentos (quando disponivel) ──
        m=re.search(r'"saved_count":(\d+)',src)
        if m: base["salvamentos"]=int(m.group(1))

        # ── Data ──
        for pat in [r'"taken_at_timestamp":(\d+)',r'"taken_at":(\d+)']:
            m=re.search(pat,src)
            if m:
                ts=int(m.group(1)); base["data"]=datetime.fromtimestamp(ts).strftime("%d/%m/%Y")
                base["dia_semana"]=datetime.fromtimestamp(ts).strftime("%A")
                base["hora"]=datetime.fromtimestamp(ts).strftime("%H")
                break

        # ── Legenda ──
        for pat in [
            r'"edge_media_to_caption":\{"edges":\[\{"node":\{"text":"((?:[^"\\\\]|\\\\.)*)"\}\}\]',
            r'"caption":\{"text":"((?:[^"\\\\]|\\\\.)*)"',
        ]:
            m=re.search(pat,src)
            if m:
                leg=m.group(1).replace("\\n"," ").replace('\\"','"')
                base["legenda"]=leg[:300]
                base["hashtags"]=" ".join(re.findall(r"#\w+",leg))
                base["mencoes"]=" ".join(re.findall(r"@\w+",leg))
                base["num_hashtags"]=len(re.findall(r"#\w+",leg))
                break

        base["engagement"]=base["curtidas"]+base["comentarios"]
    except Exception as e:
        pass
    return base

def _parse_post_node(node):
    if not node: return None
    try:
        tp=node.get("__typename","GraphImage"); pt=node.get("product_type","")
        tipo=classificar_tipo(typename=tp,product_type=pt,
                               is_video=node.get("is_video",False),
                               media_type=node.get("media_type",None))
        edges=node.get("edge_media_to_caption",{}).get("edges",[])
        leg=edges[0]["node"]["text"] if edges else ""
        cur=node.get("edge_media_preview_like",{}).get("count") or node.get("edge_liked_by",{}).get("count",0)
        com=node.get("edge_media_to_comment",{}).get("count",0)
        vis=node.get("video_view_count",0) or 0
        ts=node.get("taken_at_timestamp",0)
        dp=datetime.fromtimestamp(ts).strftime("%d/%m/%Y") if ts else "N/A"
        dia=datetime.fromtimestamp(ts).strftime("%A") if ts else ""
        hora=datetime.fromtimestamp(ts).strftime("%H") if ts else ""
        sc=node.get("shortcode","")
        return {"shortcode":sc,"data":dp,"tipo":tipo,"curtidas":cur,"comentarios":com,
                "visualizacoes":vis,"legenda":leg[:300].replace("\n"," "),
                "hashtags":" ".join(re.findall(r"#\w+",leg)),
                "mencoes":" ".join(re.findall(r"@\w+",leg)),
                "num_hashtags":len(re.findall(r"#\w+",leg)),
                "dia_semana":dia,"hora":hora,"salvamentos":0,
                "url":f"https://www.instagram.com/p/{sc}/","engagement":cur+com}
    except: return None

# ── METRICAS ──────────────────────────────────────────────────
DIAS_PT={"Monday":"Segunda","Tuesday":"Terca","Wednesday":"Quarta",
          "Thursday":"Quinta","Friday":"Sexta","Saturday":"Sabado","Sunday":"Domingo"}

def calcular_metricas(posts, info):
    if not posts: return {}
    n=len(posts)
    seg=info["seguidores"] or 1
    curtidas=[p["curtidas"] for p in posts]
    coments=[p["comentarios"] for p in posts]
    eng=[p["engagement"] for p in posts]
    views=[p["visualizacoes"] for p in posts if p["visualizacoes"]>0]

    # por tipo
    tipos=Counter(p["tipo"] for p in posts)
    eng_tipo={tp:[] for tp in ["Imagem","Reel","Video","Carrossel"]}
    for p in posts:
        if p["tipo"] in eng_tipo: eng_tipo[p["tipo"]].append(p["engagement"])

    # dia da semana mais frequente e com mais engajamento
    dias_freq=Counter(DIAS_PT.get(p.get("dia_semana",""),"") for p in posts if p.get("dia_semana"))
    dias_eng={}
    for p in posts:
        d=DIAS_PT.get(p.get("dia_semana",""),"")
        if d: dias_eng.setdefault(d,[]).append(p["engagement"])
    melhor_dia_eng=max(dias_eng,key=lambda d:sum(dias_eng[d])/len(dias_eng[d])) if dias_eng else "N/A"

    # hora mais frequente
    horas=Counter(p.get("hora","") for p in posts if p.get("hora"))
    melhor_hora=horas.most_common(1)[0][0]+"h" if horas else "N/A"

    # hashtags
    todas_tags=[t for p in posts for t in (p["hashtags"] or "").split() if t.startswith("#")]
    top_tag=Counter(todas_tags).most_common(1)[0][0] if todas_tags else "N/A"
    media_ht=sum(p.get("num_hashtags",0) for p in posts)/n

    # posts com mais e menos engajamento
    melhor=max(posts,key=lambda p:p["engagement"])
    pior=min(posts,key=lambda p:p["engagement"])

    # frequencia (posts por semana estimada)
    datas=[p["data"] for p in posts if p["data"]!="N/A"]
    freq_semana=0
    if len(datas)>=2:
        try:
            d1=datetime.strptime(datas[0],"%d/%m/%Y"); d2=datetime.strptime(datas[-1],"%d/%m/%Y")
            dias_span=abs((d1-d2).days) or 1
            freq_semana=round(n/(dias_span/7),1)
        except: pass

    return {
        "total_posts_amostra": n,
        "total_curtidas":      sum(curtidas),
        "total_comentarios":   sum(coments),
        "total_engagement":    sum(eng),
        "media_curtidas":      round(sum(curtidas)/n,1),
        "media_comentarios":   round(sum(coments)/n,1),
        "media_engagement":    round(sum(eng)/n,1),
        "mediana_engagement":  sorted(eng)[n//2],
        "max_curtidas":        max(curtidas),
        "min_curtidas":        min(curtidas),
        "max_comentarios":     max(coments),
        "taxa_eng_media":      sum(eng)/(n*seg),
        "taxa_eng_melhor":     max(eng)/seg,
        "media_views":         round(sum(views)/len(views),0) if views else 0,
        "tipos":               tipos,
        "eng_por_tipo":        {tp:round(sum(v)/len(v),1) for tp,v in eng_tipo.items() if v},
        "melhor_dia_eng":      melhor_dia_eng,
        "dia_mais_postado":    dias_freq.most_common(1)[0][0] if dias_freq else "N/A",
        "melhor_hora":         melhor_hora,
        "top_hashtag":         top_tag,
        "media_hashtags_post": round(media_ht,1),
        "melhor_post_url":     melhor["url"],
        "melhor_post_eng":     melhor["engagement"],
        "pior_post_url":       pior["url"],
        "freq_posts_semana":   freq_semana,
        "alcance_est_medio":   round(sum(eng)/(n*0.032),0) if n else 0,
    }

# ── PLANILHA ─────────────────────────────────────────────────
def gerar_planilha(info,posts,output_file):
    metricas=calcular_metricas(posts,info)
    wb=Workbook()
    wb.active.title="Resumo do Perfil";      _aba_resumo(wb.active,info,posts,metricas)
    _aba_posts(wb.create_sheet("Posts Coletados"),info,posts)
    _aba_engajamento(wb.create_sheet("Engajamento"),posts,metricas)
    _aba_temporal(wb.create_sheet("Analise Temporal"),posts,metricas)
    _aba_hashtags(wb.create_sheet("Hashtags"),posts)
    wb.save(output_file); print(f"[+] Planilha salva: {output_file}")

def _kpi_bloco(ws, row, col, lbl, val_num, fmt="#,##0", cor=C_GRN, cor_light=C_GL):
    ws.cell(row=row,column=col,value=lbl).font=Font(bold=True,name="Arial",size=10)
    ws.cell(row=row,column=col).fill=PatternFill("solid",fgColor=cor_light)
    ws.cell(row=row,column=col).border=BRD
    ws.cell(row=row,column=col).alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    c=ws.cell(row=row+1,column=col,value=val_num)
    c.font=Font(bold=True,name="Arial",size=13,color=cor)
    c.fill=PatternFill("solid",fgColor=C_WHT); c.border=BRD
    c.number_format=fmt; c.alignment=Alignment(horizontal="center",vertical="center")
    ws.row_dimensions[row+1].height=26

def _aba_resumo(ws,info,posts,m):
    ws.sheet_view.showGridLines=False
    for col,w in [("A",30),("B",20),("C",20),("D",20),("E",20)]: ws.column_dimensions[col].width=w
    banner(ws,"A1:E1",f"  INSTAGRAM INSIGHTS  —  @{info['username']}")
    ws.merge_cells("A2:E2"); c=ws["A2"]
    c.value=f"  Gerado em {info['data_coleta']}  |  {len(posts)} posts analisados"
    c.font=Font(italic=True,color="757575",name="Arial",size=9)
    c.fill=PatternFill("solid",fgColor=C_LIGHT); c.alignment=Alignment(horizontal="left",vertical="center"); ws.row_dimensions[2].height=15

    titulo(ws,4,1,5,"DADOS DO PERFIL",C_DARK)
    for i,(lbl,v) in enumerate([("Nome completo",info["nome"]),("Usuario",f"@{info['username']}"),
        ("Biografia",info["bio"]),("Categoria",info["categoria"]),("Site externo",info["url_externa"]),
        ("Verificado","Sim" if info["verificado"] else "Nao"),("Conta privada","Sim" if info["privado"] else "Nao")],start=5):
        bg=C_ALT if i%2==0 else C_WHT
        cl=ws.cell(row=i,column=1,value=lbl); cl.font=Font(bold=True,name="Arial",size=10)
        cl.fill=PatternFill("solid",fgColor=C_LIGHT); cl.border=BRD; cl.alignment=Alignment(vertical="center")
        ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=5)
        cv=ws.cell(row=i,column=2,value=v); cv.font=Font(name="Arial",size=10)
        cv.fill=PatternFill("solid",fgColor=bg); cv.border=BRD
        cv.alignment=Alignment(vertical="center",wrap_text=True); ws.row_dimensions[i].height=18

    # KPIs perfil
    titulo(ws,13,1,5,"METRICAS DO PERFIL",C_DARK)
    kpis_p=[("Seguidores",info["seguidores"],"#,##0"),("Seguindo",info["seguindo"],"#,##0"),
            ("Total Posts",info["total_posts"],"#,##0"),("Posts Coletados",len(posts),"#,##0"),
            ("Posts/semana",m.get("freq_posts_semana",0),"#,##0.0")]
    for j,(lbl,v,fmt) in enumerate(kpis_p,start=1): _kpi_bloco(ws,14,j,lbl,v,fmt)

    if not posts: return

    # KPIs engajamento
    titulo(ws,17,1,5,"METRICAS DE ENGAJAMENTO",C_GRN)
    kpis_e=[
        ("Eng. Total",          m["total_engagement"],   "#,##0"),
        ("Eng. Medio/Post",     m["media_engagement"],   "#,##0.0"),
        ("Media Curtidas",      m["media_curtidas"],     "#,##0.0"),
        ("Media Comentarios",   m["media_comentarios"],  "#,##0.0"),
        ("Taxa Eng. Media",     m["taxa_eng_media"],     "0.000%"),
    ]
    for j,(lbl,v,fmt) in enumerate(kpis_e,start=1): _kpi_bloco(ws,18,j,lbl,v,fmt)

    # KPIs secundarios
    titulo(ws,21,1,5,"METRICAS SECUNDARIAS",C_TEAL)
    kpis_s=[
        ("Max Curtidas",         m["max_curtidas"],        "#,##0"),
        ("Mediana Eng.",         m["mediana_engagement"],  "#,##0"),
        ("Media Views",          m["media_views"],         "#,##0"),
        ("Media Hashtags/Post",  m["media_hashtags_post"], "#,##0.0"),
        ("Alcance Est. Medio",   m["alcance_est_medio"],   "#,##0"),
    ]
    for j,(lbl,v,fmt) in enumerate(kpis_s,start=1): _kpi_bloco(ws,22,j,lbl,v,fmt,cor=C_TEAL,cor_light=C_TL)

    # Mix de conteudo
    titulo(ws,25,1,5,"MIX DE CONTEUDO",C_PRP)
    tipos_ord=[("Imagem",C_GL,C_GRN),("Reel",C_RL,C_RED),("Video","FFF3E0",C_ORG),("Carrossel",C_PL,C_PRP)]
    for j,(tp,cl,cor) in enumerate(tipos_ord,start=1):
        qtd=m["tipos"].get(tp,0); eng_med=m["eng_por_tipo"].get(tp,0)
        ws.cell(row=26,column=j,value=tp).font=Font(bold=True,name="Arial",size=10)
        ws.cell(row=26,column=j).fill=PatternFill("solid",fgColor=cl); ws.cell(row=26,column=j).border=BRD
        ws.cell(row=26,column=j).alignment=Alignment(horizontal="center")
        c=ws.cell(row=27,column=j,value=qtd); c.font=Font(bold=True,name="Arial",size=13,color=cor)
        c.fill=PatternFill("solid",fgColor=C_WHT); c.border=BRD; c.number_format="#,##0"
        c.alignment=Alignment(horizontal="center",vertical="center"); ws.row_dimensions[27].height=26
        ws.cell(row=28,column=j,value=f"Eng.med: {eng_med:.0f}").font=Font(name="Arial",size=9,color="616161")
        ws.cell(row=28,column=j).fill=PatternFill("solid",fgColor=cl); ws.cell(row=28,column=j).border=BRD
        ws.cell(row=28,column=j).alignment=Alignment(horizontal="center")

    # Insights textuais
    titulo(ws,30,1,5,"INSIGHTS PRINCIPAIS",C_ACC)
    insights=[
        ("Melhor dia para postar",  m.get("melhor_dia_eng","N/A")),
        ("Dia mais frequente",       m.get("dia_mais_postado","N/A")),
        ("Horario mais usado",       m.get("melhor_hora","N/A")),
        ("Hashtag mais usada",       m.get("top_hashtag","N/A")),
        ("Post com maior eng.",      m.get("melhor_post_url","N/A")),
    ]
    for i,(lbl,v) in enumerate(insights,start=31):
        bg=C_ALT if i%2==0 else C_WHT
        cl=ws.cell(row=i,column=1,value=lbl); cl.font=Font(bold=True,name="Arial",size=10)
        cl.fill=PatternFill("solid",fgColor=C_LIGHT); cl.border=BRD; cl.alignment=Alignment(vertical="center")
        ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=5)
        cv=ws.cell(row=i,column=2,value=v); cv.font=Font(name="Arial",size=10)
        cv.fill=PatternFill("solid",fgColor=bg); cv.border=BRD
        cv.alignment=Alignment(vertical="center",wrap_text=True); ws.row_dimensions[i].height=18

def _aba_posts(ws,info,posts):
    ws.sheet_view.showGridLines=False
    headers=[("Data",13),("Tipo",12),("Curtidas",13),("Comentarios",13),("Views",13),
             ("Engajamento",13),("Taxa Eng.",12),("Salvamentos",13),("N.Hashtags",12),
             ("Hashtags",35),("Mencoes",20),("Legenda",50),("URL",38)]
    banner(ws,f"A1:{get_column_letter(len(headers))}1","  LISTAGEM COMPLETA DE POSTS")
    for j,(h,w) in enumerate(headers,start=1):
        col=get_column_letter(j); ws.column_dimensions[col].width=w; hdr(ws,f"{col}2",h)
    ws.row_dimensions[2].height=22; ws.freeze_panes="A3"
    seg=info["seguidores"] or 1
    # cores por tipo
    cores_tipo={"Imagem":C_WHT,"Reel":"FFF3E0","Video":"FFF8E1","Carrossel":C_PL}
    for idx,p in enumerate(posts,start=3):
        bg=cores_tipo.get(p["tipo"], C_ALT) if idx%2!=0 else C_ALT
        val(ws,f"A{idx}",p["data"],bg,align="center")
        # celula de tipo com cor especifica
        c_tp=ws[f"B{idx}"]; c_tp.value=p["tipo"]
        cor_tp={"Imagem":C_GRN,"Reel":C_ORG,"Video":"E65100","Carrossel":C_PRP}.get(p["tipo"],C_DARK)
        c_tp.font=Font(bold=True,name="Arial",size=10,color=cor_tp)
        c_tp.fill=PatternFill("solid",fgColor=bg); c_tp.border=BRD
        c_tp.alignment=Alignment(horizontal="center",vertical="center")
        val(ws,f"C{idx}",p["curtidas"],bg,fmt="#,##0",align="right")
        val(ws,f"D{idx}",p["comentarios"],bg,fmt="#,##0",align="right")
        val(ws,f"E{idx}",p["visualizacoes"],bg,fmt="#,##0",align="right")
        val(ws,f"F{idx}",p["engagement"],bg,fmt="#,##0",align="right",bold=True)
        ct=ws[f"G{idx}"]; ct.value=p["engagement"]/seg; ct.font=Font(name="Arial",size=10)
        ct.fill=PatternFill("solid",fgColor=bg); ct.number_format="0.000%"; ct.border=BRD
        ct.alignment=Alignment(horizontal="right",vertical="center")
        val(ws,f"H{idx}",p.get("salvamentos",0),bg,fmt="#,##0",align="right")
        val(ws,f"I{idx}",p.get("num_hashtags",0),bg,fmt="#,##0",align="center")
        val(ws,f"J{idx}",p["hashtags"],bg)
        val(ws,f"K{idx}",p["mencoes"],bg)
        val(ws,f"L{idx}",p["legenda"],bg)
        cu=ws[f"M{idx}"]; cu.value=p["url"]; cu.hyperlink=p["url"]
        cu.font=Font(name="Arial",size=10,color="1A0DAB",underline="single")
        cu.fill=PatternFill("solid",fgColor=bg); cu.border=BRD; ws.row_dimensions[idx].height=16
    if not posts: return
    last=len(posts)+2; rt=last+1
    ws.merge_cells(f"A{rt}:B{rt}"); c=ws[f"A{rt}"]; c.value="TOTAIS / MEDIAS"
    c.font=Font(bold=True,color=C_TXT,name="Arial",size=10); c.fill=PatternFill("solid",fgColor=C_DARK)
    c.alignment=Alignment(horizontal="center",vertical="center"); c.border=BRD
    for cl,f,fm in [("C",f"=SUM(C3:C{last})","#,##0"),("D",f"=SUM(D3:D{last})","#,##0"),
                    ("E",f"=SUM(E3:E{last})","#,##0"),("F",f"=SUM(F3:F{last})","#,##0"),
                    ("G",f"=AVERAGE(G3:G{last})","0.000%"),("H",f"=SUM(H3:H{last})","#,##0"),
                    ("I",f"=AVERAGE(I3:I{last})","#,##0.0")]:
        c=ws[f"{cl}{rt}"]; c.value=f; c.font=Font(bold=True,name="Arial",size=10)
        c.fill=PatternFill("solid",fgColor=C_LIGHT); c.number_format=fm; c.border=BRD
        c.alignment=Alignment(horizontal="right",vertical="center")

def _aba_engajamento(ws,posts,m):
    ws.sheet_view.showGridLines=False
    for col,w in [("A",18),("B",14),("C",16),("D",16),("E",16),("F",16),("G",16)]:
        ws.column_dimensions[col].width=w
    banner(ws,"A1:G1","  ENGAJAMENTO POR TIPO DE CONTEUDO")
    for j,h in enumerate(["Tipo","Qtd","Eng.Total","Eng.Medio","Med.Curtidas","Med.Coments","% do Total"],start=1):
        hdr(ws,f"{get_column_letter(j)}2",h)
    ws.row_dimensions[2].height=22
    tg=sum(p["engagement"] for p in posts) or 1
    tipos_data={}
    for p in posts:
        tp=p["tipo"]; tipos_data.setdefault(tp,{"eng":[],"cur":[],"com":[]})
        tipos_data[tp]["eng"].append(p["engagement"])
        tipos_data[tp]["cur"].append(p["curtidas"])
        tipos_data[tp]["com"].append(p["comentarios"])
    cores_bg={"Imagem":C_GL,"Reel":C_RL,"Video":"FFF3E0","Carrossel":C_PL}
    for i,(tp,d) in enumerate(sorted(tipos_data.items()),start=3):
        bg=cores_bg.get(tp,C_ALT); qtd=len(d["eng"]); tot=sum(d["eng"])
        val(ws,f"A{i}",tp,bg,bold=True)
        val(ws,f"B{i}",qtd,bg,fmt="#,##0",align="center")
        val(ws,f"C{i}",tot,bg,fmt="#,##0",align="right")
        val(ws,f"D{i}",round(tot/qtd,1),bg,fmt="#,##0.0",align="right")
        val(ws,f"E{i}",round(sum(d["cur"])/qtd,1),bg,fmt="#,##0.0",align="right")
        val(ws,f"F{i}",round(sum(d["com"])/qtd,1),bg,fmt="#,##0.0",align="right")
        c=ws[f"G{i}"]; c.value=tot/tg; c.font=Font(name="Arial",size=10)
        c.fill=PatternFill("solid",fgColor=bg); c.number_format="0.0%"; c.border=BRD
        c.alignment=Alignment(horizontal="right",vertical="center")

    titulo(ws,len(tipos_data)+4,1,7,"TOP 10 POSTS POR ENGAJAMENTO",C_GRN)
    r=len(tipos_data)+5
    for j,(h,w) in enumerate(zip(["Pos","Data","Tipo","Curtidas","Comentarios","Engajamento","URL"],[6,12,12,12,13,13,38]),start=1):
        ws.column_dimensions[get_column_letter(j)].width=w; hdr(ws,f"{get_column_letter(j)}{r}",h,bg=C_GRN)
    for i,p in enumerate(sorted(posts,key=lambda x:x["engagement"],reverse=True)[:10],start=r+1):
        bg=C_ALT if i%2==0 else C_WHT
        val(ws,f"A{i}",f"#{i-r}",bg,align="center",bold=True)
        val(ws,f"B{i}",p["data"],bg,align="center"); val(ws,f"C{i}",p["tipo"],bg,align="center")
        val(ws,f"D{i}",p["curtidas"],bg,fmt="#,##0",align="right")
        val(ws,f"E{i}",p["comentarios"],bg,fmt="#,##0",align="right")
        val(ws,f"F{i}",p["engagement"],bg,fmt="#,##0",align="right",bold=True)
        c=ws[f"G{i}"]; c.value=p["url"]; c.hyperlink=p["url"]
        c.font=Font(name="Arial",size=10,color="1A0DAB",underline="single")
        c.fill=PatternFill("solid",fgColor=bg); c.border=BRD

def _aba_temporal(ws,posts,m):
    ws.sheet_view.showGridLines=False
    for col,w in [("A",20),("B",14),("C",14),("D",14),("E",14),("F",14)]: ws.column_dimensions[col].width=w
    banner(ws,"A1:F1","  ANALISE TEMPORAL — DIAS E HORARIOS")

    titulo(ws,3,1,6,"ENGAJAMENTO MEDIO POR DIA DA SEMANA",C_TEAL)
    hdr(ws,"A4","Dia da Semana",bg=C_TEAL); hdr(ws,"B4","Posts",bg=C_TEAL)
    hdr(ws,"C4","Eng. Total",bg=C_TEAL); hdr(ws,"D4","Eng. Medio",bg=C_TEAL)
    hdr(ws,"E4","Med. Curtidas",bg=C_TEAL); hdr(ws,"F4","Med. Coments",bg=C_TEAL)
    dias_dados={}
    ordem_dias=["Segunda","Terca","Quarta","Quinta","Sexta","Sabado","Domingo"]
    for p in posts:
        d=DIAS_PT.get(p.get("dia_semana",""),"")
        if d:
            dias_dados.setdefault(d,{"eng":[],"cur":[],"com":[]})
            dias_dados[d]["eng"].append(p["engagement"])
            dias_dados[d]["cur"].append(p["curtidas"])
            dias_dados[d]["com"].append(p["comentarios"])
    for i,dia in enumerate(ordem_dias,start=5):
        bg=C_TL if dia in dias_dados else C_ALT
        d=dias_dados.get(dia,{"eng":[],"cur":[],"com":[]})
        qtd=len(d["eng"])
        val(ws,f"A{i}",dia,bg,bold=(dia==m.get("melhor_dia_eng")))
        val(ws,f"B{i}",qtd,bg,fmt="#,##0",align="center")
        val(ws,f"C{i}",sum(d["eng"]),bg,fmt="#,##0",align="right")
        val(ws,f"D{i}",round(sum(d["eng"])/qtd,1) if qtd else 0,bg,fmt="#,##0.0",align="right")
        val(ws,f"E{i}",round(sum(d["cur"])/qtd,1) if qtd else 0,bg,fmt="#,##0.0",align="right")
        val(ws,f"F{i}",round(sum(d["com"])/qtd,1) if qtd else 0,bg,fmt="#,##0.0",align="right")
        ws.row_dimensions[i].height=17

    titulo(ws,13,1,6,"DISTRIBUICAO POR HORARIO DE PUBLICACAO",C_PRP)
    hdr(ws,"A14","Horario",bg=C_PRP); hdr(ws,"B14","Posts",bg=C_PRP)
    hdr(ws,"C14","Eng. Medio",bg=C_PRP)
    horas_dados={}
    for p in posts:
        h=p.get("hora","")
        if h:
            horas_dados.setdefault(h,{"eng":[],"qtd":0})
            horas_dados[h]["eng"].append(p["engagement"]); horas_dados[h]["qtd"]+=1
    for i,(hora,d) in enumerate(sorted(horas_dados.items()),start=15):
        bg=C_PL if i%2==0 else C_WHT; qtd=d["qtd"]
        val(ws,f"A{i}",f"{hora}h",bg,align="center")
        val(ws,f"B{i}",qtd,bg,fmt="#,##0",align="center")
        val(ws,f"C{i}",round(sum(d["eng"])/qtd,1) if qtd else 0,bg,fmt="#,##0.0",align="right")
        ws.row_dimensions[i].height=17

def _aba_hashtags(ws,posts):
    ws.sheet_view.showGridLines=False
    for col,w in [("A",35),("B",16),("C",16)]: ws.column_dimensions[col].width=w
    banner(ws,"A1:C1","  ANALISE DE HASHTAGS",sz=13)
    for j,h in enumerate(["Hashtag","Ocorrencias","% dos Posts"],start=1):
        hdr(ws,f"{get_column_letter(j)}2",h,bg=C_ORG)
    ws.row_dimensions[2].height=22
    tags=[t for p in posts for t in (p["hashtags"] or "").split() if t.startswith("#")]
    total=len(posts)
    for i,(tag,cnt) in enumerate(Counter(tags).most_common(50),start=3):
        bg=C_ALT if i%2==0 else C_WHT
        val(ws,f"A{i}",tag,bg); val(ws,f"B{i}",cnt,bg,fmt="#,##0",align="center")
        c=ws[f"C{i}"]; c.value=cnt/total if total else 0; c.font=Font(name="Arial",size=10)
        c.fill=PatternFill("solid",fgColor=bg); c.number_format="0.0%"; c.border=BRD
        c.alignment=Alignment(horizontal="right",vertical="center"); ws.row_dimensions[i].height=16
    if not tags:
        ws.merge_cells("A3:C3"); ws["A3"].value="Nenhuma hashtag encontrada."
        ws["A3"].font=Font(italic=True,color="757575",name="Arial",size=10)

if __name__=="__main__":
    print("="*60)
    print("  Instagram Insights Scraper v5  (Firefox / Arch Linux)")
    print(f"  Alvo    : @{TARGET_USERNAME}")
    print(f"  Login   : {'SIM' if IG_USERNAME else 'NAO'}")
    print("="*60)
    driver=criar_driver(headless=HEADLESS); info={}; posts=[]
    try:
        driver.get("https://www.instagram.com/"); pausa(2,2)
        fazer_login(driver,IG_USERNAME,IG_PASSWORD); pausa(3,2)
        info=coletar_perfil(driver,TARGET_USERNAME); pausa(3,2)
        posts=coletar_posts(driver,info,MAX_POSTS)
        gerar_planilha(info,posts,OUTPUT_FILE)
        print(f"\n  Arquivo    : {OUTPUT_FILE}")
        print(f"  Posts      : {len(posts)}")
        print(f"  Seguidores : {info.get('seguidores',0):,}")
        print("="*60)
    except KeyboardInterrupt:
        print("\n[!] Interrompido. Salvando...")
        if posts: gerar_planilha(info,posts,OUTPUT_FILE)
    except Exception as e:
        print(f"\n[ERRO] {e}")
        import traceback; traceback.print_exc()
        if posts: gerar_planilha(info,posts,OUTPUT_FILE)
    finally:
        driver.quit()
