"""Robô IBLACK: lê a planilha de faturamento no OneDrive e atualiza vendas.json (criptografado).
Roda no GitHub Actions. Segredos necessários: PLANILHA_URL (link de compartilhamento do Excel)
e USUARIOS_JSON (lista de usuários e senhas). Só grava o arquivo se algo mudou."""
import os,sys,io,re,json,gzip,base64,hashlib,collections,urllib.request,datetime
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes

ARQ='vendas.json'
MESES=['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro']
FIX={'Thayson lourenço':'Thayson Lourenço','Melyna Umada':'Melyna Mayumi'}
LOJA={'matriz':'Matriz','akash':'Akash','catuai':'Catuaí','catuaí':'Catuaí'}
TIPO={'Produtos':'P','Celulares':'C','Assistência Técnica':'A'}
b64=lambda x:base64.b64encode(x).decode(); d64=base64.b64decode
def kdf(salt,it,user,senha): return PBKDF2HMAC(algorithm=hashes.SHA256(),length=32,salt=salt,iterations=it).derive((user+'\n'+senha).encode())
def fix(s):
    s=str(s).strip(); s=FIX.get(s,s)
    if not s.startswith('Loja '): s=re.sub(r'\s*\([^)]*\)\s*$','',s)   # 'Pedro Henrique (catuai)' -> 'Pedro Henrique'
    return s
def valor(v):
    if isinstance(v,(int,float)): return float(v)
    t=str(v or '').replace('R$','').replace('\xa0','').replace(' ','').strip()
    if not t: return None
    if ',' in t: t=t.replace('.','').replace(',','.')          # 1.234,56 -> 1234.56
    elif re.fullmatch(r'\d{1,3}(\.\d{3})+',t): t=t.replace('.','')   # 1.234 -> 1234
    try: return float(t)
    except ValueError: return None
def num_ped(v):
    if isinstance(v,float) and v.is_integer(): v=int(v)
    s=str(v).strip(); return s[:-2] if s.endswith('.0') and s[:-2].isdigit() else s

def baixar(url):
    if os.path.exists(url): return open(url,'rb').read()          # teste local
    H={'User-Agent':'Mozilla/5.0'}
    def get(u):
        r=urllib.request.urlopen(urllib.request.Request(u,headers=H),timeout=60); return r.geturl(),r.read()
    add=lambda u:u+('&' if '?' in u else '?')+'download=1'
    tent=[add(url),'https://api.onedrive.com/v1.0/shares/u!'+base64.urlsafe_b64encode(url.encode()).decode().rstrip('=')+'/root/content']
    try:                                    # segue o redirecionamento do 1drv.ms e tenta o endereço final
        final,_=get(url); tent+=[add(final),final.replace('/redir?','/download?').replace('/view.aspx','/download.aspx')]
    except Exception as e: print('não abriu o link original:',e)
    for u in tent:
        try:
            _,r=get(u)
            if r[:2]==b'PK': print('planilha baixada'); return r
            try:
                b=base64.b64decode(r.strip(),validate=True)
                if b[:2]==b'PK': print('planilha baixada (script do Google)'); return b
            except Exception: pass
            if r[:5]==b'ERRO:': print(r[:200].decode(errors='replace'))
            print('link não devolveu Excel:',u[:90])
        except Exception as e: print('falhou',u[:90],e)
    sys.exit('ERRO: não consegui baixar a planilha. Confira o link de compartilhamento (qualquer pessoa com o link pode ver).')

def ler_planilha(raw):
    wb=openpyxl.load_workbook(io.BytesIO(raw),data_only=True)
    rows=[r for r in list(wb['Alimentação Receitas'].iter_rows(values_only=True))[1:] if r and any(r)]
    mm=collections.Counter((str(r[1]).strip().lower(),int(r[2])) for r in rows if r[0] and r[1] and r[2] and r[7]).most_common(1)
    if mm: (mes,ano),_=mm[0]
    else:                                   # mês novo ainda sem vendas: publica só as metas do mês atual
        hoje=datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-3)))
        mes,ano=MESES[hoje.month-1],hoje.year; print('planilha ainda sem vendas; publicando as metas de',mes,ano)
    ym=f'{ano}-{MESES.index(mes)+1:02d}'
    ws=wb['Base']; metas=[]
    for loja,hr in [('Matriz',17),('Akash',27),('Catuaí',37)]:
        for col in range(12,35,3):
            nome=ws.cell(hr,col).value
            if not nome: continue
            for i,t in enumerate(['Produtos','Celulares','Assistência Técnica']):
                v=ws.cell(hr+2+i,col+2).value
                if isinstance(v,(int,float)) and v: metas.append([fix(nome),loja,t,round(float(v),2)])
    if not metas: sys.exit('ERRO: não achei as metas na aba Base — formato mudou? Nada foi alterado.')
    casa={m[0]:m[1] for m in metas}   # loja de cada vendedor (aba Base)
    vendas=[]
    for r in rows:
        if not(r[0] and r[7]): continue
        # o arquivo é do mês: linhas com outro mês (estorno, lançamento atrasado) também contam, igual ao Resumo da planilha
        if str(r[1]).strip().lower()!=mes: print('AVISO linha com outro mês, contada no mês do arquivo:',r[:8])
        if r[4] not in TIPO: print('AVISO tipo desconhecido, ignorado:',r); continue
        vl=valor(r[7])
        try: dia=int(float(str(r[0]).strip()))
        except ValueError: dia=None
        if vl is None or dia is None: print('AVISO linha ignorada (valor ou dia ilegível):',r); continue
        loja=LOJA.get(str(r[3]).strip().lower(),str(r[3]).strip()); nome=fix(r[5])
        # igual à planilha: a venda conta na loja do vendedor; quem tem loja no nome, ex. 'Pedro Henrique (catuai)', fica na unidade lançada
        if nome in casa and not re.search(r'\([^)]*\)\s*$',str(r[5]).strip()): loja=casa[nome]
        vendas.append([f"{dia:02d}",loja,TIPO[r[4]],nome,round(vl,2),num_ped(r[6])])
    desc={v[3] for v in vendas}-{m[0] for m in metas}
    if desc: print('AVISO vendedores sem meta:',desc)
    return ym,{'metas':metas,'vendas':vendas}

def abrir_atual(usuarios):
    E=json.load(open(ARQ))
    for u in usuarios:
        if u['perfil']!='diretoria': continue
        n=u['usuario'].strip().lower(); e=E['usuarios'].get(hashlib.sha256(('iblack:'+n).encode()).hexdigest())
        if not e: continue
        k=json.loads(AESGCM(kdf(d64(e['salt']),E['iter'],n,u['senha'])).decrypt(d64(e['iv']),d64(e['ct']),None))['k']
        p=AESGCM(d64(k)).decrypt(d64(E['iv']),d64(E['ct']),None)
        return json.loads(gzip.decompress(p) if E.get('z') else p)
    sys.exit('ERRO: nenhum usuário da diretoria consegue abrir o vendas.json atual.')

def gravar(D,usuarios,it=250000):
    K=os.urandom(32); iv=os.urandom(12)
    out={"v":2,"z":1,"iter":it,"iv":b64(iv),"ct":b64(AESGCM(K).encrypt(iv,gzip.compress(json.dumps(D,ensure_ascii=False).encode(),9,mtime=0),None)),"usuarios":{}}
    for u in usuarios:
        if u['perfil'] not in ('diretoria','gerente','supervisor','vendedor'): continue
        n=u['usuario'].strip().lower(); salt=os.urandom(16); iu=os.urandom(12)
        pl=json.dumps({"k":b64(K),"nome":u['nome'],"perfil":u['perfil'],"vend":u.get("vend"),"bonus":u.get("bonus")}).encode()
        out["usuarios"][hashlib.sha256(('iblack:'+n).encode()).hexdigest()]={"salt":b64(salt),"iv":b64(iu),"ct":b64(AESGCM(kdf(salt,it,n,u['senha'])).encrypt(iu,pl,None))}
    json.dump(out,open(ARQ,'w'),separators=(',',':'))

def main():
    usuarios=json.loads(os.environ['USUARIOS_JSON']); url=os.environ['PLANILHA_URL'].strip()
    D=abrir_atual(usuarios); ym,novo=ler_planilha(baixar(url))
    if not ym: return
    if ym in D.get('fechados',[]): print(f'{ym}: mês fechado manualmente, não altero.'); return
    antigo=D['meses'].get(ym)
    if antigo==novo: print(f'{ym}: sem mudanças.'); return
    A=collections.Counter(map(tuple,antigo['vendas'])) if antigo else collections.Counter()
    N=collections.Counter(map(tuple,novo['vendas']))
    print(f'{ym}: +{sum((N-A).values())} vendas novas/alteradas, -{sum((A-N).values())} removidas/alteradas, metas {"iguais" if antigo and antigo["metas"]==novo["metas"] else "atualizadas"}')
    D['meses'][ym]=novo; D['atualizado']=datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-3))).strftime('%Y-%m-%d')
    gravar(D,usuarios)
    with open(os.environ.get('GITHUB_OUTPUT','/dev/null'),'a') as f: f.write(f'mudou=1\nmes={ym}\n')

main()
