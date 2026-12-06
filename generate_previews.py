import os,json,subprocess,tempfile,pathlib,urllib.request,concurrent.futures
from PIL import Image
ROOT=pathlib.Path('previews'); ROOT.mkdir(exist_ok=True)
repo=os.environ.get('GITHUB_REPOSITORY','ttv4u1/PowerPoint-Templates'); base=f'https://api.github.com/repos/{repo}'
def get(url):
    return json.load(urllib.request.urlopen(urllib.request.Request(url,headers={'Accept':'application/vnd.github+json','User-Agent':'ppt-gallery','Authorization':'Bearer '+os.environ['GH_TOKEN']}),timeout=60))
r=get(base+'/releases/tags/v1.0'); assets=[]
for p in range(1,12):
    batch=get(base+f'/releases/{r["id"]}/assets?per_page=100&page={p}'); assets+=batch
    if len(batch)<100: break
assets=[a for a in assets if pathlib.Path(a['name']).suffix.lower() in ('.pptx','.ppt','.potx','.pot','.ppsx','.pps') and a['state']=='uploaded']
def work(a):
    dest=ROOT/str(a['id']); dest.mkdir(exist_ok=True); marker=dest/'done.json'
    if marker.exists():
        old=json.loads(marker.read_text());
        if old['updated']==a['updated_at'] and all((dest/f'{i}.webp').exists() for i in range(1,old['count']+1)): return a['id'],old['count']
    try:
        with tempfile.TemporaryDirectory() as tmp:
            d=pathlib.Path(tmp); src=d/('slide'+pathlib.Path(a['name']).suffix)
            with urllib.request.urlopen(urllib.request.Request(a['browser_download_url'],headers={'User-Agent':'ppt-gallery'}),timeout=120) as response, src.open('wb') as f:
                import shutil; shutil.copyfileobj(response,f)
            subprocess.run(['libreoffice','-env:UserInstallation='+ (d/'profile').as_uri(),'--headless','--convert-to','pdf','--outdir',tmp,str(src)],check=True,timeout=240,capture_output=True)
            subprocess.run(['pdftoppm','-f','1','-l','5','-scale-to','1200','-png',str(d/'slide.pdf'),str(d/'page')],check=True,timeout=120,capture_output=True)
            pages=sorted(d.glob('page-*.png'),key=lambda x:int(x.stem.split('-')[-1]));
            if not pages: raise RuntimeError('No rendered slides')
            for i,p in enumerate(pages,1):
                with Image.open(p) as im: im.convert('RGB').save(dest/f'{i}.webp',quality=82)
            marker.write_text(json.dumps({'updated':a['updated_at'],'count':len(pages)})); print(a['name'],len(pages),flush=True); return a['id'],len(pages)
    except Exception as e:
        print('FAILED',a['name'],str(e),flush=True); return a['id'],0
with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
    result=dict(pool.map(work,assets))
(ROOT/'manifest.json').write_text(json.dumps({str(k):v for k,v in result.items() if v},indent=2))
print('Completed',sum(v>0 for v in result.values()),'of',len(assets))
