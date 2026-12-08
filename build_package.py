import os,re,json,glob,zipfile,unicodedata,io,base64,difflib,collections,datetime
from PIL import Image
import openpyxl

BASE=os.path.dirname(os.path.abspath(__file__))
OUTDIR=BASE+'/dist'
ASSET=OUTDIR+'/assets'
os.makedirs(ASSET+'/places',exist_ok=True);os.makedirs(ASSET+'/routes',exist_ok=True)
HTML_IN=BASE+'/src/original-map.html'
XLSX=BASE+'/data/3.7.3.xlsx'
SOURCE_DIR=os.environ.get('TOURISM_SOURCE_DIR','/home/ubuntu/work/tourism/remainder')
ATTZIP=os.environ.get('TOURISM_REGION_CARDS_ZIP') or glob.glob(SOURCE_DIR+'/**/*Карточки для регионов*.zip',recursive=True)[0]
ROUTEZIP=os.environ.get('TOURISM_ROUTE_CARDS_ZIP') or glob.glob(SOURCE_DIR+'/**/*Карточки маршрутов*.zip',recursive=True)[0]

# Region directory labels in the two card archives -> IDs used by the existing map.
FOLDER_ID={
 'Алтайский край':'altai','Иркутская область':'irkutsk','КБР':'kbr',
 'Калининградская область':'kaliningrad','Камчатский край':'kamchatka',
 'Краснодар':'krasnodar','Краснодарский край':'krasnodar',
 'Нижегородская область':'nn','Новгородская область':'novgorod',
 'Новоссибирская область':'nsk','Новосибирская область':'nsk',
 'Пермский край':'perm','Псков':'pskov','Псковская область':'pskov',
 'Республика Карелия':'karelia','Республика Крым':'krym',
 'Республика Татарстан':'tatarstan','Республика татарстан':'tatarstan',
 'Самарская область':'samara','Санкт-Петербург':'spb',
 'Свердловская область':'sverdlovsk','Ставропольский край':'stavropol',
 'Тверская область':'tver','Челябинская область':'chelyabinsk'}
REGION_NAME_TO_ID={
 'Алтайский край':'altai','Иркутская область':'irkutsk','Кабардино-Балкарская Республика':'kbr',
 'Калининградская область':'kaliningrad','Камчатский край':'kamchatka','Краснодарский край':'krasnodar',
 'Нижегородская область':'nn','Новгородская область':'novgorod','Новосибирская область':'nsk',
 'Пермский край':'perm','Псковская область':'pskov','Республика Карелия':'karelia',
 'Республика Крым':'krym','Республика Татарстан':'tatarstan','Самарская область':'samara',
 'Санкт-Петербург':'spb','Свердловская область':'sverdlovsk','Ставропольский край':'stavropol',
 'Тверская область':'tver','Челябинская область':'chelyabinsk'}

# Supplied card filenames sometimes name a landmark rather than its region;
# these correspondences follow the region heading printed on each card.
EVENT_POSTERS={
 'nsk':'АБРАШИНСКИЙ КАРЬЕР ( МРАМОРНОЕ ОЗЕРО).png',
 'altai':'алтайский край мероприятия.png',
 'perm':'Архитектурно-этнографический музей «Хохловка».png',
 'krym':'Бахчисарайский историко-культурный запоыедник.png',
 'novgorod':'Большая Валдайская тропа.png',
 'karelia':'Валаамский мужской монастырь.png',
 'sverdlovsk':'дм свердловская область.png',
 'chelyabinsk':'дм челябинск.png',
 'irkutsk':'иркутская область мероприятия.png',
 'kbr':'кабардино-балкарская республика мероприятия.jpg',
 'tatarstan':'Казанский Кремль (мечеть Кул-Шариф, башня Сююмбике).png',
 'kaliningrad':'калининградская область мероприятия.png',
 'kamchatka':'камчатский край мероприятия.png',
 'krasnodar':'краснодарский край мероприятия.png',
 'nn':'нижегородская область мероприятия.png',
 'pskov':'Псковский музей-заповедник.png',
 'samara':'Самарская область.png',
 'spb':'Санкт Петербург.png',
 'stavropol':'ставропольский край.png',
 'tver':'тверская область.png'}

def norm(s):
 s=str(s).lower().replace('ё','е')
 if s.endswith(('.png','.jpg','.jpeg','.webp')): s=os.path.splitext(s)[0]
 s=re.sub(r'[-_]\s*\d+$','',s)
 s=unicodedata.normalize('NFKD',s)
 return ''.join(c for c in s if c.isalnum())

def convert_webp(data,path,quality=90):
 im=Image.open(io.BytesIO(data)).convert('RGB')
 im.thumbnail((1400,2100),Image.Resampling.LANCZOS)
 im.save(path,'WEBP',quality=quality,method=6)

# Read and validate existing map data; preserve all region, attraction and route text.
src=open(HTML_IN,encoding='utf-8').read()
start=src.index('const DATA=')+len('const DATA=');end=src.index(';const TH=',start)
data=json.loads(src[start:end])
assert len(data['regions'])==20 and len(data['att'])==333 and len(data['routes'])==40
thumb_start=src.index('const TH=')+len('const TH=')
thumb_end=src.index(';const LAND=',thumb_start)
thumbs,_=json.JSONDecoder().raw_decode(src[thumb_start:thumb_end])

# Match every image in the region-card ZIP to the existing attraction ID, using optimal one-to-one text matching.
try:
 from scipy.optimize import linear_sum_assignment
except Exception:
 linear_sum_assignment=None
att_index=collections.defaultdict(list)
for a in data['att']: att_index[a['r']].append(a)
att_paths={}; poster_by_region={}; match_min=1.0
with zipfile.ZipFile(ATTZIP) as z:
 grouped=collections.defaultdict(list)
 for inf in z.infolist():
  if inf.is_dir(): continue
  parts=inf.filename.split('/')
  if len(parts)<3: continue
  rid=FOLDER_ID.get(parts[-2].strip())
  if not rid: raise ValueError('Unknown attraction image region folder: '+inf.filename)
  grouped[rid].append((inf,parts[-1]))
 for rid,files in grouped.items():
  places=att_index[rid]
  if len(files)>len(places): raise ValueError(f'{rid}: more image cards than catalog entries ({len(files)} vs {len(places)})')
  def label_for(fn):
   low=fn.lower()
   # These two archive filenames say "Valaam", but their card contents
   # identify the correct objects in the Tatarstan and Stavropol folders.
   if rid=='tatarstan' and norm('Валаамский мужской монастырь') in norm(fn): return 'Болгарский музей-заповедник'
   if rid=='stavropol' and norm('Валаамский мужской монастырь') in norm(fn): return 'Краеведческий музей имени Прозрителева и Праве'
   if rid=='kaliningrad' and low=='куршская коса-1.png': return 'Национальный парк Виштынецкий'
   if rid=='kaliningrad' and low=='музей мирового океана-1.png': return 'Остров Канта'
   return fn
  scores=[[difflib.SequenceMatcher(None,norm(a['t']),norm(label_for(fn))).ratio() for a in places] for inf,fn in files]
  pairs=[];used_places=set();unmatched_files=[]
  for i,(_,fn) in enumerate(files):
   exact=[j for j,a in enumerate(places) if norm(a['t'])==norm(label_for(fn)) and j not in used_places]
   if exact:
    j=exact[0];pairs.append((i,j));used_places.add(j)
   else: unmatched_files.append(i)
  for i in unmatched_files:
   available=[j for j in range(len(places)) if j not in used_places]
   if not available: raise ValueError(f'No unmatched catalog entry available for {rid}/{files[i][1]}')
   j=max(available,key=lambda j:scores[i][j]);pairs.append((i,j));used_places.add(j)
  for i,j in pairs:
   score=scores[i][j];match_min=min(match_min,score)
   if score<0.55: raise ValueError(f'Low confidence card match {rid}: {files[i][1]} -> {places[j]["t"]} ({score:.3f})')
   a=places[j];asset_rel='assets/places/'+a['id']+'.webp'
   convert_webp(z.read(files[i][0]),OUTDIR+'/'+asset_rel,90)
   att_paths[a['id']]=asset_rel
  # The first indexed place card for this region supplies a non-event-specific regional illustration.
  if places:
   poster_by_region[rid]=next((att_paths[a['id']] for a in places if a['id'] in att_paths),None)
missing_card_ids=[a['id'] for a in data['att'] if a['id'] not in att_paths]
assert len(att_paths)+len(missing_card_ids)==333
assert set(missing_card_ids).issubset(thumbs), 'Missing card image and embedded thumbnail: '+repr(missing_card_ids)

# Map the 40 route cards to the existing long/short route IDs and preserve all of them.
routes_by_region=collections.defaultdict(list)
for r in data['routes']: routes_by_region[r['r']].append(r)
route_paths={}
with zipfile.ZipFile(ROUTEZIP) as z:
 for inf in z.infolist():
  if inf.is_dir(): continue
  parts=inf.filename.split('/')
  if len(parts)<3: continue
  rid=FOLDER_ID.get(parts[-2].strip())
  if not rid: raise ValueError('Unknown route folder: '+inf.filename)
  name=norm(parts[-1])
  if 'длин' in name or 'дм' in name: kind='long'
  elif 'корот' in name or 'км' in name or 'кр' in name: kind='short'
  else: raise ValueError('Cannot identify route length: '+inf.filename)
  r=next((x for x in routes_by_region[rid] if x['f']==kind),None)
  if not r: raise ValueError('No map route for '+rid+' '+kind)
  key='r'+r['id'];asset_rel='assets/routes/'+r['id']+'.webp'
  if key in route_paths: raise ValueError('Duplicate route card '+key)
  convert_webp(z.read(inf),OUTDIR+'/'+asset_rel,92)
  route_paths[key]=asset_rel
assert len(route_paths)==40

# The event set is sourced ONLY from 3.7.3.xlsx. Missing schedules use clearly marked,
# month-level estimates; old day/year dates are never presented as upcoming.
APPROX_EVENT_MONTHS={
 12:'август',35:'сентябрь',36:'октябрь',39:'август–сентябрь',43:'июль',44:'июль',
 46:'июль',47:'июль',48:'август',50:'апрель–май',51:'август',52:'май',
 55:'август',56:'июнь',60:'июнь',69:'сентябрь',70:'август',72:'сентябрь',
 74:'май',75:'июль',76:'июнь',78:'сентябрь',80:'июнь'}
MONTHS_RU=['январь','февраль','март','апрель','май','июнь','июль','август','сентябрь','октябрь','ноябрь','декабрь']
MONTH_STEMS=['январ','феврал','март','апрел','май','июн','июл','август','сентябр','октябр','ноябр','декабр']
def event_period(no,raw):
 text=str(raw or '').strip()
 month=APPROX_EVENT_MONTHS.get(no)
 parsed=None
 if isinstance(raw,(datetime.datetime,datetime.date)):
  parsed=raw.date() if isinstance(raw,datetime.datetime) else raw
 else:
  for fmt in ('%Y-%m-%d','%d.%m.%Y','%d/%m/%Y','%Y-%m-%d %H:%M:%S'):
   try: parsed=datetime.datetime.strptime(text,fmt).date();break
   except ValueError: pass
 if parsed and parsed<=datetime.date.today():
  return 'Ориентировочно, '+MONTHS_RU[parsed.month-1]
 if not parsed:
  year_match=re.search(r'\b(19\d{2}|20\d{2})\b',text)
  if year_match:
   year=int(year_match.group(1));month_index=next((i for i,stem in enumerate(MONTH_STEMS) if stem in text.lower()),None)
   day_match=re.search(r'\b([0-3]?\d)\b',text)
   day=int(day_match.group(1)) if day_match else None
   past=year<datetime.date.today().year or (year==datetime.date.today().year and (month_index is None or month_index<datetime.date.today().month or (month_index==datetime.date.today().month and day is not None and day<=datetime.date.today().day)))
   if past:
    if month_index is not None: return 'Ориентировочно, '+MONTHS_RU[month_index]
    if month: return 'Ориентировочно, '+month
    return 'Ориентировочный месяц уточняется'
 if 'уточн' in text.lower():
  return 'Ежегодно, ориентировочно '+month if month else 'Ориентировочный месяц уточняется'
 return text

wb=openpyxl.load_workbook(XLSX,data_only=True)
ws=wb['Лист1'];events=[]
for row in ws.iter_rows(min_row=2,values_only=True):
 if row[0] is None: continue
 region=str(row[1] or '').strip(); rid=REGION_NAME_TO_ID[region]
 events.append({'id':'event-'+str(int(row[0])),'region':rid,'title':str(row[2] or '').strip(),
                'date':event_period(int(row[0]),row[3]),'place':'','desc':'','category':'','link':str(row[4] or '').strip(),'link_verified':False})
assert len(events)==80

# Optional verified research enrichments keyed by spreadsheet row number; never replace spreadsheet event names/dates.
research_files=[p for p in [BASE+'/verified_event_sources.json',BASE+'/event_research_results.json'] if os.path.exists(p)]
if research_files:
 rr=json.load(open(research_files[0],encoding='utf-8'))
 if isinstance(rr,dict): rr=rr.get('results',[])
 if isinstance(rr,dict): rr=list(rr.values())
 for result in rr:
  if not isinstance(result,dict): continue
  no=result.get('no')
  if not isinstance(no,int) or no<1 or no>80: continue
  e=events[no-1]
  if result.get('verified'):
   e['link']=result.get('direct_url') or e['link']
  e['link_verified']=True
  e['place']=result.get('venue') or ''
  e['desc']=result.get('description') or ''

# Editorial copy fills only missing event descriptions; existing text is never overwritten.
copy_path=BASE+'/event_descriptions.json'
if os.path.isfile(copy_path):
 event_copy=json.load(open(copy_path,encoding='utf-8'))
 if not isinstance(event_copy,dict): raise ValueError('event_descriptions.json must be an object keyed by event ID')
 for e in events:
  text=event_copy.get(e['id'])
  if not (e.get('desc') or '').strip() and isinstance(text,str) and text.strip(): e['desc']=text.strip()

# Use supplied event-region cards as left-column illustrations. Their image text
# is not parsed as event data; event names and periods still come only from Excel.
poster_by_region={}
os.makedirs(ASSET+'/event-regions',exist_ok=True)
for rid,filename in EVENT_POSTERS.items():
 source=BASE+'/assets/event-posters/'+filename
 if not os.path.isfile(source): raise FileNotFoundError('Missing event-region illustration: '+source)
 rel='assets/event-regions/'+rid+'.webp'
 with open(source,'rb') as f: convert_webp(f.read(),OUTDIR+'/'+rel,90)
 poster_by_region[rid]=rel
assert len(poster_by_region)==20

# Every restored card gets an internal relative URL, not an application-only /_blob/ fetch.
blob={}
for region in data['regions']:
 rid=region['id']; blob[rid]={}
 blob[rid].update({a['id']:att_paths[a['id']] for a in att_index[rid] if a['id'] in att_paths})
 blob[rid].update({k:v for k,v in route_paths.items() if next(r for r in data['routes'] if 'r'+r['id']==k)['r']==rid})

# Replace empty events in the map; do not modify any of the original attraction/route records.
data['events']=events
json_data=json.dumps(data,ensure_ascii=False,separators=(',',':'))
src=src[:start]+json_data+src[end:]
# Swap app-private blob endpoints for the complete local mapping.
src,n=re.subn(r'const IMG=\{\};const BLOB=\{.*?\};const LAND=',lambda m:'const IMG={};const BLOB='+json.dumps(blob,ensure_ascii=False,separators=(',',':'))+';const LAND=',src,count=1,flags=re.S)
assert n==1
# Load the region's predeclared local image paths synchronously; this also works under file:// when the package is extracted.
old="function need(r){if(PR[r])return PR[r];return PR[r]=(BLOB[r]?fetch(BLOB[r]).then(x=>{if(!x.ok)throw 0;return x.json()}).then(j=>{Object.assign(IMG,j);LOADED[r]=true}):Promise.resolve().then(()=>{LOADED[r]=true})).catch(()=>{LOADED[r]='err'})}"
new="function need(r){if(PR[r])return PR[r];return PR[r]=Promise.resolve().then(()=>{if(BLOB[r])Object.assign(IMG,BLOB[r]);for(const a of DATA.att)if(a.r===r&&!IMG[a.id]&&TH[a.id])IMG[a.id]=TH[a.id];LOADED[r]=true}).catch(()=>{LOADED[r]='err'})}"
assert old in src;src=src.replace(old,new,1)
src=src.replace('routeNeedsSheet(x)?routeSheet(x,true):im?', 'routeNeedsSheet(x)?`<div class="route-card-stack">${routeSheet(x,true)}${im?`<img class="route-original" src="${im}" alt="${esc(x.title)}" onclick="big(\'r${x.id}\')">`:""}</div>`:im?',1)
src=src.replace('${routeSheet(x,true)}','',1)
src=src.replace('${routeNeedsSheet(x)?routeSheet(x,false):im?', '${im?',1)
assert 'route-card-stack' in src and 'route-original-detail' not in src
assert '${routeSheet(x,true)}' not in src


# Events page: only rows in workbook; direct URL, period, and any verified place/description appear on the right.
start=src.index('function vListOld(){');end=src.index('\nfunction vList(){',start)
new_func=r'''function vListOld(){const r=R(S.region);if(S.sec==='events')return eventPage(r);return crumbs()+`<div class="frame"><h2>${SEC[S.sec][0]}: ${esc(r.name)}</h2><p class="mut">В этом разделе пока нет карточек.</p></div>`}
const EPN=['Древность и античность','Средневековье','Новое время (XVI–XIX вв.)','XX век и современность'];
const FTH=['Природа','История','Архитектура','Культура','Наука','Спорт','Экотуризм','Религия','Геология','Этнография','Археология','Литература','Гастрономия','Искусство'];
function eventPage(r){const ev=DATA.events.filter(e=>e.region===r.id),asset=EVENT_REGION_IMAGES[r.id];
 const list=ev.length?ev.map(e=>`<article class="event-item"><h3>${esc(e.title)}</h3>${e.date?`<div class="event-meta"><b>Период:</b> ${esc(e.date)}</div>`:''}${e.place?`<div class="event-meta"><b>Место:</b> ${esc(e.place)}</div>`:''}${e.desc?`<p>${esc(e.desc)}</p>`:''}${e.link&&/^https?:\/\//i.test(e.link)?`<a class="event-link" href="${esc(e.link)}" target="_blank" rel="noopener noreferrer">Подробнее ↗</a>`:''}</article>`).join(''):'<div class="empty">Для этого региона мероприятий нет.</div>';
 return crumbs()+`<section class="frame event-frame"><div class="rh">${coat(r)}<h2>Мероприятия: ${esc(r.name)}</h2></div><div class="event-layout"><div class="event-photo-wrap">${asset?`<img class="event-photo" src="${asset}" alt="Иллюстрация региона ${esc(r.name)}">`:''}</div><div class="event-list">${list}</div></div><div class="row2"><button onclick="go('map',S.region)">← В регион</button></div></section>`}'''
src=src[:start]+new_func+src[end:]
# Region illustrations come from the supplied event cards and are embedded locally.
photo_js='const EVENT_REGION_IMAGES='+json.dumps(poster_by_region,ensure_ascii=False,separators=(',',':'))+';\n'
anchor='const SEC={attractions:'
assert anchor in src;src=src.replace(anchor,photo_js+anchor,1)

css='''\n/* Slightly thinner borders while keeping all outlines visible */
header{border-bottom-width:4px}.frame{border-width:8px;box-shadow:inset 0 0 0 6px var(--c2)}button{border-width:2px}.map{border-width:6px!important}.map .oln{stroke-width:2.5!important}.map .rg{stroke-width:.65!important}.map .rg:hover{stroke-width:1.2!important}.map .dt{stroke-width:2px}.map text{stroke-width:2.5px}.rt{border-width:4px;box-shadow:inset 0 0 0 3px var(--c2)}.al{border-width:2px}.chip{border-width:2px}input[type=search],select,input[type=date]{border-width:2px}.day{border-width:2px}.route-sheet{border-width:1.5px}
.event-layout{display:grid;grid-template-columns:minmax(260px,.78fr) minmax(0,1.55fr);gap:22px;align-items:start;margin-top:18px}.event-photo-wrap{position:sticky;top:88px}.event-photo{display:block;width:100%;height:auto;border:2px solid #d8e2dc;border-radius:16px;background:#fff;box-shadow:0 4px 14px #39483b18}.event-list{display:grid;gap:12px}.event-item{border:1.5px solid #cbd8d0;border-left:4px solid var(--c1);border-radius:14px;padding:15px 17px;background:#fff;box-shadow:0 3px 10px #39483b12}.event-item h3{font-size:19px;line-height:1.3;margin:0 0 8px;color:var(--c2)}.event-item p{margin:9px 0;font-size:15px;line-height:1.5}.event-meta{font-size:14px;color:#485850;margin:5px 0}.event-link{display:inline-block;margin-top:7px;color:#176d4b;font-weight:700;text-decoration:underline;text-underline-offset:2px}
.al>.rimg{display:block;width:min(100%,260px);height:300px;max-height:42vh;flex:none;object-fit:contain;align-self:start;border:1px solid #d3dbd7;border-radius:12px;cursor:pointer;background:#fff}
.route-card-stack{display:grid;gap:9px}.route-original,.route-original-detail{display:block;width:100%;height:auto;max-height:480px;object-fit:contain;border:1px solid #d3dbd7;border-radius:12px;cursor:zoom-in;background:#fff}.route-original{max-height:300px}
@media(max-width:760px){.event-layout{grid-template-columns:1fr}.event-photo-wrap{position:static;max-width:520px;margin:0 auto}.event-photo{max-height:520px;object-fit:contain}.event-item{padding:13px}}
/* ================= MOBILE LAYOUT GUARDS (appended) ================= */
html{max-width:100%;overflow-x:hidden}
body{max-width:100%;overflow-x:hidden}
img,video,svg{max-width:100%}
.frame,.al,.ab,.rh,.event-item,.day,.pt,.li{min-width:0}
h1,h2,h3,.ab h3,.event-item h3,p,.cr,.ab p{overflow-wrap:break-word;word-break:break-word}
.rh h2{min-width:0}
.map svg{max-width:100%}

@media (max-width:640px){
  main{padding:10px 8px}
  header{padding:8px 10px;gap:6px}
  h1{font-size:17px;line-height:1.15;min-width:0}
  #hb{gap:6px}
  header button{font-size:13px;padding:6px 10px;line-height:1.2}
  .frame{border-width:6px;border-radius:20px;padding:14px 10px;box-shadow:inset 0 0 0 4px var(--c2)}
  h2{font-size:20px;line-height:1.2}
  .rh{gap:8px;align-items:flex-start}
  .rh h2{font-size:19px}
  .coat{width:34px;height:34px}
  .mw,.alist,.rc,.grid,.tiles,.tl{grid-template-columns:minmax(0,1fr)}
  .mw>*,.map{min-width:0}
  .al{flex-direction:column;align-items:stretch;gap:10px;padding:8px}
  .al:has(.route-sheet.compact.corrected){grid-template-columns:minmax(0,1fr)}
  .al .th{width:100%;height:auto;aspect-ratio:16/10}
  .al>.rimg{width:100%;max-width:100%;height:auto;max-height:none;margin:0 auto}
  .route-sheet.compact.corrected{width:100%}
  .ab h3{font-size:17px}
  .ab p{font-size:14px}
  .flt{gap:10px}
  .fl select{min-width:0;width:100%}
  select,input[type=date],input[type=search]{max-width:100%}
  .event-layout{grid-template-columns:minmax(0,1fr)}
  .event-photo-wrap{position:static;max-width:100%;margin:0}
  .event-photo{max-height:70vh;object-fit:contain}
  .event-item{padding:12px}
  .event-item h3{font-size:17px}
  .day h3{font-size:18px}
  .pt b.n{width:26px;height:26px;flex:none}
  .pt>div{min-width:0}
  dialog{border-width:6px;border-radius:18px;width:calc(100% - 16px);max-height:90vh}
  .dg{padding:14px}
  .row2 button,.ab .row2 button{font-size:14px}
  #fab{font-size:14px;padding:7px 12px}
  .chips{gap:6px}
  .chip{font-size:13px;padding:5px 11px}
  .route-sheet:not(.compact){min-height:0;padding:12px}
}

@media (max-width:400px){
  h1{font-size:15px}
  header button{font-size:12px;padding:5px 8px}
  h2{font-size:18px}
  .rh h2{font-size:17px}
  .coat{width:28px;height:28px}
  .frame{padding:12px 8px;border-radius:16px}
  .tl{grid-template-columns:minmax(0,1fr)}
  .al .th{aspect-ratio:4/3}
}
'''
src=src.replace('</style>',css+'\n</style>',1)
open(OUTDIR+'/index.html','w',encoding='utf-8').write(src)
print('Output:',OUTDIR+'/index.html')
print('Place cards:',len(att_paths),'routes:',len(route_paths),'events:',len(events),'regions:',len(poster_by_region))
if missing_card_ids: print('Cards using embedded source-map thumbnails:',len(missing_card_ids),missing_card_ids)
print('Lowest name-match score:',round(match_min,3))
print('Total asset MB:',round(sum(os.path.getsize(os.path.join(root,f)) for root,ds,fs in os.walk(ASSET) for f in fs)/1e6,1))
