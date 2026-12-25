#!/usr/bin/env python3
"""TF2 craft-hat tracker: refresh Valve schema and verify the owner's maker's mark.

Usage (Python 3.9+, no third-party packages):
    STEAM_ID64=your_id STEAM_API_KEY=your_key python tf2_sync.py
    Set STEAM_ID64 and STEAM_API_KEY in .env next to this script.
    python tf2_sync.py --schema-json schema.json --inventory-json player_items.json

Outputs (UTF-8 CSV suitable for Excel and machine-readable JSON):
    tf2_verified_catalog.csv
    tf2_verified_catalog.json

Your Steam API key is used only for HTTPS calls, never saved in generated files.
"""
import argparse
import csv
import json
import os
import sys
import time
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

CLASSES = ['Scout','Soldier','Pyro','Demoman','Heavy','Engineer','Medic','Sniper','Spy']
CATEGORIES = ['Multi-class','All-class',*CLASSES]
API = 'https://api.steampowered.com/IEconItems_440'

def name_key(name):
    name = str(name or '').strip().replace('’',"'").lower()
    if name.startswith('the '): name = name[4:]
    return ''.join(c for c in unicodedata.normalize('NFKD',name) if not unicodedata.combining(c)).replace('  ',' ')

def as_int(value):
    try: return int(value)
    except (ValueError,TypeError): return None

def fetch_json(endpoint, params):
    url = API + '/' + endpoint + '/v1/?' + urlencode(params)
    for retry in range(4):
        try:
            with urlopen(Request(url,headers={'User-Agent':'TF2-Craft-Checklist/1.0'}),timeout=35) as response:
                return json.load(response)
        except HTTPError as ex:
            if ex.code not in (429,500,502,503,504) or retry == 3:
                raise RuntimeError(f'{endpoint}: HTTP {ex.code} (проверьте Steam API key / статус API)') from ex
        except (URLError,TimeoutError) as ex:
            if retry == 3: raise RuntimeError(f'{endpoint}: нет соединения со Steam API: {ex}') from ex
        time.sleep(2 ** retry)

def get_schema(key):
    start=0
    all_items=[]
    visited=set()
    while True:
        params={'key':key,'language':'en','start':start}
        resp=fetch_json('GetSchemaItems',params).get('result',{})
        if as_int(resp.get('status')) not in (None,1):
            raise RuntimeError(f'GetSchemaItems: status={resp.get("status")}')
        chunk=resp.get('items',[])
        all_items.extend(chunk)
        nxt=as_int(resp.get('next'))
        if not nxt or nxt in visited or not chunk: break
        visited.add(nxt)
        start=nxt
        time.sleep(.2)
    if len(all_items)<500: raise RuntimeError(f'GetSchemaItems вернул всего {len(all_items)} предметов — ответ неполный')
    return all_items

def get_player_items(key, steam_id64):
    resp=fetch_json('GetPlayerItems',{'key':key,'steamid':str(steam_id64)}).get('result',{})
    if as_int(resp.get('status')) != 1:
        raise RuntimeError('GetPlayerItems вернул статус '+str(resp.get('status'))+' — инвентарь не доступен' + '; Steam response: ' + json.dumps(resp, ensure_ascii=False))
    if not isinstance(resp.get('items'),list): raise RuntimeError('GetPlayerItems: отсутствует массив items')
    return resp['items']

def load_items(path, is_schema):
    raw=json.loads(Path(path).read_text(encoding='utf-8'))
    if isinstance(raw,list): return raw
    result=raw.get('result',raw) if isinstance(raw,dict) else {}
    vals=result.get('items',[])
    if not isinstance(vals,list): raise ValueError(f'В {path} отсутствует массив items')
    return vals

def category_for(schema_item, fallback):
    if fallback: return fallback
    classes={str(x).strip().lower() for x in schema_item.get('used_by_classes',[]) or []}
    if 'all' in classes or len(classes)==9: return 'All-class'
    if 'multi' in classes or len(classes)>1: return 'Multi-class'
    if len(classes)==1:
        candidate=next(iter(classes))
        for key in CLASSES:
            if key.lower()==candidate:return key
    return 'Unknown class'

def check_maker(item, account_id):
    for attr in item.get('attributes',[]) or []:
        if as_int(attr.get('defindex'))!=228: continue
        v=as_int(attr.get('value'))
        if v is not None and (v & 0xFFFFFFFF)==account_id: return True
    return False

def process(schema, owned, catalog, account_id):
    baseline_by_key={name_key(o['name']):o for o in catalog['items']}
    live_by_key=defaultdict(list)
    hats=set()
    for obj in schema:
        name=obj.get('item_name') or obj.get('name')
        idx=as_int(obj.get('defindex'))
        if not name or idx is None: continue
        key=name_key(name)
        live_by_key[key].append(obj)
        if obj.get('craft_class')=='hat': hats.add(key)
    # Keep the 5 special-recipe cosmetics in addition to the actual current
    # craft_class=hat set. If the live schema has more hats, include them.
    keys=set(hats)
    keys.update(key for key,obj in baseline_by_key.items() if obj.get('recipe')=='Особый рецепт')
    # Preserve baseline hats only if the schema does not know their craftability:
    # show unverified rather than silently treating them as absent.
    missing_baseline=[obj for key,obj in baseline_by_key.items() if key not in keys]
    if len(hats)<500:
        raise RuntimeError(f'Из схемы выделено только {len(hats)} craft_class=hat: проверьте полноту GetSchemaItems')
    keys.update(baseline_by_key)  # allows explicit reconciliation if schema differs
    owned_by_def=defaultdict(list)
    for item in owned:
        idx=as_int(item.get('defindex'))
        if idx is not None: owned_by_def[idx].append(item)
    rows=[]
    for key in keys:
        baseline=baseline_by_key.get(key,{})
        objects=live_by_key.get(key,[])
        schema_item=objects[0] if objects else {}
        category=category_for(schema_item,baseline.get('category'))
        canonical=baseline.get('name') or schema_item.get('item_name') or schema_item.get('name')
        defs=sorted(set(as_int(s['defindex']) for s in objects if as_int(s.get('defindex')) is not None))
        found=[o for d in defs for o in owned_by_def[d] if check_maker(o, account_id)]
        complete=bool(defs)
        # No defindex is not a negative result: avoid false unchecked flags.
        status='☑ Скрафтил' if found else ('☐ Не скрафтил' if complete else '☐ Не проверено')
        rows.append({
            'Категория':category,'Название':canonical,'Скрафтил я?':status,
            'Defindex':', '.join(map(str,defs)),
            'Мои Asset IDs':', '.join(str(x.get('id','')) for x in found),
            'Crafter AccountID':str(account_id) if found else '',
            'Способ':baseline.get('recipe') or 'Стандартная ковка',
            'Подтверждение':'атрибут 228 совпал' if found else ('не найден в полном инвентаре' if complete else 'нет defindex в схеме'),
        })
    rank={name:index for index,name in enumerate(CATEGORIES)}
    rows.sort(key=lambda o:(rank.get(o['Категория'],999),o['Название'].casefold()))
    return rows,missing_baseline,len(hats)

def default_env_value(variable):
    key = os.environ.get(variable, '').strip()
    if key:
        return key
    env_path = Path(__file__).with_name('.env')
    if not env_path.is_file():
        return ''
    for line in env_path.read_text(encoding='utf-8-sig').splitlines():
        line = line.strip()
        if line.startswith('export '):
            line = line[7:].lstrip()
        name, separator, value = line.partition('=')
        if separator and name.strip() == variable:
            value = value.strip()
            if value.startswith(('"', "'")):
                quote = value[0]
                end = value.find(quote, 1)
                if end == -1:
                    raise ValueError(f'Unclosed quote for {variable} in .env')
                return value[1:end].strip()
            return value.split('#', 1)[0].strip()
    return ''

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--api-key',default='',help='лучше указать через переменную окружения STEAM_API_KEY')
    parser.add_argument('--schema-json',help='вместо сети взять сохранённый ответ GetSchemaItems (полный массив)')
    parser.add_argument('--inventory-json',help='вместо сети взять сохранённый ответ GetPlayerItems')
    parser.add_argument('--catalog',default=str(Path(__file__).with_name('tf2_craft_catalog.json')))
    parser.add_argument('--output-dir',default='.')
    args=parser.parse_args()
    try:
        if not args.api_key:
            args.api_key = default_env_value('STEAM_API_KEY')
        steam_id_text = default_env_value('STEAM_ID64')
        if not steam_id_text or not steam_id_text.isascii() or not steam_id_text.isdecimal():
            parser.error('Set STEAM_ID64 to your numeric SteamID64 in .env or the environment')
        steam_id64 = int(steam_id_text)
        account_id = steam_id64 - 76561197960265728
        if not 0 < account_id <= 0xFFFFFFFF:
            parser.error('STEAM_ID64 must be an individual SteamID64 (17 digits)')
    except (OSError, ValueError) as error:
        parser.error(str(error))
    if not args.api_key and (not args.schema_json or not args.inventory_json):
        parser.error('Нужен STEAM_API_KEY или оба параметра --schema-json и --inventory-json')
    try:
        base=json.loads(Path(args.catalog).read_text(encoding='utf-8'))
        schema=load_items(args.schema_json,True) if args.schema_json else get_schema(args.api_key)
        items=load_items(args.inventory_json,False) if args.inventory_json else get_player_items(args.api_key, steam_id64)
        if not items: raise RuntimeError('Инвентарь пуст: проверьте доступность и SteamID')
        rows,unmatched,hat_count=process(schema,items,base,account_id)
        dst=Path(args.output_dir)
        dst.mkdir(parents=True,exist_ok=True)
        with (dst/'tf2_verified_catalog.csv').open('w',encoding='utf-8-sig',newline='') as fp:
            writer=csv.DictWriter(fp,fieldnames=list(rows[0]))
            writer.writeheader()
            writer.writerows(rows)
        result={'steamid64':str(steam_id64),'accountid':account_id,
                'source':'Steam GetSchemaItems and GetPlayerItems','inventory_items':len(items),
                'schema_craft_class_hat_count':hat_count,'items':rows,
                'baseline_names_not_in_live_crafting_pool':[o['name'] for o in unmatched]}
        (dst/'tf2_verified_catalog.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
        counts=Counter(row['Скрафтил я?'] for row in rows)
        print('SteamID64:',steam_id64,'AccountID:',account_id)
        print('В инвентаре:',len(items),'Всего крафтовых наименований:',len(rows),'Из схемы craft_class=hat:',hat_count)
        print('Отметки:',dict(counts))
        print('Готово: tf2_verified_catalog.csv и tf2_verified_catalog.json')
        if unmatched:print('Важно: названий из прежнего каталога без craft_class=hat:',len(unmatched))
    except (RuntimeError,ValueError,KeyError,OSError,HTTPError,URLError) as e:
        print('Ошибка:',e,file=sys.stderr)
        sys.exit(1)

if __name__=='__main__':main()
