#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將英文公告切回舊 WordPress 既有的 70 則正式英文公告。中文公告原檔不變。"""
from pathlib import Path
from datetime import datetime
import json, hashlib, shutil, subprocess, sys, re

ROOT=Path(__file__).resolve().parent
APP=ROOT/'app.js'
VERSION=ROOT/'app-version.txt'
TARGET=ROOT/'news_en.json'
SOURCE=ROOT/'舊系網正式英文公告70則_news_en.json'
TAG='/* NCU_OLD_SITE_ENGLISH_NEWS_70_ONLY_V1 */'
OLD='  const rows = parseNewsSheet(ws);'
NEW='''  /* NCU_OLD_SITE_ENGLISH_NEWS_70_ONLY_V1 */
  const allNewsRows = parseNewsSheet(ws);
  /* 英文版僅顯示舊站曾正式發布英文版本的文章：55 則中文原文配對 + 15 則原生英文。 */
  const rows = LANG === 'en'
    ? allNewsRows.filter(r => Object.prototype.hasOwnProperty.call(NEWS_EN_DATA, String(r.wpid)))
    : allNewsRows;'''

def sha(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()

def main():
    for p in (APP,VERSION,SOURCE):
        if not p.is_file(): raise RuntimeError('找不到 '+p.name+'，請把工具與 JSON 放進網站根目錄')
    data=json.loads(SOURCE.read_text(encoding='utf-8-sig'))
    if len(data)!=70 or not isinstance(data,dict):
        raise RuntimeError('來源不是 70 則公告，停止更新')
    if not all(str(k).isdigit() and isinstance(v,dict) and isinstance(v.get('title'),str) and isinstance(v.get('body'),str) for k,v in data.items()):
        raise RuntimeError('JSON 結構不正確')
    src=APP.read_text(encoding='utf-8')
    # 只支援前面成功安裝的中英公告讀取架構，若檔案版本不同，寧可停止。
    if '/* NCU_NEWS_EN_JSON_V1 */' not in src or 'async function renderNews(area, sheets, sheetName)' not in src:
        raise RuntimeError('目前 app.js 尚未安裝英文 JSON 讀取功能；停止，請上傳 app.js 供確認')
    if 'function translatedNewsRow(row)' not in src or 'await loadEnglishNews();' not in src:
        raise RuntimeError('找不到英文公告翻譯流程，停止修改')
    if TAG in src:
        updated=src
        print('已經安裝舊站 70 則英文公告的過濾功能，不重複修改 app.js。')
    else:
        if src.count(OLD)!=1: raise RuntimeError('公告列表定位不符合預期，停止修改')
        updated=src.replace(OLD,NEW,1)
    # 必須使用舊站內文；如果舊站公告本身只有標題，留空而非意外退回中文版內文
    old='body: en.body ? String(en.body) : row.body,'
    new="body: Object.prototype.hasOwnProperty.call(en, 'body') ? String(en.body) : row.body,"
    if old in updated: updated=updated.replace(old,new,1)
    elif new not in updated: raise RuntimeError('無法確認英文內文套用位置，停止修改')
    ver_raw=VERSION.read_text(encoding='utf-8').strip()
    ver_obj=None
    if ver_raw.startswith('{'):
        ver_obj=json.loads(ver_raw)
        if ver_obj.get('file','app.js')!='app.js': raise RuntimeError('版本檔未指向 app.js，停止')
    stamp=datetime.now().strftime('%Y%m%d_%H%M%S')
    node=shutil.which('node')
    if node:
        temp=ROOT/('_check_old_en_'+stamp+'.js')
        try:
            temp.write_text(updated,encoding='utf-8')
            r=subprocess.run([node,'--check',str(temp)],capture_output=True,text=True)
            if r.returncode: raise RuntimeError('JavaScript 語法驗證失敗：'+r.stderr[:700])
        finally: temp.unlink(missing_ok=True)
    else:
        print('注意：找不到 node，略過 JavaScript 語法檢查；已確認定位標記。')
    # 先建立備份，所有驗證通過才替換。
    for p in (APP,VERSION,TARGET):
        if p.exists():
            dest=ROOT/(p.name+'.before_old_en_70_'+stamp+'.bak')
            shutil.copy2(p,dest)
            print('備份：',dest.name)
    tmp=ROOT/('news_en.json.new_'+stamp+'.tmp')
    tmp.write_text(json.dumps(data,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    try:
        if updated!=src: APP.write_text(updated,encoding='utf-8')
        tmp.replace(TARGET)
        new_ver='2026-12-06-old-official-english-70-'+stamp
        if ver_obj is not None:
            if 'v' in ver_obj: ver_obj['v']=new_ver
            elif 'version' in ver_obj: ver_obj['version']=new_ver
            else: raise RuntimeError('版本 JSON 未含 v/version；請回報')
            VERSION.write_text(json.dumps(ver_obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
        else:
            VERSION.write_text(new_ver+'\n',encoding='utf-8')
    except Exception:
        for p in (APP,VERSION,TARGET):
            backup=ROOT/(p.name+'.before_old_en_70_'+stamp+'.bak')
            if backup.exists(): shutil.copy2(backup,p)
        raise
    print('\n完成：英文公告改為舊系網正式英文版 70 則。')
    print('其中 55 則原本有中文翻譯配對、15 則為獨立英文公告。')
    print('英文版只列出舊站有英文原文的公告；其餘中文公告仍保留於中文版。')
    print('news_en.json SHA-256：',sha(TARGET))
    print('app.js SHA-256：',sha(APP))
    print('未修改 news.xlsx、其他 Excel、Logo、研究成果或任何附件。')
    print('本機測試：http://127.0.0.1:8000/#en/news/news')
    print('若看見舊畫面，使用 Chrome 無痕視窗再測試。')

if __name__=='__main__':
    try: main()
    except Exception as e: sys.exit('已停止，未完成套用：'+str(e))
