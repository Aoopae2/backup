#!/usr/bin/env python3
"""Минимальный статический анализатор PowerShell (без запуска PowerShell).
Проверяет: лексику (строки, here-strings, комментарии), баланс скобок, PS7-only синтаксис,
дубли функций, вызовы неопределённых локальных функций, неверные имена именованных параметров."""
import re, sys, os, json
from collections import defaultdict

class Tok:
    __slots__=('t','v','line','pos','subs')
    def __init__(s,t,v,line,pos): s.t=t;s.v=v;s.line=line;s.pos=pos;s.subs=[]
    def __repr__(s): return f'{s.t}:{s.v!r}@{s.line}'

class LexError(Exception): pass

def lex(src, i=0, end_on_paren=False, line=1):
    """Возвращает (tokens, i, line). При end_on_paren останавливается на парной ')'."""
    toks=[]; n=len(src); depth=0
    while i<n:
        c=src[i]
        if c=='\n':
            toks.append(Tok('nl','\n',line,i)); line+=1; i+=1; continue
        if c in ' \t\r': i+=1; continue
        if c=='`':  # продолжение строки / escape
            if i+1<n and src[i+1]=='\r': i+=1
            if i+1<n and src[i+1]=='\n': line+=1; i+=2; toks.append(Tok('cont','`',line,i)); continue
            i+=2; continue
        if c=='#':
            j=src.find('\n',i); j=n if j<0 else j
            toks.append(Tok('comment',src[i:j],line,i)); i=j; continue
        if c=='<' and src.startswith('<#',i):
            j=src.find('#>',i+2)
            if j<0: raise LexError(f'незакрытый блочный комментарий, строка {line}')
            line+=src.count('\n',i,j); i=j+2; continue
        if c=='@' and i+1<n and src[i+1] in '\'"' and re.match(r'@[\'"][ \t]*\r?\n',src[i:i+8]):
            q=src[i+1]; m=re.compile(r'\r?\n'+q+'@').search(src,i)
            if not m: raise LexError(f'незакрытый here-string, строка {line}')
            body=src[i:m.end()]; start=line
            line+=body.count('\n'); i=m.end()
            toks.append(Tok('here',body,start,i)); continue
        if c=="'":
            j=i+1; start=line
            while True:
                if j>=n: raise LexError(f"незакрытая строка ', строка {start}")
                if src[j]=="'":
                    if j+1<n and src[j+1]=="'": j+=2; continue
                    break
                if src[j]=='\n': line+=1
                j+=1
            toks.append(Tok('sq',src[i:j+1],start,i)); i=j+1; continue
        if c=='"':
            j=i+1; start=line; subs=[]
            while True:
                if j>=n: raise LexError(f'незакрытая строка ", строка {start}')
                ch=src[j]
                if ch=='`': 
                    if src[j+1:j+2]=='\n': line+=1
                    j+=2; continue
                if ch=='"':
                    if j+1<n and src[j+1]=='"': j+=2; continue
                    break
                if ch=='$' and src[j+1:j+2]=='(':
                    sub,j2,line=lex(src,j+2,True,line)
                    subs.append(sub); j=j2+1; continue
                if ch=='\n': line+=1
                j+=1
            t=Tok('dq',src[i:j+1],start,i); t.subs=subs; toks.append(t); i=j+1; continue
        if c in '([{':
            if c=='(': depth+=1
            toks.append(Tok('open',c,line,i)); i+=1; continue
        if c in ')]}':
            if end_on_paren and c==')':
                if depth==0: return toks,i,line
                depth-=1
            elif c==')': depth-=1
            toks.append(Tok('close',c,line,i)); i+=1; continue
        if c=='$':
            m=re.compile(r'\$(?:\{[^}]*\}|\$|\?|\^|[A-Za-z_][\w:]*|\w+)').match(src,i)
            if m:
                toks.append(Tok('var',m.group(0),line,i)); i=m.end(); continue
            toks.append(Tok('op','$',line,i)); i+=1; continue
        m=re.compile(r'-?[A-Za-z_][\w\-\.:\\/\*\?\[\]]*|\d[\w\.]*|\S').match(src,i)
        if m and not (m.group(0)[0] in '([{)]}'):
            v=m.group(0)
            # слово: не захватываем хвостовые скобки
            if v[0].isalpha() or v[0] in '-_':
                v=re.match(r'-?[A-Za-z_][\w\-\.:\\/\*\?]*',v).group(0) if re.match(r'-?[A-Za-z_]',v) else v
            toks.append(Tok('op' if (len(v)==1 and not v.isalnum() and v not in '-_') else 'word',v,line,i)); i+=len(v) if v else 1; continue
        toks.append(Tok('op',c,line,i)); i+=1
    if end_on_paren: raise LexError(f'незакрытое подвыражение $( , строка {line}')
    return toks,i,line

def flatten(toks):
    for t in toks:
        yield t
        if t.t=='dq':
            for s in t.subs:
                yield from flatten(s)

def check_balance(toks, path):
    errs=[]; st=[]
    pairs={'(' :')','[':']','{':'}'}
    for t in toks:
        if t.t=='open': st.append(t)
        elif t.t=='close':
            if not st: errs.append(f'{path}:{t.line}: лишняя {t.v}'); continue
            o=st.pop()
            if pairs[o.v]!=t.v: errs.append(f'{path}:{t.line}: {o.v}(стр.{o.line}) закрыта {t.v}')
    for o in st: errs.append(f'{path}:{o.line}: не закрыта {o.v}')
    return errs

def check_sub_balance(toks,path):
    errs=[]
    for t in toks:
        if t.t=='dq':
            for s in t.subs: errs+=check_balance(s,path)+check_sub_balance(s,path)
    return errs

PS7_PATTERNS=[
 (r'\?\?=?', 'оператор ?? / ??= (только PS 7)'),
 (r'(?<![\w\)\]\'"$])\?\.', 'оператор ?. (только PS 7)'),
 (r'&&', 'оператор && (только PS 7)'),
 (r'(?<![|])\|\|(?![|])', 'оператор || (только PS 7)'),
 (r'\bForEach-Object\s+-Parallel\b', 'ForEach-Object -Parallel (PS 7)'),
 (r'-AsHashtable\b', 'ConvertFrom-Json -AsHashtable (PS 6+)'),
 (r'-SkipCertificateCheck\b', '-SkipCertificateCheck (PS 6+)'),
 (r'\bGet-Error\b', 'Get-Error (PS 7)'),
 (r'\bJoin-String\b', 'Join-String (PS 6.2+)'),
 (r'-Encoding\s+(utf8BOM|utf8NoBOM|Oem)\b', '-Encoding utf8BOM/utf8NoBOM (PS 6+)'),
 (r'-AsByteStream\b', '-AsByteStream (PS 6+)'),
 (r'\$IsWindows\b|\$IsLinux\b|\$IsMacOS\b', '$IsWindows/$IsLinux (в PS 5.1 не существуют; Strict Mode -> ошибка)'),
 (r'\$PSStyle\b', '$PSStyle (PS 7.2+)'),
 (r'\bTest-Json\b', 'Test-Json (PS 6.1+)'),
 (r'ProcessPath', '[Environment]::ProcessPath (.NET 6+)'),
 (r'\[System\.IO\.Path\]::GetRelativePath', 'Path.GetRelativePath (.NET Core)'),
 (r'\.Split\([^)]*,\s*\[StringSplitOptions\]', 'String.Split(string, options) может отсутствовать в .NET Framework'),
 (r'-Parallel\b', '-Parallel (PS 7)'),
 (r'\bStart-ThreadJob\b', 'Start-ThreadJob (не встроен в 5.1)'),
 (r'\[Convert\]::ToHexString|\[Convert\]::FromHexString', 'Convert.ToHexString (.NET 5+)'),
 (r'\[System\.IO\.File\]::ReadAllBytesAsync|\.ReadAllTextAsync', 'Async File API (.NET Core)'),
 (r'-ThrottleLimit\b', '-ThrottleLimit (PS 7 для ForEach-Object)'),
]

def ps7_scan(toks,path):
    out=[]
    # проверяем только «кодовые» токены, не строки/комментарии
    code_by_line=defaultdict(list)
    def collect(ts):
        for t in ts:
            if t.t in ('comment','sq','here','dq'):
                if t.t=='dq':
                    for s in t.subs: collect(s)
                continue
            code_by_line[t.line].append(t.v)
    collect(toks)
    for ln,vals in sorted(code_by_line.items()):
        s=' '.join(vals)
        for pat,msg in PS7_PATTERNS:
            if re.search(pat,s): out.append(f'{path}:{ln}: {msg}')
    return out

def find_functions(toks):
    """Определения функций: имя, строка, список параметров (из param(...) тела и inline-сигнатуры)."""
    defs=[]
    ts=list(toks)
    i=0
    while i<len(ts):
        t=ts[i]
        if t.t=='word' and t.v.lower()=='function' and i+1<len(ts) and ts[i+1].t=='word':
            name=ts[i+1].v; line=t.line
            params=[]; j=i+2
            # inline: function X($a,[int]$b)
            if j<len(ts) and ts[j].t=='open' and ts[j].v=='(':
                d=0; k=j
                while k<len(ts):
                    if ts[k].t=='open' and ts[k].v=='(': d+=1
                    elif ts[k].t=='close' and ts[k].v==')':
                        d-=1
                        if d==0: break
                    elif ts[k].t=='var' and d==1: params.append(ts[k].v[1:])
                    k+=1
                j=k+1
            # ищем { и param(
            while j<len(ts) and not (ts[j].t=='open' and ts[j].v=='{'): j+=1
            k=j+1
            # пропускаем newline/comment
            while k<len(ts) and ts[k].t in ('nl','comment','cont'): k+=1
            # [CmdletBinding()] 
            while k<len(ts) and ts[k].t=='open' and ts[k].v=='[':
                d=0
                while k<len(ts):
                    if ts[k].t=='open' and ts[k].v=='[': d+=1
                    elif ts[k].t=='close' and ts[k].v==']':
                        d-=1
                        if d==0: k+=1; break
                    k+=1
                while k<len(ts) and ts[k].t in ('nl','comment'): k+=1
            if k<len(ts) and ts[k].t=='word' and ts[k].v.lower()=='param':
                k+=1
                if k<len(ts) and ts[k].t=='open':
                    d=0
                    while k<len(ts):
                        if ts[k].t=='open' and ts[k].v=='(': d+=1
                        elif ts[k].t=='close' and ts[k].v==')':
                            d-=1
                            if d==0: break
                        elif ts[k].t=='var' and d==1: params.append(ts[k].v[1:])
                        k+=1
            defs.append((name,line,params))
            i=j
        i+=1
    return defs

def check_calls(toks, path, defs_all):
    """Вызовы локальных функций с именованными параметрами, которых у функции нет."""
    errs=[]
    ts=list(toks)
    byname={}
    for name,line,params in defs_all:
        byname.setdefault(name.lower(),[]).append(params)
    for i,t in enumerate(ts):
        if t.t!='word': continue
        key=t.v.lower()
        if key not in byname: continue
        # позиция команды: начало строки/после ; | ( { = & . или после if/elseif/while ... не проверяем
        prev=ts[i-1] if i>0 else None
        if prev is not None and prev.t=='word' and prev.v.lower()=='function': continue
        if prev is not None and prev.t=='word' and prev.v.lower() in ('function','filter'): continue
        ok_prev = prev is None or prev.t in ('nl','cont') or (prev.t=='open') or (prev.t=='op' and prev.v in ';|&=.,!') or (prev.t=='word' and prev.v.lower() in ('return','else','try','do','finally'))
        if not ok_prev: continue
        # собрать аргументы до конца команды
        j=i+1; d=0; used=[]
        while j<len(ts):
            u=ts[j]
            if u.t in ('nl',) and d==0: break
            if u.t=='open': d+=1
            elif u.t=='close':
                if d==0: break
                d-=1
            elif u.t=='op' and u.v in ';|' and d==0: break
            elif d==0 and u.t=='word' and re.match(r'^-[A-Za-z]\w*:?$',u.v):
                used.append((u.v.lstrip('-').rstrip(':'),u.line))
            j+=1
        paramsets=byname[key]
        # кандидаты: любой набор определений с этим именем
        for pname,pl in used:
            if pname.lower() in ('verbose','debug','erroraction','warningaction','errorvariable','warningvariable','outvariable','outbuffer','pipelinevariable','informationaction','informationvariable'): continue
            good=False
            for ps in paramsets:
                low=[p.lower() for p in ps]
                if pname.lower() in low or any(p.startswith(pname.lower()) for p in low): good=True
            if not good:
                errs.append(f'{path}:{pl}: вызов {t.v}: нет параметра -{pname} (есть: {", ".join(paramsets[0])})')
    return errs


KNOWN=set('''add-member add-type clear-variable compare-object convertfrom-json convertfrom-securestring convertto-json convertto-securestring convertto-xml copy-item export-clixml foreach-object format-list format-table get-childitem get-command get-content get-date get-filehash get-item get-itemproperty get-location get-process get-random get-service get-wmiobject get-scheduledtask get-scheduledtaskinfo group-object import-clixml invoke-restmethod invoke-webrequest invoke-expression join-path measure-object move-item new-item new-object new-psdrive new-scheduledtaskaction new-scheduledtaskprincipal new-scheduledtasksettingsset new-scheduledtasktrigger new-timespan out-file out-null out-string read-host register-scheduledtask remove-item remove-psdrive rename-item resolve-path select-object select-string set-content set-itemproperty set-strictmode sort-object split-path start-process start-scheduledtask start-sleep stop-process stop-scheduledtask test-path unblock-file unregister-scheduledtask where-object write-error write-host write-output write-verbose write-warning get-variable set-variable remove-variable get-member get-help import-module get-credential start-job wait-job receive-job remove-job get-job stop-job get-culture get-unique tee-object out-default new-guid get-acl set-acl get-wmiobject set-scheduledtask enable-scheduledtask disable-scheduledtask get-netadapter test-connection resolve-dnsname get-itempropertyvalue convertto-html get-eventlog start-transcript stop-transcript get-hotfix get-psdrive get-cimInstance'''.split())
def check_script_vars(toks,path):
    assigned=set(); used=defaultdict(list)
    ts=list(flatten(toks))
    for i,t in enumerate(ts):
        if t.t=='var' and t.v.lower().startswith('$script:'):
            nm=t.v[8:].lower()
            nxt=ts[i+1] if i+1<len(ts) else None; nx2=ts[i+2] if i+2<len(ts) else None
            if nxt is not None and ((nxt.t=='op' and nxt.v=='=') or (nxt.t=='op' and nxt.v in '+-*/' and nx2 is not None and nx2.v=='=') or (nxt.v in ('++','--')) or (nxt.v in ('+','-') and nx2 is not None and nx2.v == nxt.v)): assigned.add(nm)
            else:
                prev=ts[i-1] if i>0 else None
                used[nm].append(t.line)
    # прочие способы присваивания: [type]$Script:x = ..., foreach ($Script:x in ...), -OutVariable, param
    out=[]
    txt=open(path,encoding='utf-8-sig').read()
    for nm,lines in used.items():
        if nm in assigned: continue
        if re.search(r'\$script:'+re.escape(nm)+r'\s*(\+|-)?=',txt,re.I): continue
        out.append(f'{path}:{lines[0]}: $Script:{nm} читается, но нигде не присваивается (в Strict Mode — ошибка)')
    return out

def unknown_cmds(toks,path,defs):
    names={n.lower() for n,_,_ in defs}
    out=[]; ts=list(flatten(toks)); seen=set()
    for i,t in enumerate(ts):
        if t.t!='word' or not re.match(r'^[A-Za-z]+-[A-Za-z]+$',t.v): continue
        k=t.v.lower()
        if k in names or k in KNOWN or k in seen: continue
        prev=ts[i-1] if i>0 else None
        if prev is not None and not (prev.t in ('nl','cont','open') or (prev.t=='op' and prev.v in ';|&=.{(') or (prev.t=='word' and prev.v.lower() in ('return','else','try','do','finally','function'))): continue
        seen.add(k); out.append(f'{path}:{t.line}: неизвестная команда {t.v} (не определена и не в списке стандартных)')
    return out

def main(paths):
    allerr=[]; alldefs=[]; per={}
    for p in paths:
        src=open(p,encoding='utf-8-sig').read()
        try:
            toks,_,_=lex(src)
        except LexError as e:
            allerr.append(f'{p}: ЛЕКСИЧЕСКАЯ ОШИБКА: {e}'); continue
        per[p]=toks
        allerr+=check_balance(toks,p)
        allerr+=check_sub_balance(toks,p)
        alldefs+= [(n,l,pp,p) for n,l,pp in find_functions(flatten(toks))]
    # Дубли: отдельные .ps1 запускаются в изолированных процессах, поэтому
    # совпадение имён между ними само по себе не является конфликтом. Проверяем
    # одну область видимости: один файл плюс файлы, явно dot-source'нутые им.
    normalized={os.path.normcase(os.path.abspath(p)):p for p in paths}
    parent={k:k for k in normalized}
    def root(k):
        while parent[k]!=k:
            parent[k]=parent[parent[k]]; k=parent[k]
        return k
    def union(a,b):
        ra,rb=root(a),root(b)
        if ra!=rb: parent[rb]=ra
    for p in paths:
        abs_p=os.path.normcase(os.path.abspath(p))
        try: source=open(p,encoding='utf-8-sig').read()
        except OSError: continue
        pattern = r"(?im)^\s*\.\s*\(?\s*Join-Path\s+\$PSScriptRoot\s+'([^']+\.ps1)'"
        for m in re.finditer(pattern,source):
            target_path=m.group(1).replace('\\',os.sep).replace('/',os.sep)
            target=os.path.normcase(os.path.abspath(os.path.join(os.path.dirname(p),target_path)))
            if target in normalized: union(abs_p,target)
    seen=defaultdict(list)
    for n,l,pp,p in alldefs: seen[n.lower()].append((p,l))
    for n,locs in seen.items():
        groups=defaultdict(list)
        for file,line in locs: groups[root(os.path.normcase(os.path.abspath(file)))].append((file,line))
        for same_scope in groups.values():
            if len(same_scope)>1:
                files={os.path.basename(x[0]) for x in same_scope}
                note=' (в связанных dot-source файлах)' if len(files)>1 else ' (в одном файле!)'
                allerr.append(f'ДУБЛЬ функции {n}: '+', '.join(f'{os.path.basename(a)}:{b}' for a,b in same_scope)+note)
    defs3=[(n,l,pp) for n,l,pp,p in alldefs]
    for p,toks in per.items():
        allerr+=ps7_scan(toks,p)
        def lists(ts):
            yield ts
            for t in ts:
                if t.t=='dq':
                    for sub in t.subs: yield from lists(sub)
        for L in lists(toks): allerr+=check_calls(L,p,defs3)
        # Тесты загружают функции и переменные через AST/Invoke-Expression из
        # соседних файлов; анализ одного файла не видит такие runtime-импорты.
        if os.path.basename(os.path.dirname(os.path.abspath(p))).lower() != 'tests':
            allerr+=check_script_vars(toks,p)
        allerr+=unknown_cmds(toks,p,defs3)
    for e in allerr: print(e)
    print(f'--- файлов: {len(paths)}, функций: {len(alldefs)}, замечаний: {len(allerr)}')
    return 1 if allerr else 0

if __name__=='__main__':
    sys.exit(main(sys.argv[1:]))
