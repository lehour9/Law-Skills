"""Check and render a model-authored LawMap. No API, no external dependencies."""
import argparse, json, re
from collections import defaultdict, Counter
from pathlib import Path

VIEWS={'sequence':'有序过程','decision':'判断图','timeline':'时间轴','causal':'因果图'}
COUNTS={'sequence':'sequences','decision':'decisions','timeline':'timelines','causal':'causal_chains'}

def check(condition, msg):
    if not condition:
        raise ValueError(msg)

def nodup(pairs):
    out={}
    for k,v in pairs:
        check(k not in out,'重复字段 '+k)
        out[k]=v
    return out

def read(path):
    return json.loads(path.read_text(encoding='utf-8-sig'),object_pairs_hook=nodup)

def text(s):
    return isinstance(s,str) and bool(s.strip())

def normalize(d,extra=None):
    check(isinstance(d,dict),'根节点应为对象')
    check(d.get('version',1)==1,'只支持 LawMap v1')
    d['version']=1
    refs=d.pop('sources',{})
    check(isinstance(refs,dict) and (extra is None or isinstance(extra,dict)),'sources 应为对象')
    for key,val in (extra or {}).items():
        check(key not in refs or refs[key]==val,'来源编号冲突 '+key)
        refs[key]=val
    for k,v in refs.items():
        check(text(k) and (text(v) or (isinstance(v,dict) and text(v.get('label')) and text(v.get('text')) and not set(v)-{'label','text'})), '来源不完整 '+k)
    used,ids,targets,uncovered=set(),set(),[],[]
    patterns=defaultdict(list)
    counter=Counter()
    warnings=[]
    diagrams=[]
    def walk(n,loc,inherited=False,parent_view=None,index=0,break_allowed=False):
        check(isinstance(n,dict) and text(n.get('title')),loc+' 缺少节点标题')
        extra_keys=set(n)-{'title','id','via','tag','question','answer','note','src','view','children','links','matrix','role'}
        if n is d:
            extra_keys-={'version'}
        check(not extra_keys,loc+' 未识别字段 '+str(extra_keys))
        for key in ('id','via','tag','question','answer','note'):
            if key in n:
                check(text(n[key]),loc+' 的 '+key+' 应为非空字符串')
        if 'role' in n:
            check(n['role']=='break' and break_allowed,loc+' 断点反例只能挂在因果图第二项及以后各项的普通子列表中')
            counter['breaks']+=1
        if parent_view in ('decision','timeline') or (parent_view=='causal' and index>0):
            why={'decision':'分流条件','timeline':'时点或区间','causal':'前项作用于本项的关系'}
            check(text(n.get('via')),loc+' 请用 via 写明'+why[parent_view])
        counter['nodes']+=1
        if 'id' in n:
            check(n['id'] not in ids,loc+' 重复 id '+n['id'])
            ids.add(n['id'])
        links=n.get('links',[])
        check(isinstance(links,list),loc+' links 应为数组')
        for link in links:
            check(isinstance(link,dict) and set(link)=={'to','rel'} and text(link['to']) and text(link['rel']),loc+' 关联需 to 与 rel')
            targets.append((loc,link['to']))
        src=n.get('src',[])
        check(isinstance(src,list) and all(text(k) for k in src),loc+' src 应为编号数组')
        expanded=[]
        for k in src:
            match=re.fullmatch(r'b(\d+)\.\.b(\d+)',k)
            if match:
                lo,hi=map(int,match.groups())
                check('b'+str(lo) in refs and 'b'+str(hi) in refs and lo<=hi,loc+' 来源范围无效 '+k)
                expanded.extend(sorted((r for r in refs if re.fullmatch(r'b\d+',r) and lo<=int(r[1:])<=hi),key=lambda x:int(x[1:])))
            else:
                check(k in refs,loc+' 来源不存在 '+k)
                expanded.append(k)
        if src:
            n['src']=list(dict.fromkeys(expanded))
            used.update(expanded)
        evidence=bool(src or inherited)
        kids=n.get('children',[])
        check(isinstance(kids,list),loc+' children 应为数组')
        view=n.get('view','tree')
        check(isinstance(view,str) and (view=='tree' or view in VIEWS),loc+' view 应为 tree、sequence、decision、timeline 或 causal')
        if view!='tree':
            check(len(kids)>=2,loc+' '+VIEWS[view]+'至少需要两个直接子节点')
            counter[COUNTS[view]]+=1
            if view!='sequence' and not (view==parent_view=='decision'):
                diagrams.append({'path':loc,'title':n['title'],'view':view})
        if 'matrix' in n:
            m=n['matrix']
            check(isinstance(m,dict) and set(m)=={'columns','rows'},loc+' 表格应有 columns、rows')
            cols=m['columns']
            check(isinstance(cols,list) and len(cols)>=2 and all(text(x) for x in cols),loc+' 表头至少两列')
            check(isinstance(m['rows'],list) and m['rows'],loc+' 需要表格行')
            for row in m['rows']:
                check(isinstance(row,list) and len(row)==len(cols) and all(text(x) for x in row),loc+' 行列不匹配或有空格未说明')
            counter['matrices']+=1
        if not evidence and (not kids or 'matrix' in n or 'answer' in n):
            uncovered.append(n['title'])
        if len(n['title'])>34:
            warnings.append('标题较长，考虑把解释移入 answer 或 note：'+n['title'][:32])
        # An interruption belongs below the destination of an actual causal edge.
        accepts_break=parent_view=='causal' and index>0 and view=='tree'
        for i,k in enumerate(kids):
            walk(k,loc+'.'+str(i+1),evidence,view,i,accepts_break)
        if view in ('decision','timeline') and len({k['via'].strip() for k in kids})!=len(kids):
            warnings.append(loc+' '+VIEWS[view]+'有相同的 via，请核对条件或时间边界能否区分')
        if len(kids)>=2:
            pat=tuple(re.sub(r'^[一二三四五六七八九十\d、.（）() ]+','',c['title']) for c in kids)
            patterns[pat].append(n['title'])
        if not kids:
            counter['leaves']+=1
    walk(d,'root')
    for loc,dest in targets:
        check(dest in ids,loc+' 关联目标不存在 '+dest)
    for pat,places in patterns.items():
        if len(places)>1:
            warnings.append('相同分支见 '+ '、'.join(places[:5])+'。复核是否有共同的比较依据，若有则保留。')
    if uncovered:
        warnings.append('%d 处未关联来源，例如 '%len(uncovered)+'、'.join(uncovered[:5]))
    d['sources']={k:v for k,v in refs.items() if k in used}
    return {'counts':dict(counter),'links':len(targets),'sources':len(used),'unreferenced':[k for k in refs if k not in used],'warnings':warnings,'diagrams':diagrams}

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('data',type=Path)
    p.add_argument('--sources',type=Path)
    p.add_argument('--html',type=Path)
    p.add_argument('--json',type=Path)
    p.add_argument('--audit',type=Path)
    a=p.parse_args()
    try:
        files=[f.resolve() for f in [a.data,a.sources,a.json,a.html,a.audit] if f]
        check(len(set(files))==len(files),'输入、输出路径必须各自独立')
        for f,ext in [(a.json,'.json'),(a.audit,'.json'),(a.html,'.html')]:
            if f:
                check(f.suffix.lower()==ext,'输出扩展名应为 '+ext)
        d=read(a.data)
        report=normalize(d,read(a.sources) if a.sources else None)
        def emit(path,s):
            path.parent.mkdir(parents=True,exist_ok=True)
            path.write_text(s,encoding='utf-8')
        if a.html:
            template=(Path(__file__).resolve().parent.parent/'assets'/'map.html').read_text('utf-8')
            check(template.count('__LAW_MAP_DATA__')==1,'HTML 数据入口不唯一')
            payload=json.dumps(d,ensure_ascii=False).replace('<',r'\u003c').replace('>',r'\u003e').replace('&',r'\u0026')
            emit(a.html,template.replace('__LAW_MAP_DATA__',payload))
        if a.json:
            emit(a.json,json.dumps(d,ensure_ascii=False,indent=2))
        if a.audit:
            emit(a.audit,json.dumps(report,ensure_ascii=False,indent=2))
        unused=report.pop('unreferenced')
        report['diagrams']=len(report['diagrams'])
        print(json.dumps(report,ensure_ascii=False))
        if unused:
            print('未引用材料块',len(unused),'，请对照复核，勿为消除提醒而添加无关材料。',','.join(unused[:12]))
    except (OSError,ValueError,RecursionError) as err:
        p.error(str(err))
if __name__=='__main__':
    main()
