import io
from collections import defaultdict
from datetime import datetime, date
from zoneinfo import ZoneInfo
from decimal import Decimal, InvalidOperation
import openpyxl
import pandas as pd

HEADERS=['출고구분','수주일자','납품일자','발주처코드','배송코드','상품코드','UNIT수량','UNIT단가','금       액','부  가   세','LOT','Invoice NO.']
CENTERS={'경산센터':81032980,'양지센터':86101126,'양지온라인센터':86101125}
def txt(v):
    if v is None: return ''
    if isinstance(v,float) and v.is_integer(): return str(int(v))
    return str(v).strip()
def center(v): return txt(v).split(']')[-1].replace(' ','')
def number(v):
    try:
        n=Decimal(txt(v).replace(',',''))
        return n if n.is_finite() and n>=0 else None
    except (InvalidOperation,ValueError): return None
def integer(v):
    n=number(v)
    return int(n) if n is not None and n==int(n) else None
def day(v):
    if isinstance(v,datetime): return v.date()
    if isinstance(v,date): return v
    for fmt in ('%Y%m%d','%Y-%m-%d','%Y/%m/%d','%Y.%m.%d'):
        try: return datetime.strptime(txt(v),fmt).date()
        except ValueError: pass
    return None

def rows(data, sheet=None):
    w=openpyxl.load_workbook(io.BytesIO(data),data_only=True,read_only=True)
    try: return list((w[sheet] if sheet else w.active).values)
    finally: w.close()

def load_mapping(data):
    r=rows(data,'제품명')
    return pd.DataFrame([(txt(x[0]),txt(x[2])) for x in r[1:] if txt(x[0]) and txt(x[2])],columns=['바코드','ME CODE']).drop_duplicates()

def pivot(data):
    w=openpyxl.load_workbook(io.BytesIO(data),data_only=True,read_only=True)
    try: r=list((w['RAW'] if 'RAW' in w.sheetnames else w.active).values)
    finally: w.close()
    if r[0][3]=='상품' and r[0][6]=='화주LOT' and r[1][27]=='환산': idx=(3,4,6,13,17,27)
    elif r[1][0]=='상품코드' and r[1][22]=='환산': idx=(0,1,3,8,12,22)
    else: raise ValueError('일일재고 RAW 열 구조를 확인해주세요.')
    groups=defaultdict(int)
    for x in r[2:]:
        code,name,lot,exp,box,q=[x[i] for i in idx]; q=integer(q)
        if not txt(code) or txt(code) in ('합계','총합계') or not q: continue
        groups[(txt(code),txt(name),txt(lot),day(exp),integer(box))]+=q
    return [(a,b,c,d,e,q) for (a,b,c,d,e),q in sorted(groups.items(),key=lambda x:tuple(str(v) for v in x[0]))]

def calculate(order_data,stock_data,mapping_df,delivery,today):
        raw=rows(order_data)
        if [txt(raw[0][i]).replace('\n','') for i in (3,7,8,13,14,19)]!=['발주일자','센터','상품코드','발주수량(EA)','BOX입수','원단가']: raise ValueError('1차 발주서 열 구조 확인 필요')
        mapping=defaultdict(set)
        for barcode,code in mapping_df[['바코드','ME CODE']].itertuples(index=False,name=None):
            if txt(barcode) and txt(code): mapping[txt(barcode)].add(txt(code))
        centers={c:{v} for c,v in CENTERS.items()}
        stockrows=pivot(stock_data)
        stocks=defaultdict(list)
        for i,r in enumerate(stockrows,1):
            code,name,lot,exp,box,q=r
            if lot and exp and not lot.startswith('#'):
                stocks[code].append(dict(row=i,lot=lot,exp=exp,qty=q,remain=q))
        results=[]; sales=[]; updates={}
        for i,r in enumerate(raw[1:],2):
            if not txt(r[5]) and not txt(r[8]): continue
            barcode=txt(r[8]); name=txt(r[9]); c=center(r[7]); order=integer(r[13]); box=integer(r[14]); price=number(r[19]); ordered=day(r[3]); codes=mapping[barcode]; code=next(iter(codes)) if len(codes)==1 else ''
            dc=centers.get(c,set()); ship=next(iter(dc)) if len(dc)==1 else None
            errors=[]
            if not code: errors.append('상품코드 매핑 누락/중복')
            if ship is None or (c in CENTERS and ship!=CENTERS[c]): errors.append('배송코드 확인 필요')
            if order is None or not box or not ordered or price is None: errors.append('발주일/수량/입수/단가 확인 필요')
            if ordered and delivery<ordered: errors.append('납품일이 발주일보다 빠름')
            selected=None; qty=0; reason=''; status='확인 필요'
            if errors: reason=' / '.join(errors)
            elif order==0: status='발주수량0'
            else:
                candidates=stocks[code]; valid=[s for s in candidates if (s['exp']-ordered).days>=545]; available=[s for s in valid if s['remain']>0]
                def capacity(s): return min(order,s['remain'])//box*box
                if available:
                    selected=min(available,key=lambda s:(-capacity(s),s['exp'],s['row']))
                    qty=capacity(selected)
                    if not qty: selected=None
                if qty==order: status='정상납품'
                elif qty>0: status='부분납품'; reason='단일 재고 행 부족 / Box 단위 제한' if order%box else '단일 재고 행 재고 부족'
                else:
                    status='미납'
                    if not candidates: reason='현재고 없음 또는 LOT/유효일자 데이터 없음'
                    elif not valid: reason='유통기한 545일 미충족'
                    elif not available: reason='재고 부족 또는 선행 발주 배정 완료'
                    else: reason='Box 단위 재고 부족' if order>=box else '발주수량이 1 Box 미만'
            before=selected['remain'] if selected else None
            if selected: selected['remain']-=qty
            exp=selected['exp'] if selected else None; lot=selected['lot'] if selected else ''
            results.append({'납품상태':status,'미납 사유':reason,'배송센터':c,'상품코드':code,'상품명':name,'발주수량(EA)':order,'납품예정수량(EA)':qty,'미납수량(EA)':order-qty if order is not None and not errors else None,'입수량':box,'납품 Box':qty//box if box else None,'LOT':lot,'유효일자':exp.isoformat() if exp else '', '잔여 유통기한(일)':(exp-ordered).days if exp else None,'LOT 재고(EA)':before,'납품 후 LOT 재고(EA)':selected['remain'] if selected else None,'자동 피벗 행':selected['row'] if selected else None,'발주서 행':i})
            if not errors: updates[i]=(qty,exp)
            if qty:
                amount=price*qty
                sales.append([0,int(today.strftime('%Y%m%d')),int(delivery.strftime('%Y%m%d')),86100000,ship,code,qty,float(price),float(amount),int(amount/10),lot,None])
        return results,sales,updates,raw,stockrows

def order_preview(results,raw,delivery,today):
    preview=[]
    for r in results:
        source=raw[r['발주서 행']-1]
        price=number(source[19]); qty=r['납품예정수량(EA)']; amount=price*qty if price is not None else None
        preview.append([r['납품상태'],r['미납 사유'],r['발주수량(EA)'],r['미납수량(EA)'],0,int(today.strftime('%Y%m%d')),int(delivery.strftime('%Y%m%d')),86100000,CENTERS.get(r['배송센터']),r['상품코드'],qty,float(price) if price is not None else None,float(amount) if amount is not None else None,int(amount/10) if amount is not None else None,r['LOT'],''])
    return pd.DataFrame(preview,columns=['납품상태','미납 사유','발주수량(EA)','미납수량(EA)']+HEADERS)

def export_sales(sales):
    w=openpyxl.Workbook(); s=w.active; s.title='Sheet1'; s.append(HEADERS)
    for r in sales: s.append(r)
    for col,width in zip('ABCDEFGHIJKL',[12,13,13,15,15,20,13,13,16,14,18,18]): s.column_dimensions[col].width=width
    b=io.BytesIO(); w.save(b); return b.getvalue()
def export_reply(data,raw,updates,delivery):
    w=openpyxl.load_workbook(io.BytesIO(data)); sh=w.active
    if tuple(c.value for c in sh[1][:11])!=('전표','전표상세','입고예정일','센터','상품코드','상품명','입력수량(BOX)','발주수량(EA)','납품예정수량','제조일자','유통기한'): raise ValueError('2차 발주서 열 구조 확인 필요')
    def key(v,c,b,q,d): return (txt(v),txt(c),txt(b),integer(q),day(d))
    source=defaultdict(list)
    for i in updates:
        r=raw[i-1]; c=txt(r[7]).split(']')[0].lstrip('[')
        source[key(r[5],c,r[8],r[13],r[4])].append(i)
    used=set()
    for r in sh.iter_rows(min_row=2):
        v=[c.value for c in r]
        if not txt(v[0]) or txt(v[0]).startswith('Total Count'): continue
        k=key(v[0],v[3],v[4],v[7],v[2]); candidates=source.get(k,[])
        if len(candidates)!=1 or candidates[0] in used: raise ValueError(f'2차 발주서 {r[0].row}행 매칭 불일치 또는 중복')
        i=candidates[0]; used.add(i); q,exp=updates[i]
        r[8].value=q; r[9].value=None; r[10].value=exp.strftime('%Y%m%d') if exp else None
    if used!=set(updates): raise ValueError('1차/2차 발주서의 발주 건수가 일치하지 않습니다.')
    # Selected delivery date applies to sales only; reply retains original date.
    b=io.BytesIO(); w.save(b); return b.getvalue()

def pivot_excel(stock):
    w=openpyxl.Workbook(); sh=w.active; sh.title='자동 피벗'; sh.append(['상품코드','상품명','화주LOT','유효일자','입수량(BOX)','합계 : 환산'])
    for r in stock: sh.append(r)
    b=io.BytesIO(); w.save(b); return b.getvalue()

def main():
    import streamlit as st
    st.set_page_config(page_title='올리브영 발주 및 수주 자동화',layout='wide')
    st.title('올리브영 발주 및 수주 자동화')
    st.subheader('01. 납품일자 선택 및 원본파일 업로드')
    today=datetime.now(ZoneInfo('Asia/Seoul')).date()
    a,b=st.columns(2); a.metric('수주일자',today.isoformat()); delivery=b.date_input('납품일자',value=None)
    st.caption('정기 납품: 월 양지·양지온라인 / 수 양지·양지온라인·경산 / 금 경산. 비정기 납품일도 선택 가능합니다.')
    f=st.file_uploader('올리브영 1차 발주서',type=['xlsx'])
    stock=st.file_uploader('TPL 일일재고 RAW',type=['xlsx'])
    reply=st.file_uploader('올리브영 2차 발주서',type=['xlsx'])
    with st.expander('상품코드 매핑 관리',expanded='mapping' not in st.session_state):
        import json
        from urllib.request import Request,urlopen
        def db(method,payload=None):
            url=st.secrets['SUPABASE_URL'].rstrip('/')+'/rest/v1/oy_mapping?'+('select=payload&id=eq.1' if method=='GET' else 'on_conflict=id')
            key=st.secrets['SUPABASE_KEY']; req=Request(url,data=json.dumps(payload).encode() if payload is not None else None,headers={'apikey':key,'Authorization':'Bearer '+key,'Content-Type':'application/json','Prefer':'resolution=merge-duplicates'},method=method)
            with urlopen(req,timeout=15) as res: return json.loads(res.read() or b'[]')
        if 'mapping' not in st.session_state:
            st.session_state.mapping=pd.DataFrame(columns=['바코드','ME CODE'])
            try:
                saved=db('GET');
                if saved: st.session_state.mapping=pd.DataFrame(saved[0]['payload'],columns=['바코드','ME CODE'])
            except Exception: st.caption('DB 미연결: 매핑 파일 등록 후 사용 가능합니다.')
        mf=st.file_uploader('최초 등록: 기존 올리브영 서식파일 또는 저장한 매핑 CSV',type=['xlsx','csv'])
        if mf and st.button('매핑 불러오기'):
            try: st.session_state.mapping=load_mapping(mf.getvalue()) if mf.name.endswith('.xlsx') else pd.read_csv(io.BytesIO(mf.getvalue()),dtype=str).fillna(''); st.session_state.pop('mapping_editor',None)
            except Exception as e: st.error(str(e))
        edited=st.data_editor(st.session_state.mapping,num_rows='dynamic',hide_index=True,key='mapping_editor')
        if st.button('매핑 변경 적용 및 DB 저장'):
            st.session_state.mapping=edited.fillna('').astype(str)
            try: db('POST',[{'id':1,'payload':st.session_state.mapping.to_dict('records')}]); st.success('DB 저장 완료')
            except Exception: st.warning('현재 세션에만 적용되었습니다. CSV를 저장하거나 DB 설정을 확인하세요.')
        st.download_button('매핑 CSV 백업',st.session_state.mapping.to_csv(index=False).encode('utf-8-sig'),'oy_mapping.csv')
    if not f or not stock or not delivery or st.session_state.mapping.empty: st.info('납품일자, 1차 발주서, 일일재고 및 상품 매핑을 준비해주세요.'); return
    try: results,sales,updates,raw,pivotrows=calculate(f.getvalue(),stock.getvalue(),st.session_state.mapping,delivery,today)
    except Exception as e: st.error(f'파일 확인 필요: {e}'); return
    with st.expander('자동 생성 재고 피벗 확인'):
        st.dataframe(pd.DataFrame(pivotrows,columns=['상품코드','상품명','화주LOT','유효일자','입수량(BOX)','합계 : 환산']),hide_index=True)
        st.download_button('자동 피벗 다운로드',pivot_excel(pivotrows),'재고피벗.xlsx')
    if not results: st.warning('발주 데이터가 없습니다.'); return
    df=pd.DataFrame(results); st.subheader('02. 납품 여부 및 LOT 배정 결과')
    a,b,c=st.columns(3); a.metric('전체 발주수량(EA)',f"{df['발주수량(EA)'].sum():,.0f}"); b.metric('납품예정수량(EA)',f"{df['납품예정수량(EA)'].sum():,.0f}"); c.metric('확정 미납수량(EA)',f"{df['미납수량(EA)'].sum():,.0f}")
    statuses=['정상납품','부분납품','미납','확인 필요','발주수량0']; cols=st.columns(len(statuses))
    for col,status in zip(cols,statuses): col.metric(status,int((df['납품상태']==status).sum()))
    chosen=st.multiselect('납품상태 필터',statuses,default=statuses)
    def highlight(v): return 'color: #c62828; font-weight: bold' if v in ('부분납품','미납','확인 필요') else ''
    def red(v): return 'color: #c62828' if pd.notna(v) and v!=0 and v!='' else ''
    shown=df[df['납품상태'].isin(chosen)]
    st.dataframe(shown.style.map(highlight,subset=['납품상태']).map(red,subset=['미납 사유','미납수량(EA)']),hide_index=True,use_container_width=True)
    blocked=(df['납품상태']=='확인 필요').any()
    if blocked: st.warning('확인 필요 건을 원본 서식에서 수정 후 다시 업로드해주세요. 오류가 있는 상태에서는 파일 다운로드를 제한합니다.')
    reply_ok=False
    if reply and not blocked:
        try:
            output=export_reply(reply.getvalue(),raw,updates,delivery); reply_ok=True
            st.download_button('올리브영 2차 발주서 완성본 다운로드',output,f'올리브영_납품회신_{delivery:%Y%m%d}.xlsx')
        except Exception as e: st.error(str(e))
    elif not reply: st.info('2차 발주서를 업로드하면 완성본을 생성합니다.')
    st.subheader('03. 최종 수주파일')
    preview=order_preview(results,raw,delivery,today)
    st.caption('화면에는 전체 발주 품목을 표시합니다. 부분납품 및 미납은 빨간색으로 표시되며, 다운로드 파일에는 실제 납품수량이 있는 품목만 포함됩니다.')
    st.dataframe(preview.style.apply(lambda row: ['color: #c62828' if row['납품상태'] in ('부분납품','미납') else '' for _ in row],axis=1),hide_index=True,use_container_width=True)
    st.download_button('최종 수주파일 다운로드',export_sales(sales),f'올리브영_수주_{delivery:%Y%m%d}.xlsx',disabled=bool(blocked or not sales or not reply_ok),mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.caption('재고 배정은 업로드된 파일 내에서만 차감되며 원본 재고 또는 외부 시스템은 수정하지 않습니다. 회신파일은 2차 발주서 원본 양식에 수량과 유통기한만 반영합니다.')
if __name__=='__main__': main()
