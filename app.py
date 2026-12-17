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

def calculate(data,delivery,today):
    wb=openpyxl.load_workbook(io.BytesIO(data),data_only=True,read_only=True)
    try:
        for s in ('Raw DATA','배송처','제품명','재고'):
            if s not in wb.sheetnames: raise ValueError(f'필수 시트 누락: {s}')
        raw=list(wb['Raw DATA'].values)
        if len(raw[0])<24 or [txt(raw[0][i]).replace('\n','') for i in (3,7,8,13,14,19,23)]!=['발주일자','센터','상품코드','발주수량(EA)','BOX입수','원단가','유통기한']:
            raise ValueError('Raw DATA 열 구조가 기존 서식과 다릅니다.')
        stockrows=list(wb['재고'].values)
        if tuple(stockrows[2][:6])!=('상품코드','상품명','화주LOT','유효일자','입수량(BOX)','합계 : 환산'): raise ValueError('재고 시트 3행 제목을 확인해주세요.')
        mapping=defaultdict(set)
        for r in list(wb['제품명'].values)[1:]:
            if txt(r[0]) and txt(r[2]): mapping[txt(r[0])].add(txt(r[2]))
        centers=defaultdict(set)
        for r in list(wb['배송처'].values)[1:]:
            if center(r[0]):
                for v in r[1:3]:
                    n=integer(v)
                    if n is not None: centers[center(r[0])].add(n)
        stocks=defaultdict(list)
        for i,r in enumerate(stockrows[3:],4):
            code=txt(r[0]); q=integer(r[5]); lot=txt(r[2]); exp=day(r[3])
            if code and q is not None and lot and exp and not lot.startswith('#'):
                stocks[code].append(dict(row=i,lot=lot,exp=exp,qty=q,remain=q))
        results=[]; sales=[]; updates={}
        for i,r in enumerate(raw[1:],2):
            if not any(txt(r[j]) for j in (3,7,8,9,13)): continue
            barcode=txt(r[8]); name=txt(r[9]); c=center(r[7]); order=integer(r[13]); box=integer(r[14]); price=number(r[19]); ordered=day(r[3]); codes=mapping[barcode]; code=next(iter(codes)) if len(codes)==1 else ''
            dc=centers[c]; ship=next(iter(dc)) if len(dc)==1 else None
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
            results.append({'납품상태':status,'미납 사유':reason,'배송센터':c,'상품코드':code,'상품명':name,'발주수량(EA)':order,'납품예정수량(EA)':qty,'미납수량(EA)':order-qty if order is not None and not errors else None,'입수량':box,'납품 Box':qty//box if box else None,'LOT':lot,'유효일자':exp.isoformat() if exp else '', '잔여 유통기한(일)':(exp-ordered).days if exp else None,'LOT 재고(EA)':before,'납품 후 LOT 재고(EA)':selected['remain'] if selected else None,'재고시트 행':selected['row'] if selected else None,'발주서 행':i})
            if not errors: updates[i]=(qty,exp)
            if qty:
                amount=price*qty
                sales.append([0,int(today.strftime('%Y%m%d')),int(delivery.strftime('%Y%m%d')),86100000,ship,code,qty,float(price),float(amount),int(amount/10),lot,None])
        return results,sales,updates,raw
    finally: wb.close()

def export_sales(sales):
    w=openpyxl.Workbook(); s=w.active; s.title='Sheet1'; s.append(HEADERS)
    for r in sales: s.append(r)
    for col,width in zip('ABCDEFGHIJKL',[12,13,13,15,15,20,13,13,16,14,18,18]): s.column_dimensions[col].width=width
    b=io.BytesIO(); w.save(b); return b.getvalue()
def export_reply(raw,updates):
    w=openpyxl.Workbook(); s=w.active; s.title='Raw DATA'
    for i,r in enumerate(raw,1):
        if i>1 and not any(txt(r[j]) for j in (3,7,8,9,13)): continue
        r=list(r)
        if i in updates:
            q,exp=updates[i]; r[16]=q; r[23]=exp
        s.append(r)
        if i in updates: s.cell(s.max_row,24).number_format='yyyy-mm-dd'
    b=io.BytesIO(); w.save(b); return b.getvalue()

def main():
    import streamlit as st
    st.set_page_config(page_title='올리브영 발주 및 수주 자동화',layout='wide')
    st.title('올리브영 발주 및 수주 자동화')
    st.subheader('01. 납품일자 선택 및 서식파일 업로드')
    today=datetime.now(ZoneInfo('Asia/Seoul')).date()
    a,b=st.columns(2); a.metric('수주일자',today.isoformat()); delivery=b.date_input('납품일자',value=None)
    st.caption('정기 납품: 월 양지·양지온라인 / 수 양지·양지온라인·경산 / 금 경산. 비정기 납품일도 선택 가능합니다.')
    f=st.file_uploader('올리브영 서식파일',type=['xlsx'])
    if not f or not delivery: st.info('납품일자를 선택하고 서식파일을 업로드해주세요.'); return
    try: results,sales,updates,raw=calculate(f.getvalue(),delivery,today)
    except Exception as e: st.error(f'파일 확인 필요: {e}'); return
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
    st.download_button('올리브영 납품 회신파일 다운로드',export_reply(raw,updates),f'올리브영_납품회신_{delivery:%Y%m%d}.xlsx',disabled=bool(blocked),mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.subheader('03. 최종 수주파일'); st.dataframe(pd.DataFrame(sales,columns=HEADERS),hide_index=True,use_container_width=True)
    st.download_button('최종 수주파일 다운로드',export_sales(sales),f'올리브영_수주_{delivery:%Y%m%d}.xlsx',disabled=bool(blocked or not sales),mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.caption('재고 배정은 업로드된 파일 내에서만 차감되며 원본 재고 또는 외부 시스템은 수정하지 않습니다. 회신파일은 Raw DATA의 값 기반 복사본입니다.')
if __name__=='__main__': main()
