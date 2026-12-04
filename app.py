import streamlit as st
from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED
from pathlib import Path
import re
from thermal_engine import extract_report, inspect_batch, make_excel, assess_temperature

# Convert the V1.3.3 validation messages into a readable table.
_POINT_ERROR = re.compile(
    r"온도 측정 지점 명칭 불일치 · 사진 번호 (\d+) · 검사 위치 ([A-Z]+\d+) · 오류 셀 ([A-Z]+\d+) · 현재 입력값 (.*?) · 허용 명칭 (SP\d+) / (P\d+) / (Sp\d+)$"
)

def group_validation_errors(errors, format_name):
    groups = {}
    for error in errors:
        filename = '기타 오류'
        for line in error.splitlines():
            prefix = re.match(r'^\[\d+\] (.*?\.xlsx):\s*(.*)$', line, re.I)
            if prefix:
                filename, line = prefix.groups()
            group = groups.setdefault(filename, {'rows': [], 'other': []})
            match = _POINT_ERROR.fullmatch(line)
            if not match:
                group['other'].append(line)
                continue
            number, location, cell, current, sp, p, mixed = match.groups()
            expected = p if format_name.startswith('장비 2') else mixed if format_name.startswith('장비 3') else sp if format_name.startswith('장비 1') else f'{sp} / {p} / {mixed}'
            group['rows'].append({'사진 번호': number, '오류 셀': cell, '현재 입력값': current, '수정할 값': expected})
    return groups

def extract_originals(originals, update):
    if not 1 <= len(originals) <= 2:
        raise ValueError('원본 파일은 1개 또는 2개만 등록 가능합니다.')
    merged = None
    date = None
    first_name = None
    total_files = len(originals)
    for i, source in enumerate(originals):
        def pdf_progress(done, total):
            update(5+45*(i+done/max(total,1))/total_files,
                   f'원본 {i+1}/{total_files} · {source.name} · PDF {done}/{total}페이지 완료')
        update(5+45*i/total_files, f'원본 {i+1}/{total_files} · {source.name} · 사진 및 온도 추출 중…')
        try:
            current, current_date = extract_report(source.getvalue(), progress=pdf_progress)
        except Exception as exc:
            raise ValueError(f'{source.name}: {exc}') from exc
        if not current or not current_date or not current.format_name:
            raise ValueError(f'{source.name}: 장비 또는 촬영 날짜 확인 불가')
        if merged is None:
            merged, date, first_name = current, current_date, source.name
        else:
            if current.format_name != merged.format_name:
                raise ValueError(f'원본 장비 불일치: {first_name} ({merged.format_name}) / {source.name} ({current.format_name})')
            if current_date != date:
                raise ValueError(f'원본 촬영 날짜 불일치: {first_name} ({date}) / {source.name} ({current_date})')
            duplicates = sorted(merged.keys() & current.keys())
            if duplicates:
                raise ValueError(f'원본 간 사진 번호 중복: {first_name} / {source.name} · {", ".join(map(str,duplicates))}')
            merged.update(current)
            merged.extras.update(current.extras)
        update(5+45*(i+1)/total_files, f'원본 {i+1}/{total_files} 추출 및 검증 완료')
    return merged, date

STATUS_DOTS = {'적합': '🟢', '요주의': '🟡', '부적합': '🔴'}

st.set_page_config(page_title='열화상 보고서 자동화',page_icon='🌡️',layout='centered')
# Hide Streamlit's top-right toolbar (visual only).
st.markdown("""
<style>
[data-testid="stToolbar"], [data-testid="stToolbarActions"], [data-testid="stMainMenu"], #MainMenu {display:none!important;}
.stApp {background:#f3f6fa;color:#172d49;}
[data-testid="stHeader"] {background:#f3f6fa;}
.block-container {max-width:900px;padding-top:4.5rem;padding-bottom:2rem;}
.thermal-header {background:#172d49;color:white;border-radius:14px;padding:20px 24px;display:flex;align-items:center;justify-content:space-between;gap:12px;}
.thermal-header strong {font-size:15px;letter-spacing:.06em;}
.thermal-version {font-size:12px;color:#dce6f4;white-space:nowrap;}
.thermal-title {font-size:clamp(24px,4vw,34px);font-weight:750;color:#172d49;margin:14px 0 3px;}
.thermal-sub {color:#53657b;font-size:14px;}
.thermal-steps {display:flex;gap:8px;margin:4px 0;}
.thermal-step {flex:1;text-align:center;padding:10px 4px;border-radius:9px;background:#e5ebf3;color:#53657b;font-size:13px;font-weight:600;}
.thermal-step.active {background:#275a98;color:white;}
.thermal-step.done {background:#e2f1e9;color:#216344;}
[data-testid="stVerticalBlockBorderWrapper"], [data-testid="stVerticalBlock"]:has(> [data-testid="stFileUploader"]) {border-radius:12px;}
[data-testid="stVerticalBlockBorderWrapper"] {background:#fff;border-color:#dce3ed;}
[data-testid="stFileUploaderDropzone"] {background:#f8faff;border:1px dashed #a8bed8;border-radius:10px;}
[data-testid="stFileUploaderDropzone"] button {background:white;color:#275a98;border-color:#b8c9de;}
[data-testid="stButton"] button[kind="primary"] {background:#275a98;border-color:#275a98;color:white;min-height:46px;}
[data-testid="stButton"] button[kind="primary"]:disabled {background:#e2e8f0;color:#64748b;border-color:#dce3ed;}
[data-testid="stMetric"] {background:#f8faff;border:1px solid #e4eaf2;border-radius:10px;padding:12px;}
[data-testid="stMetricValue"] {font-size:1.65rem;color:#172d49;}
[data-testid="stExpander"] {background:white;border-radius:10px;}
[data-testid="stDownloadButton"] button {border-color:#b8c9de;color:#275a98;background:white;}
[data-testid="stAlert"] {border-radius:10px;}
@media(max-width:600px){.block-container{padding-left:1rem;padding-right:1rem}.thermal-header{padding:15px}.thermal-header strong{font-size:12px}.thermal-step{font-size:11px}}
</style>
<div class="thermal-header"><strong>🌡️ THERMAL REPORT SYSTEM</strong><span class="thermal-version">V1.4.1</span></div>
<div class="thermal-title">열화상 보고서 자동화</div>
<div class="thermal-sub">열화상 분석 및 검사 보고서 자동 작성 시스템</div>
""", unsafe_allow_html=True)
def start_job():
    st.session_state['running']=True
    st.session_state.pop('results',None)
    st.session_state.pop('job_summary',None)
    st.session_state.pop('job_progress',None)

running=st.session_state.get('running',False)
generation=st.session_state.setdefault('upload_generation',0)
step_area=st.empty()
with st.container(border=True):
    st.markdown('**📄 01. 열화상 원본 등록**')
    st.caption('Word 또는 PDF 원본 파일 · 최대 2개 등록 가능')
    originals=st.file_uploader('Word / PDF 원본',type=['doc','docx','pdf'],accept_multiple_files=True,key=f'word_{generation}',disabled=running,label_visibility='collapsed')
    if len(originals) >= 2:
        st.markdown(f"""<style>
        .st-key-word_{generation} [data-testid="stFileUploaderDropzone"] button:not([data-testid="stFileUploaderDeleteBtn"]):not([aria-label*="remove" i]):not([aria-label*="delete" i]):not([title*="remove" i]):not([title*="delete" i]):not(:has([data-testid="stFileUploaderDeleteBtn"])),
        .st-key-word_{generation} button[data-testid="stFileUploaderAddFileBtn"],
        .st-key-word_{generation} button[aria-label="Add files"],
        .st-key-word_{generation} button[aria-label="Browse files"] {{display:none!important;}}
        </style>""", unsafe_allow_html=True)
    st.caption(f'{len(originals)} / 2개 · 동일 장비 및 동일 촬영 날짜의 원본만 등록 가능합니다.')
    if len(originals)>2:
        st.error('원본 파일은 최대 2개까지 등록할 수 있습니다. 초과 파일을 삭제해 주세요.')
with st.container(border=True):
    st.markdown('**📊 02. 엑셀 보고서 등록**')
    st.caption('자동 입력할 검사 보고서 · 여러 파일 동시 등록 가능')
    books=st.file_uploader('엑셀 보고서',type=['xlsx'],accept_multiple_files=True,key=f'books_{generation}',disabled=running,label_visibility='collapsed')
    st.caption('전체 엑셀 사진 번호 중복 및 누락 검사')
# Clear old downloads whenever the uploaded files change.
import hashlib
signature=tuple((f.name,hashlib.sha256(f.getvalue()).hexdigest()) for f in list(originals)+list(books or []))
if st.session_state.get('input_signature')!=signature:
    st.session_state.pop('results',None)
    st.session_state.pop('job_summary',None)
    st.session_state.pop('job_progress',None)
    st.session_state['input_signature']=signature
valid_originals=1<=len(originals)<=2
current_step=2 if valid_originals and books else 1 if valid_originals else 0
step_area.markdown('<div class="thermal-steps">'+''.join(f'<div class="thermal-step {"done" if i<current_step else "active" if i==current_step else ""}">{i+1:02d} · {label}</div>' for i,label in enumerate(('원본 등록','보고서 등록','자동화 실행')) )+'</div>',unsafe_allow_html=True)
start_col,reset_col=st.columns([3,1])
start_col.button('자동화 작업 진행 중…' if running else '▶ 자동화 작업 시작',type='primary',disabled=running or not(valid_originals and books),on_click=start_job,key='start_job',use_container_width=True)
if reset_col.button('초기화',disabled=running,use_container_width=True):
    st.session_state.pop('job_summary',None)
    st.session_state.pop('job_progress',None)
    st.session_state.pop('results',None)
    st.session_state.pop('input_signature',None)
    st.session_state['upload_generation']=generation+1
    st.rerun()
st.info('🔒 정보보안 안내\n\n본 시스템은 열화상 보고서 작성 시간을 단축하기 위한 업무 자동화 프로그램입니다. 파일은 외부 클라우드 서버에서 처리되며 별도의 영구 저장 기능은 없습니다. 회사의 정보보안 규정을 준수하고, 승인 전에는 기밀이 없는 샘플만 사용해 주세요.')
STAGES=('원본 파일 및 장비 판별','사진 및 온도 데이터 추출','엑셀 사진 번호 검증','엑셀 자동 입력','최종 검증 및 다운로드 준비')

def render_progress(container, snapshot):
    percent, message, stage, state = (snapshot[k] for k in ('percent','message','stage','state'))
    with container.container():
        st.progress(percent,text=f'{percent}% · {message}')
        for j,label in enumerate(STAGES):
            if j < stage or state == 'complete':
                mark='✅'
            elif j == stage:
                mark='❌' if state == 'failed' else '⏳'
            else:
                mark='○'
            st.markdown(f'{mark} {label}')

progress_area=st.empty()
if running:
    stage=0
    meta={}
    def update(percent, message, state='running'):
        snapshot={'percent':int(percent),'message':message,'stage':stage,'state':state}
        st.session_state['job_progress']=snapshot
        render_progress(progress_area,snapshot)
    def fail_progress():
        previous=st.session_state.get('job_progress',{})
        update(min(previous.get('percent',0),99),f'{STAGES[min(stage,4)]} 단계에서 작업 중단', 'failed')
    try:
        update(0,'원본 파일 및 장비 판별 중…')
        if not 1<=len(originals)<=2:
            raise ValueError('원본 파일은 1개 또는 2개만 등록 가능합니다.')
        for source in originals:
            if not source.getvalue().startswith((b'%PDF-', b'PK')):
                raise ValueError(f'{source.name}: 지원하지 않는 원본 파일 형식입니다. 구형 DOC는 DOCX로 저장하세요.')
        stage=1
        entries,date=extract_originals(originals,update)
        meta={'format':entries.format_name,'date':date,'count':len(entries)}
        stage=2
        update(50,'원본 추출 완료 · 엑셀 검증 중…')
        prepared,errors=inspect_batch([(f.name,f.getvalue()) for f in books],entries,date,progress=lambda done,total,name:update(50+15*done/max(total,1),f"엑셀 검증 중 · {done}/{total}개 완료 · {name}"))
        if errors:
            st.session_state['job_summary']={**meta,'errors':errors,'stage':stage}
            fail_progress()
        else:
            stage=3; results=[]; update(65,"엑셀 검증 완료 · 자동 입력 시작")
            for i,(name,data,slots) in enumerate(prepared):
                stage=3
                try:
                    def excel_progress(done,total,phase):
                        fraction=0 if phase=='엑셀 양식 확인 중' else .9*done/max(total,1)
                        detail=f' · {done}/{total}개소' if phase=='사진 및 온도 입력 중' else ''
                        update(65+34*(i+fraction)/len(prepared),f'{i+1}/{len(prepared)} 파일 · {name} · {phase}{detail}')
                    output,slots=make_excel(data,entries,False,progress=excel_progress)
                except Exception as e:
                    raise ValueError(f'{name}: {e}') from e
                rows={}
                for r,c,n in slots: rows.setdefault(r,{'왼쪽':'','오른쪽':''})['왼쪽' if c==4 else '오른쪽']=n
                table=[{'순서':j+1,**v} for j,v in enumerate(rows.values())]
                stats={ 'visible':sum(entries[n][1] is not None for _,_,n in slots), 'infrared':sum(entries[n][0] is not None for _,_,n in slots), 'temp_missing':sum(3-len(entries[n][2]) for _,_,n in slots)}
                stats['extras']=[{'사진 번호':n,'측정 지점':label,'온도':value} for _,_,n in slots for label,value in entries.extras.get(n,[])]
                stats['format']=entries.format_name
                stats['total']=slots.total
                stats['preserved']=slots.total-len(slots)
                stats['assessment'] = []
                for _,_,n in slots:
                    low, high, delta, status = assess_temperature(entries[n][2])
                    stats['assessment'].append({'사진 번호':n,'최저(℃)':low,'최고(℃)':high,'편차(℃)':delta,'판정':status})
                results.append((Path(name).stem+'_자동입력완료.xlsx',output,table,len(slots),stats))
                update(65+34*(i+1)/len(prepared),f"엑셀 {i+1}/{len(prepared)}개 처리 완료")
            st.session_state['results']=results
            stage=4
            update(99,'최종 결과 정리 중…')
            st.session_state['job_summary']={**meta,'errors':[],'stage':5}
            stage=5
            update(100,'자동화 작업 완료 · 다운로드 준비 완료','complete')
    except Exception as e:
        st.session_state.pop('results',None)
        st.session_state['job_summary']={**meta,'errors':[str(e)],'stage':stage}
        fail_progress()
    finally:
        st.session_state['running']=False
    st.rerun()
if not running and st.session_state.get('job_progress'):
    render_progress(progress_area,st.session_state['job_progress'])
summary=st.session_state.get('job_summary')
if summary:
    errors=summary['errors']
    with st.container(border=True):
        st.markdown('**자동화 작업 결과**')
        st.markdown(':red[● 작업 중단]' if errors else ':green[● 작업 완료]')
        if 'format' in summary:
            a,b,c=st.columns(3)
            a.markdown('**장비 유형**'); a.write(summary['format'])
            b.metric('촬영일', re.sub(r'^(\d{4})(\d{2})(\d{2})$', r'\1.\2.\3', str(summary['date'])))
            c.metric('원본 사진 번호',summary['count'])
        st.divider()
        if errors:
            labels=('원본 파일 및 장비 판별','사진 및 온도 데이터 추출','엑셀 사진 번호 검증','엑셀 자동 입력','최종 검증 및 다운로드 준비')
            groups = group_validation_errors(errors, summary.get('format', ''))
            cell_count = sum(len(group['rows']) for group in groups.values())
            file_count = sum(name != '기타 오류' for name in groups)
            st.markdown(f':red[**{labels[min(summary["stage"],4)]} 실패**]')
            details = [f'오류 파일 {file_count}개'] if file_count else []
            if cell_count: details.append(f'수정 필요 셀 {cell_count}개')
            other_count = sum(len(group['other']) for group in groups.values())
            if other_count: details.append(f'기타 오류 {other_count}건')
            st.caption(' · '.join(details))
            st.write('전체 작업을 중단했습니다.')
            for name, group in groups.items():
                st.text(name)
                if group['rows']:
                    st.caption('온도 측정 지점 명칭 불일치')
                    st.dataframe(group['rows'], hide_index=True, use_container_width=True,
                                 column_config={key: st.column_config.TextColumn(key) for key in ('사진 번호','오류 셀','현재 입력값','수정할 값')})
                for line in group['other']: st.text(line)
            if cell_count: st.caption('위 셀의 측정 지점 명칭을 수정한 후 다시 업로드해 주세요.')
        else:
            st.write(f"전체 검증 완료 · 엑셀 {len(st.session_state.get('results',[]))}개 · 파일 내부 중복 0건 · 파일 간 중복 0건 · 삽입 실패 0건")
results = st.session_state.get('results', [])
if results:
    statuses = ('적합','요주의','부적합')
    def count_status(assessment):
        return {status: sum(row['판정']==status for row in assessment) for status in statuses}
    st.markdown(f'**완성 보고서 ({len(results)}개)**')
    for i,(name,data,table,count,stats) in enumerate(results):
        counts = count_status(stats['assessment'])
        with st.container(border=True):
            st.text(name)
            a,b,c = st.columns(3)
            a.metric('입력 개수', f'{count}개소')
            b.metric('열화상/실물 사진', f"{stats['visible']+stats['infrared']}장")
            c.metric('확인 필요', f"{counts['요주의']+counts['부적합']}건")
            st.divider()
            st.markdown(' · '.join(f'{STATUS_DOTS[status]} {status} **{counts[status]}**' for status in statuses))
            if stats['visible']<count or stats['infrared']<count or stats['temp_missing']:
                st.caption(f"⚠ 원본 데이터 누락: 실물 {count-stats['visible']}장 · 열화상 {count-stats['infrared']}장 · 온도 {stats['temp_missing']}개")
            with st.expander(f'보고서 {i+1} 상세 결과 보기',expanded=False):
                if stats['visible']<count or stats['infrared']<count or stats['temp_missing']:
                    st.warning(f"원본 데이터 없음: 실물 {count-stats['visible']}장 · 열화상 {count-stats['infrared']}장 · 온도 {stats['temp_missing']}개 (누락 안내)")
                st.markdown('**🌡️ 온도 편차 판정 결과**')
                assessment = stats['assessment']
                abnormal = [row for row in assessment if row['판정'] != '적합']
                if abnormal:
                    temperature_columns = ('최저(℃)', '최고(℃)', '편차(℃)')
                    display_rows = [
                        {key: (f'{STATUS_DOTS[value]} {value}' if key == '판정' else f'{value:.2f}' if key in temperature_columns and value != '-' else value)
                         for key, value in row.items()}
                        for row in abnormal
                    ]
                    st.table(display_rows)
                st.caption('최고−최저 온도 기준 · 기타 측정 지점 제외')
                st.caption('기타사항 기입 및 전체 검토 필요')
                if stats.get('extras'):
                    st.markdown('**기타 측정 지점 참고사항**')
                    st.table(stats['extras'])
                    st.caption('기타 측정값은 엑셀에 자동 입력하지 않습니다.')
                st.markdown('**실제 적용 사진 번호**')
                st.table(table)
            st.download_button('완성 엑셀 다운로드',data,file_name=name,key=f'dl{i}',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    buf=BytesIO()
    with ZipFile(buf,'w',ZIP_DEFLATED) as z:
        for i,(name,data,*_) in enumerate(results): z.writestr(f'{i+1:02d}_{name}',data)
    st.download_button(f'전체 ZIP 다운로드 ({len(results)}개 파일)',buf.getvalue(),'thermal_reports.zip',mime='application/zip')
# V1.4.1 기능 안내
st.divider()
feature_groups = [('🛡️ 원본 등록 및 검증',
  ['Word / PDF 원본 최대 2개 등록 및 통합 처리',
   '장비 1·2 Word 및 장비 3 FLIR T540 PDF 자동 판별',
   '원본 내부 촬영일 자동 추출 및 동일 장비·동일 촬영일 검증',
   '원본 및 엑셀 파일 내·파일 간 사진 번호 중복 및 매칭 누락 검사',
   '장비별 측정 지점 명칭 검증 및 오류 위치 상세 안내']),
 ('🖼️ 사진 및 온도 자동 입력',
  ['실물사진 상단의 사진 번호를 기준으로 자동 매칭',
   '실물 사진 및 열화상 사진 자동 삽입 (229.3 × 173.3px)',
   '장비 2번 온도막대바 생략 적용',
   '장비별 측정 지점 온도 자동 입력 (SP1~3 / P0~2 / Sp1~3, 온도 누락 시 -)',
   '원본 사진 또는 온도값 누락 시 존재하는 데이터만 자동 입력']),
 ('🌡️ 온도 편차 판정',
  ['온도 편차 자동 판정 (5℃ 미만 적합, 5℃ 이상~10℃ 미만 요주의, 10℃ 이상 부적합)',
   '유효 온도값 2개 미만 시 적합 처리 및 원본데이터 온도 누락시 안내',
   '엑셀 판정 결과 자동 입력 (적   합 / 요 주 의 / 부 적 합)',
   '요주의 및 부적합 판정 결과 빨간색 글씨 자동 적용',
   '기타 측정 지점 결과 화면 참고사항 표시 (장비 2·3)']),
 ('📊 보고서 보존 및 부분 수정',
  ['기존 보고서 부분 수정: 사진 번호가 있는 빈 위치만 입력',
   '부분 수정 시 기존 입력 사진 및 데이터 보존',
   '기존 셀 서식, 수식, 병합 셀, 행 높이, 열 너비 및 페이지·인쇄 설정 보존']),
 ('📋 작업 진행 및 결과 확인',
  ['기업형 카드 디자인 및 단계별 작업 상태 표시',
   '실시간 진행률 및 작업 단계 체크리스트 (완료·오류 후에도 유지)',
   '작업 결과 요약 카드 및 오류 발생 시 상세 원인 안내',
   '보고서별 접이식 상세 카드 및 신호등 판정 표시',
   '입력 개수, 열화상/실물 사진 수, 확인 필요(요주의 + 부적합) 안내',
   '실제 적용 사진 번호 좌우 비교표 제공']),
 ('📥 다운로드 및 초기화', ['엑셀 다중 작업 및 개별·ZIP 일괄 다운로드', '초기화 버튼으로 업로드 파일 및 작업 결과 지우기'])]
# Self-contained feature cards: native HTML disclosure, no app rerun on click.
from html import escape
feature_icons = [
    '<path d="M12 22s8-4 8-11V5l-8-3-8 3v6c0 7 8 11 8 11Z"/><path d="m9 12 2 2 4-4"/>',
    '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="m21 15-5-5L5 21"/>',
    '<path d="M14 14.8V5a2 2 0 0 0-4 0v9.8a4 4 0 1 0 4 0Z"/><path d="M12 9v8"/>',
    '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M4 9h16M4 15h16M10 9v12"/>',
    '<path d="m3 6 2 2 4-4m-6 12 2 2 4-4M12 6h9M12 16h9"/>',
    '<path d="M12 3v12m-5-5 5 5 5-5M4 16v4h16v-4"/>',
]
feature_cards = []
for (group_title, items), icon_path in zip(feature_groups, feature_icons):
    label = escape(group_title.split(' ', 1)[1])
    rows = ''.join(f'<li><span class="tf-check">✓</span><span>{escape(item)}</span></li>' for item in items)
    feature_cards.append(f'<details class="tf-card"><summary><svg class="tf-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">{icon_path}</svg><span class="tf-label">{label}</span><span class="tf-count">{len(items)}개</span><svg class="tf-chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"><path d="m6 9 6 6 6-6"/></svg></summary><ul>{rows}</ul></details>')
# Streamlit HTML sanitization permits native details/summary; no JavaScript needed.
if 'features_expand_all' not in st.session_state:
    st.session_state.features_expand_all = False
if st.button('전체 접기' if st.session_state.features_expand_all else '전체 펼치기', key='features_toggle_all'):
    st.session_state.features_expand_all = not st.session_state.features_expand_all
    st.rerun()
feature_html = ''.join(feature_cards)
if st.session_state.features_expand_all:
    feature_html = feature_html.replace('<details class="tf-card">', '<details class="tf-card" open>')
st.markdown("""<style>
.tf-panel {background:#f3f6fa;border:1px solid #d1dbe5;border-radius:16px;padding:18px;}
.tf-heading {display:flex;align-items:center;justify-content:space-between;gap:12px;margin-bottom:14px;color:#172d49;font-weight:700;font-size:17px;}
.tf-heading small,.tf-count {color:#64748b;font-size:12px;font-weight:400;white-space:nowrap;}
.tf-card {background:white;border:1px solid #d1dbe5;border-radius:10px;margin:0 0 10px;overflow:hidden;}
.tf-card:last-child {margin-bottom:0;}
.tf-card summary {display:flex;align-items:center;gap:12px;padding:15px 16px;cursor:pointer;list-style:none;color:#172d49;}
.tf-card summary::-webkit-details-marker {display:none;}
.tf-card summary::marker {content:'';}
.tf-icon,.tf-chevron {width:20px;height:20px;flex-shrink:0;color:#275a98;}
.tf-chevron {width:17px;height:17px;color:#64748b;}
.tf-card[open] .tf-chevron {transform:rotate(180deg);}
.tf-label {flex:1;font-size:14px;font-weight:600;}
.tf-card ul {list-style:none;margin:0;padding:14px 16px;border-top:1px solid #dce3ed;}
.tf-card li {display:flex;gap:10px;align-items:baseline;margin:0 0 10px;color:#35465e;font-size:14px;white-space:pre-wrap;}
.tf-card li:last-child {margin-bottom:0;}
.tf-check {color:#218454;flex-shrink:0;}
</style>""" + '<div class="tf-panel"><div class="tf-heading"><span>📋 V1.4.1 주요 기능</span><small>총 26개 기능</small></div>' + feature_html + '</div>', unsafe_allow_html=True)
st.caption('Thermal Report Automation · Version 1.4.1')
