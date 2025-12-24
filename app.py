import streamlit as st
import streamlit.components.v1 as components
from datetime import datetime
import os

# 페이지 설정
st.set_page_config(
    page_title="입사지원서 작성",
    page_icon="📝",
    layout="centered"
)

# ============================================================================
# 1. 구조 객체화: 엑셀 서식 관리를 위한 클래스
# ============================================================================
class FormTemplate:
    """입사지원서 양식 템플릿 관리 클래스"""
    
    def __init__(self, template_id: str, template_name: str):
        self.template_id = template_id
        self.template_name = template_name
        self.fields = {}
        self.sections = []
    
    def add_field(self, field_id: str, field_type: str, label: str, **kwargs):
        """필드 추가"""
        self.fields[field_id] = {
            'type': field_type,
            'label': label,
            **kwargs
        }
    
    def add_section(self, section_name: str, fields: list):
        """섹션 추가"""
        self.sections.append({
            'name': section_name,
            'fields': fields
        })
    
    def to_dict(self):
        """템플릿을 딕셔너리로 변환"""
        return {
            'template_id': self.template_id,
            'template_name': self.template_name,
            'fields': self.fields,
            'sections': self.sections
        }

# 템플릿 저장소 (17개 시트를 나중에 추가할 수 있도록)
TEMPLATE_REGISTRY = {}

def register_template(template: FormTemplate):
    """템플릿 등록"""
    TEMPLATE_REGISTRY[template.template_id] = template

# 기본 입사지원서 템플릿 등록
default_template = FormTemplate('application_form_1', '입사지원서')
register_template(default_template)

# 표준근로계약서 템플릿 등록
labor_contract_template = FormTemplate('labor_contract', '표준근로계약서')
register_template(labor_contract_template)

# 인사기록카드 템플릿 등록
personnel_record_template = FormTemplate('personnel_record_card', '인사기록카드')
register_template(personnel_record_template)

# 채용통지서 템플릿 등록
employment_notice_template = FormTemplate('employment_notice', '채용통지서')
register_template(employment_notice_template)

# 재직증명서 템플릿 등록
employment_certificate_template = FormTemplate('employment_certificate', '재직증명서')
register_template(employment_certificate_template)

# 경력증명서 템플릿 등록
career_certificate_template = FormTemplate('career_certificate', '경력증명서')
register_template(career_certificate_template)

# 사직서 템플릿 등록
resignation_letter_template = FormTemplate('resignation_letter', '사직서')
register_template(resignation_letter_template)

# 휴가·결근계 템플릿 등록
leave_absence_report_template = FormTemplate('leave_absence_report', '휴가·결근계')
register_template(leave_absence_report_template)

# 지각·결근 사유서 템플릿 등록
tardiness_absence_reason_template = FormTemplate('tardiness_absence_reason', '지각·결근 사유서')
register_template(tardiness_absence_reason_template)

# 시말서 템플릿 등록
apology_letter_template = FormTemplate('apology_letter', '시말서')
register_template(apology_letter_template)

# 휴직신청서 템플릿 등록
leave_application_template = FormTemplate('leave_application', '휴직신청서')
register_template(leave_application_template)

# 퇴직증명서 템플릿 등록
retirement_certificate_template = FormTemplate('retirement_certificate', '퇴직증명서')
register_template(retirement_certificate_template)

# ============================================================================
# 2. 세션 상태 초기화
# ============================================================================
# 전역 세션 상태 초기화는 제거 (서식별로 관리하도록 변경)

# ============================================================================
# 3. CSS 설정 (인쇄 품질 개선: border-collapse: separate, 0.75pt 테두리)
# ============================================================================
HWP_STYLE_CSS = """
<style>
    @page {
        size: A4;
        margin: 0;
    }
    
    body {
        background-color: #f0f2f6;
        font-family: 'Malgun Gothic', '맑은 고딕', 'Nanum Gothic', '나눔고딕', sans-serif;
        margin: 0;
        padding: 0;
    }
    
    html {
        margin: 0;
        padding: 0;
    }
    
    .main .block-container {
        padding-top: 1rem;
        padding-bottom: 1rem;
    }
    
    iframe[title*="streamlit"] {
        padding-bottom: 0 !important;
        margin-bottom: 0 !important; /* iframe 하단 여백 제거 */
        display: block !important;
    }
    
    .document-container {
        max-width: 190mm;
        width: 100%;
        margin: 0 auto;
        background-color: white;
        padding: 20px;
        padding-right: 15px !important; /* 우측 테두리 보호 */
        padding-bottom: 10px !important; /* 하단 여백 최소화 */
        box-shadow: 0 2px 10px rgba(0, 0, 0, 0.1);
        margin-top: 0;
        margin-bottom: 0 !important; /* 하단 여백 제거 */
        box-sizing: border-box;
        overflow-x: visible;
    }
    
    .form-table {
        width: calc(100% - 2px);
        max-width: calc(100% - 2px);
        border-collapse: separate !important;
        border-spacing: 0 !important;
        font-family: 'Malgun Gothic', '맑은 고딕', 'Nanum Gothic', '나눔고딕', sans-serif;
        font-size: 10pt; /* A4 한 장에 맞추기 위해 폰트 크기 축소 */
        /* 테이블 바깥쪽 테두리: Top, Left */
        border-top: 1px solid #000 !important;
        border-left: 1px solid #000 !important;
        margin: 0 auto;
        table-layout: fixed;
        box-sizing: border-box;
    }
    
    /* 각 셀의 테두리: Right, Bottom (테두리 중복 방지) */
    .form-table td {
        border-right: 1px solid #000 !important;
        border-bottom: 1px solid #000 !important;
        border-top: none !important;
        border-left: none !important;
        padding: 0;
        vertical-align: middle;
        position: relative;
        margin: 0;
        height: 25px; /* A4 한 장에 맞추기 위해 행 높이 축소 */
        box-sizing: border-box !important;
    }
    
    /* 첫 번째 열은 왼쪽 테두리도 표시 (테이블 바깥쪽과 연결) */
    .form-table td:first-child {
        border-left: 1px solid #000 !important;
    }
    
    /* 첫 번째 행은 위쪽 테두리도 표시 (테이블 바깥쪽과 연결) */
    .form-table tr:first-child td {
        border-top: 1px solid #000 !important;
    }
    
    /* 마지막 열은 오른쪽 테두리도 표시 (테이블 바깥쪽과 연결) */
    .form-table td:last-child {
        border-right: 1px solid #000 !important;
    }
    
    /* 사진 칸이 있는 행의 셀들(사진 칸 제외)에 우측 테두리 강제 표시 */
    .form-table tr:has(.photo-cell) td:not(.photo-cell) {
        border-right: 1px solid #000 !important;
    }
    
    /* 사진 칸은 공통 td 스타일(border-right, border-bottom) 사용, 
       위쪽과 왼쪽은 첫 번째 행/열 규칙에 따라 자동 표시 */
    .form-table .photo-cell {
        /* border-right와 border-bottom은 공통 td 스타일에서 상속 */
        /* border-top은 tr:first-child td 규칙에 의해 자동 표시 */
        border-right: 1px solid #000 !important;
    }
    
    /* 섹션 헤더 행의 위쪽 테두리 강제 표시 (외국어, 자격증, 경력사항 등) */
    .form-table tr:has(td.label-cell[style*="font-size: 12pt"]) td {
        border-top: 1px solid #000 !important;
    }
    
    .form-table td input,
    .form-table td textarea {
        width: 100%;
        border: none;
        background: transparent;
        font-size: 10pt; /* A4 한 장에 맞추기 위해 폰트 크기 축소 */
        font-family: 'Malgun Gothic', '맑은 고딕', 'Nanum Gothic', '나눔고딕', sans-serif;
        padding: 4px; /* A4 한 장에 맞추기 위해 패딩 축소 */
        box-sizing: border-box;
        outline: none;
    }
    
    .form-table td input:focus,
    .form-table td textarea:focus {
        background-color: #fffacd;
        outline: 2px dashed #4472C4;
        outline-offset: -2px;
    }
    
    .form-table .label-cell {
        background-color: #f2f2f2; /* 인사기록카드 등에서 사용할 배경색 */
        font-weight: bold;
        text-align: center;
        padding: 4px; /* A4 한 장에 맞추기 위해 패딩 축소 */
    }
    
    .form-table .photo-cell,
    #photo_cell {
        width: 120px;
        height: 155px;
        text-align: center;
        vertical-align: middle;
        background-color: #f9f9f9;
        /* 테두리는 공통 td 스타일(border-right, border-bottom)만 사용 */
        position: relative;
    }
    
    #photo_cell:hover {
        background-color: #e9e9e9 !important;
    }
    
    #photo_cell {
        transition: background-color 0.2s;
        position: relative;
        cursor: pointer;
    }
    
    @media print {
        @page {
            size: A4;
            margin: 10mm;
        }
        body {
            background: none;
            -webkit-print-color-adjust: exact;
            print-color-adjust: exact;
        }
        .document-container {
            width: 100% !important;
            max-width: calc(210mm - 20mm) !important; /* A4 가로폭 - 여백 */
            box-shadow: none !important;
            margin: 0 auto !important;
            padding: 0 !important;
            padding-right: 15px !important; /* 우측 테두리 보호 */
        }
        .form-table {
            width: calc(100% - 2px) !important;
            max-width: calc(100% - 2px) !important;
            /* 테이블 바깥쪽 테두리: Top, Left */
            border-top: 1px solid #000 !important;
            border-left: 1px solid #000 !important;
            border-collapse: separate !important;
            border-spacing: 0 !important;
            box-sizing: border-box !important;
            table-layout: fixed !important;
        }
        /* 인쇄 시에도 각 셀의 테두리: Right, Bottom */
        .form-table td {
            border-right: 1px solid #000 !important;
            border-bottom: 1px solid #000 !important;
            border-top: none !important;
            border-left: none !important;
            box-sizing: border-box !important;
        }
        /* 첫 번째 열은 왼쪽 테두리도 표시 */
        .form-table td:first-child {
            border-left: 1px solid #000 !important;
        }
        /* 첫 번째 행은 위쪽 테두리도 표시 */
        .form-table tr:first-child td {
            border-top: 1px solid #000 !important;
        }
        /* 마지막 열은 오른쪽 테두리도 표시 (인쇄 시 우측 선 보장) */
        .form-table td:last-child {
            border-right: 1px solid #000 !important;
        }
        /* 사진 칸이 있는 행의 셀들(사진 칸 제외)에 우측 테두리 강제 표시 (인쇄 시) */
        .form-table tr:has(.photo-cell) td:not(.photo-cell) {
            border-right: 1px solid #000 !important;
        }
        /* 사진 칸의 모든 테두리 표시 (인쇄 시 격자 정렬 보장) */
        .form-table .photo-cell {
            border-right: 1px solid #000 !important;
            border-bottom: 1px solid #000 !important;
            border-top: 1px solid #000 !important;
            border-left: 1px solid #000 !important;
        }
        /* 섹션 헤더 행의 위쪽 테두리 강제 표시 (인쇄 시 누락 방지) */
        .form-table tr:has(td.label-cell[style*="font-size: 12pt"]) td {
            border-top: 1px solid #000 !important;
        }
        /* 섹션 헤더 행 바로 위의 행 아래쪽 테두리도 강제 표시 */
        .form-table tr:has(td.label-cell[style*="font-size: 12pt"]) {
            border-top: 1px solid #000 !important;
        }
        /* 섹션 헤더 행 바로 위의 행의 모든 셀 아래쪽 테두리 강제 표시 */
        .form-table tr:has(+ tr td.label-cell[style*="font-size: 12pt"]) td {
            border-bottom: 1px solid #000 !important;
        }
        .form-table .input-cell input:focus,
        .form-table .input-cell textarea:focus {
            background-color: transparent;
            border: none;
            outline: none;
        }
        .no-print {
            display: none !important;
        }
    }
</style>
"""

# ============================================================================
# 4. HTML 테이블 생성 함수
# ============================================================================
def create_hwp_style_form_streamlit(form_id='application'):
    """HTML <table>을 사용하여 한글 문서 스타일의 테이블 형태 폼 생성"""
    
    # 서식별 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    language_rows = st.session_state.get(f'language_rows_{form_id}', 1)
    certificate_rows = st.session_state.get(f'certificate_rows_{form_id}', 1)
    career_rows = st.session_state.get(f'career_rows_{form_id}', 1)
    photo = st.session_state.get(f'photo_{form_id}', None)
    
    name = form_data.get('name', '')
    birthdate = form_data.get('birthdate', '')
    address = form_data.get('address', '')
    phone = form_data.get('phone', '')
    email = form_data.get('email', '')
    department = form_data.get('department', '')
    position = form_data.get('position', '')
    school_name = form_data.get('school_name', '')
    major = form_data.get('major', '')
    graduation_year = form_data.get('graduation_year', '')
    language_name = form_data.get('language_name', '')
    language_score = form_data.get('language_score', '')
    language_year = form_data.get('language_year', '')
    introduction = form_data.get('introduction', '')
    
    # 사진 표시
    photo_html = ''
    if photo:
        photo_html = f'<img src="data:image/jpeg;base64,{photo}" style="max-width: 100%; max-height: 130px; object-fit: contain;" alt="사진">'
    else:
        photo_html = '<div style="padding: 20px; color: #999; font-size: 9pt;">사진<br>클릭하여 업로드</div>'
    
    # 외국어사항 행들
    language_rows_html = ''
    for i in range(language_rows):
        lang_type = form_data.get(f'lang_type_{i}', '')
        lang_name = form_data.get(f'lang_name_{i}', '')
        lang_score = form_data.get(f'lang_score_{i}', '')
        lang_org = form_data.get(f'lang_org_{i}', '')
        language_rows_html += f'''
        <tr>
            <td><input type="text" data-key="lang_type_{i}" data-form-id="{form_id}" value="{lang_type}" onchange="updateField('lang_type_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="lang_name_{i}" data-form-id="{form_id}" value="{lang_name}" onchange="updateField('lang_name_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="lang_score_{i}" data-form-id="{form_id}" value="{lang_score}" onchange="updateField('lang_score_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="lang_org_{i}" data-form-id="{form_id}" value="{lang_org}" onchange="updateField('lang_org_{i}', this.value, '{form_id}')"></td>
        </tr>
        '''
    
    # 자격·면허 행들
    cert_rows_html = ''
    for i in range(certificate_rows):
        cert_date = form_data.get(f'cert_date_{i}', '')
        cert_name = form_data.get(f'cert_name_{i}', '')
        cert_grade = form_data.get(f'cert_grade_{i}', '')
        cert_org = form_data.get(f'cert_org_{i}', '')
        cert_rows_html += f'''
        <tr>
            <td><input type="text" data-key="cert_date_{i}" data-form-id="{form_id}" value="{cert_date}" onchange="updateField('cert_date_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="cert_name_{i}" data-form-id="{form_id}" value="{cert_name}" onchange="updateField('cert_name_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="cert_grade_{i}" data-form-id="{form_id}" value="{cert_grade}" onchange="updateField('cert_grade_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="cert_org_{i}" data-form-id="{form_id}" value="{cert_org}" onchange="updateField('cert_org_{i}', this.value, '{form_id}')"></td>
        </tr>
        '''
    
    # 경력사항 행들
    career_rows_html = ''
    for i in range(career_rows):
        career_company = form_data.get(f'career_company_{i}', '')
        career_period = form_data.get(f'career_period_{i}', '')
        career_position = form_data.get(f'career_position_{i}', '')
        career_desc = form_data.get(f'career_desc_{i}', '')
        career_rows_html += f'''
        <tr>
            <td><input type="text" data-key="career_company_{i}" data-form-id="{form_id}" value="{career_company}" onchange="updateField('career_company_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="career_period_{i}" data-form-id="{form_id}" value="{career_period}" onchange="updateField('career_period_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="career_position_{i}" data-form-id="{form_id}" value="{career_position}" onchange="updateField('career_position_{i}', this.value, '{form_id}')"></td>
            <td><input type="text" data-key="career_desc_{i}" data-form-id="{form_id}" value="{career_desc}" onchange="updateField('career_desc_{i}', this.value, '{form_id}')"></td>
        </tr>
        '''
    
    # HTML 테이블 생성
    html_table = f'''
    <div class="document-container">
    <table class="form-table">
        <tr>
            <td colspan="5" style="text-align: center; font-size: 16pt; font-weight: bold; padding: 15px; background-color: #e7e6e6;">입 사 지 원 서</td>
        </tr>
        <tr>
            <td colspan="5" class="label-cell" style="font-size: 12pt;">인 적 사 항</td>
        </tr>
        <tr>
            <td class="label-cell">성명</td>
            <td><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')"></td>
            <td class="label-cell">생년월일</td>
            <td><input type="text" data-key="birthdate" data-form-id="{form_id}" value="{birthdate}" placeholder="YYYY-MM-DD" onchange="updateField('birthdate', this.value, '{form_id}')"></td>
            <td rowspan="5" class="photo-cell" style="width: 120px; height: 155px; text-align: center; vertical-align: middle; background-color: #f9f9f9; position: relative;" id="photo_cell">
                {photo_html}
            </td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="1">주소</td>
            <td colspan="3"><input type="text" data-key="address" data-form-id="{form_id}" value="{address}" onchange="updateField('address', this.value, '{form_id}')"></td>
        </tr>
        <tr>
            <td class="label-cell">연락처</td>
            <td><input type="text" data-key="phone" data-form-id="{form_id}" value="{phone}" onchange="updateField('phone', this.value, '{form_id}')"></td>
            <td class="label-cell">이메일</td>
            <td><input type="text" data-key="email" data-form-id="{form_id}" value="{email}" onchange="updateField('email', this.value, '{form_id}')"></td>
        </tr>
        <tr>
            <td class="label-cell">지원부서</td>
            <td><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')"></td>
            <td class="label-cell">지원직종</td>
            <td><input type="text" data-key="position" data-form-id="{form_id}" value="{position}" onchange="updateField('position', this.value, '{form_id}')"></td>
        </tr>
        <tr>
            <td colspan="5" class="label-cell" style="font-size: 12pt;">최 종 학 력</td>
        </tr>
        <tr>
            <td class="label-cell">학교명</td>
            <td><input type="text" data-key="school_name" data-form-id="{form_id}" value="{school_name}" onchange="updateField('school_name', this.value, '{form_id}')"></td>
            <td class="label-cell">전공</td>
            <td><input type="text" data-key="major" data-form-id="{form_id}" value="{major}" onchange="updateField('major', this.value, '{form_id}')"></td>
            <td class="label-cell">졸업년도</td>
        </tr>
        <tr>
            <td colspan="4"></td>
            <td><input type="text" data-key="graduation_year" data-form-id="{form_id}" value="{graduation_year}" onchange="updateField('graduation_year', this.value, '{form_id}')"></td>
        </tr>
        <tr>
            <td rowspan="{language_rows + 1}" class="label-cell" style="width: 100px; background-color: #e7e6e6; vertical-align: middle; text-align: center; font-size: 12pt; font-weight: bold;">외국어사항</td>
            <td class="label-cell">구분</td>
            <td class="label-cell">시험명</td>
            <td class="label-cell">취득점수</td>
            <td class="label-cell">주관기관</td>
        </tr>
        {language_rows_html}
        <tr>
            <td rowspan="{certificate_rows + 1}" class="label-cell" style="width: 100px; background-color: #e7e6e6; vertical-align: middle; text-align: center; font-size: 12pt; font-weight: bold;">자격·면허</td>
            <td class="label-cell">취득일자</td>
            <td class="label-cell">자격증명</td>
            <td class="label-cell">등급</td>
            <td class="label-cell">발급기관</td>
        </tr>
        {cert_rows_html}
        <tr>
            <td rowspan="{career_rows + 1}" class="label-cell" style="width: 100px; background-color: #e7e6e6; vertical-align: middle; text-align: center; font-size: 12pt; font-weight: bold;">경력사항</td>
            <td class="label-cell">직장명</td>
            <td class="label-cell">근무기간</td>
            <td class="label-cell">최종직급</td>
            <td class="label-cell">담당업무</td>
        </tr>
        {career_rows_html}
        <tr>
            <td colspan="5" class="label-cell" style="font-size: 12pt;">자 기 소 개</td>
        </tr>
        <tr>
            <td class="label-cell">자기소개</td>
            <td colspan="4"><textarea data-key="introduction" data-form-id="{form_id}" onchange="updateField('introduction', this.value, '{form_id}')" rows="6" style="resize: vertical;">{introduction}</textarea></td>
        </tr>
    </table>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산
    base_height = 850
    language_height = language_rows * 40
    cert_height = certificate_rows * 40
    career_height = career_rows * 40
    estimated_height = 950
    
    components.html(full_html, height=estimated_height, scrolling=False)
    
# ============================================================================
# 5. JavaScript 통신 로직 (URL 파라미터 제거, 즉시 동기화)
# ============================================================================
FORM_UPDATE_JS = """
<script>
window.formData = {};

function updateField(key, value, formId) {
    const formIdValue = formId || 'application';
    window.formData[key] = value;
    localStorage.setItem('formData_' + formIdValue + '_' + key, value);
}
    
document.addEventListener('DOMContentLoaded', function() {
    document.querySelectorAll('input[data-key], textarea[data-key]').forEach(function(input) {
        const key = input.getAttribute('data-key');
        const formId = input.getAttribute('data-form-id') || 'application';
        const savedValue = localStorage.getItem('formData_' + formId + '_' + key);
        if (savedValue !== null && !input.value) {
            input.value = savedValue;
            window.formData[key] = savedValue;
        }
        
        input.addEventListener('input', function() {
            updateField(key, this.value, formId);
        });
        
        input.addEventListener('blur', function() {
            updateField(key, this.value, formId);
        });
    });
    
    const photoCell = document.getElementById('photo_cell');
    if (photoCell) {
        photoCell.style.cursor = 'pointer';
        const fileInput = document.createElement('input');
        fileInput.type = 'file';
        fileInput.accept = 'image/png,image/jpeg,image/jpg';
        fileInput.style.display = 'none';
        document.body.appendChild(fileInput);
        
        fileInput.addEventListener('change', function(e) {
            const file = e.target.files[0];
            if (file) {
                const reader = new FileReader();
                reader.onload = function(event) {
                    const base64Image = event.target.result;
                    localStorage.setItem('photo_upload', base64Image);
                    photoCell.innerHTML = '<img src="' + base64Image + '" style="max-width: 100%; max-height: 130px; object-fit: contain;" alt="사진">';
                };
                reader.readAsDataURL(file);
            }
        });
        
        photoCell.addEventListener('click', function() {
            fileInput.click();
        });
    }
});

function printForm() {
    window.print();
}

function getAllFormData(formId) {
    const formIdValue = formId || 'application';
    const data = {};
    document.querySelectorAll('input[data-key][data-form-id="' + formIdValue + '"], textarea[data-key][data-form-id="' + formIdValue + '"]').forEach(function(input) {
        const key = input.getAttribute('data-key');
        if (input.type === 'checkbox') {
            data[key] = input.checked ? 'checked' : '';
        } else {
        data[key] = input.value;
        }
    });
    return data;
}


function resetForm(formId) {
    const formIdValue = formId || 'application';
    
    // 해당 form_id의 입력 필드만 초기화
    document.querySelectorAll('input[data-key][data-form-id="' + formIdValue + '"], textarea[data-key][data-form-id="' + formIdValue + '"]').forEach(function(input) {
        input.value = '';
        const key = input.getAttribute('data-key');
        localStorage.removeItem('formData_' + formIdValue + '_' + key);
        
        // 체크박스도 초기화
        if (input.type === 'checkbox') {
            input.checked = false;
        }
    });
    
    // 사진 초기화 (입사지원서에만 해당)
    const photoCell = document.getElementById('photo_cell_' + formIdValue);
    if (photoCell) {
        photoCell.innerHTML = '<div style="padding: 20px; color: #999; font-size: 9pt;">사진<br>클릭하여 업로드</div>';
        localStorage.removeItem('photo_upload_' + formIdValue);
    }
    
    // 페이지 새로고침하여 세션 상태 초기화
    if (window.parent && window.parent.location) {
        window.parent.location.reload();
    } else {
        window.location.reload();
    }
}
</script>
"""

# ============================================================================
# 6. 서식별 폼 렌더링 함수들
# ============================================================================

def render_application_form(form_id='application'):
    """입사지원서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    if f'language_rows_{form_id}' not in st.session_state:
        st.session_state[f'language_rows_{form_id}'] = 3
    if f'certificate_rows_{form_id}' not in st.session_state:
        st.session_state[f'certificate_rows_{form_id}'] = 3
    if f'career_rows_{form_id}' not in st.session_state:
        st.session_state[f'career_rows_{form_id}'] = 3
    if f'photo_{form_id}' not in st.session_state:
        st.session_state[f'photo_{form_id}'] = None
    
    
    # 컨트롤 버튼들
    col1, col2, col3 = st.columns(3)
    with col1:
        if st.button("➕ 외국어 행 추가", key=f"add_lang_{form_id}", use_container_width=True):
            st.session_state[f'language_rows_{form_id}'] += 1
            st.rerun()
    with col2:
        if st.button("➕ 자격증 행 추가", key=f"add_cert_{form_id}", use_container_width=True):
            st.session_state[f'certificate_rows_{form_id}'] += 1
            st.rerun()
    with col3:
        if st.button("➕ 경력 행 추가", key=f"add_career_{form_id}", use_container_width=True):
            st.session_state[f'career_rows_{form_id}'] += 1
            st.rerun()
    
    # 입사지원서 폼 생성 (기존 함수를 서식별로 수정)
    create_hwp_style_form_streamlit(form_id=form_id)

def render_personnel_form(form_id='personnel'):
    """인사기록부 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 인사기록부 폼 (임시로 빈 양식 표시)
    st.info("인사기록부 양식은 준비 중입니다.")
    st.markdown("""
    <div style="padding: 50px; text-align: center; border: 2px dashed #ccc; border-radius: 10px; margin: 20px 0;">
        <h3>인사기록부 양식</h3>
        <p>이 양식은 현재 개발 중입니다.</p>
    </div>
    """, unsafe_allow_html=True)

def render_labor_contract_form(form_id='standard_labor_contract'):
    """표준근로계약서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    employer_name = form_data.get('employer_name', '')
    employee_name = form_data.get('employee_name', '')
    start_year = form_data.get('start_year', '')
    start_month = form_data.get('start_month', '')
    start_day = form_data.get('start_day', '')
    workplace = form_data.get('workplace', '')
    job_description = form_data.get('job_description', '')
    work_start_hour = form_data.get('work_start_hour', '')
    work_start_minute = form_data.get('work_start_minute', '')
    work_end_hour = form_data.get('work_end_hour', '')
    work_end_minute = form_data.get('work_end_minute', '')
    break_start_hour = form_data.get('break_start_hour', '')
    break_start_minute = form_data.get('break_start_minute', '')
    break_end_hour = form_data.get('break_end_hour', '')
    break_end_minute = form_data.get('break_end_minute', '')
    work_days = form_data.get('work_days', '')
    weekly_holiday = form_data.get('weekly_holiday', '')
    monthly_wage = form_data.get('monthly_wage', '')
    bonus_yes = form_data.get('bonus_yes', '') == 'checked'
    bonus_no = form_data.get('bonus_no', '') == 'checked'
    bonus_amount = form_data.get('bonus_amount', '')
    other_allowance_yes = form_data.get('other_allowance_yes', '') == 'checked'
    other_allowance_no = form_data.get('other_allowance_no', '') == 'checked'
    other_allowance_amount = form_data.get('other_allowance_amount', '')
    payment_day = form_data.get('payment_day', '')
    payment_direct = form_data.get('payment_direct', '') == 'checked'
    payment_bank = form_data.get('payment_bank', '') == 'checked'
    employment_insurance = form_data.get('employment_insurance', '') == 'checked'
    industrial_accident = form_data.get('industrial_accident', '') == 'checked'
    national_pension = form_data.get('national_pension', '') == 'checked'
    health_insurance = form_data.get('health_insurance', '') == 'checked'
    contract_year = form_data.get('contract_year', '')
    contract_month = form_data.get('contract_month', '')
    contract_day = form_data.get('contract_day', '')
    company_name = form_data.get('company_name', '')
    employer_address = form_data.get('employer_address', '')
    employer_phone = form_data.get('employer_phone', '')
    representative = form_data.get('representative', '')
    employee_address = form_data.get('employee_address', '')
    employee_phone = form_data.get('employee_phone', '')
    employee_name_sign = form_data.get('employee_name_sign', '')
    
    # 체크박스 HTML 생성 함수
    def checkbox_html(key, checked=False):
        checked_attr = 'checked' if checked else ''
        return f'<input type="checkbox" data-key="{key}" data-form-id="{form_id}" {checked_attr} onchange="updateField(\'{key}\', this.checked ? \'checked\' : \'\', \'{form_id}\')" style="width: 15px; height: 15px; margin-right: 5px; vertical-align: middle;">'
    
    # HTML 테이블 생성
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: 100%; table-layout: fixed;">
        <colgroup>
            <col style="width: 140px;">
            <col style="width: auto;">
        </colgroup>
        <tr>
            <td colspan="2" style="text-align: center; font-size: 14pt; font-weight: bold; padding: 10px; background-color: #e7e6e6;">표준 근로계약서</td>
        </tr>
        <tr>
            <td colspan="2" style="text-align: center; padding: 8px 10px; font-size: 10pt; line-height: 1.6;">
                <input type="text" data-key="employer_name" data-form-id="{form_id}" value="{employer_name}" onchange="updateField('employer_name', this.value, '{form_id}')" style="width: 120px; border: none; border-bottom: 1px solid #000; text-align: center; font-size: 10pt; padding: 2px;">
                (이하 "사업주"라 함)과(와) 
                <input type="text" data-key="employee_name" data-form-id="{form_id}" value="{employee_name}" onchange="updateField('employee_name', this.value, '{form_id}')" style="width: 120px; border: none; border-bottom: 1px solid #000; text-align: center; font-size: 10pt; padding: 2px;">
                (이하 "근로자"라 함)은 다음과 같이 근로계약을 체결한다.
            </td>
        </tr>
        <tr>
            <td class="label-cell">근로개시일자</td>
            <td>
                20 <input type="text" data-key="start_year" data-form-id="{form_id}" value="{start_year}" onchange="updateField('start_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="start_month" data-form-id="{form_id}" value="{start_month}" onchange="updateField('start_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="start_day" data-form-id="{form_id}" value="{start_day}" onchange="updateField('start_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일 부터
            </td>
        </tr>
        <tr>
            <td class="label-cell">근무장소</td>
            <td><input type="text" data-key="workplace" data-form-id="{form_id}" value="{workplace}" onchange="updateField('workplace', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">업무내용</td>
            <td><input type="text" data-key="job_description" data-form-id="{form_id}" value="{job_description}" onchange="updateField('job_description', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">소정근로시간</td>
            <td>
                <input type="text" data-key="work_start_hour" data-form-id="{form_id}" value="{work_start_hour}" onchange="updateField('work_start_hour', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 시
                <input type="text" data-key="work_start_minute" data-form-id="{form_id}" value="{work_start_minute}" onchange="updateField('work_start_minute', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 분부터 
                <input type="text" data-key="work_end_hour" data-form-id="{form_id}" value="{work_end_hour}" onchange="updateField('work_end_hour', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 시
                <input type="text" data-key="work_end_minute" data-form-id="{form_id}" value="{work_end_minute}" onchange="updateField('work_end_minute', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 분까지 
                (휴게시간: <input type="text" data-key="break_start_hour" data-form-id="{form_id}" value="{break_start_hour}" onchange="updateField('break_start_hour', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 시
                <input type="text" data-key="break_start_minute" data-form-id="{form_id}" value="{break_start_minute}" onchange="updateField('break_start_minute', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 분 ~ 
                <input type="text" data-key="break_end_hour" data-form-id="{form_id}" value="{break_end_hour}" onchange="updateField('break_end_hour', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 시
                <input type="text" data-key="break_end_minute" data-form-id="{form_id}" value="{break_end_minute}" onchange="updateField('break_end_minute', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 분)
            </td>
        </tr>
        <tr>
            <td class="label-cell">근무일/휴일</td>
            <td>
                매주 <input type="text" data-key="work_days" data-form-id="{form_id}" value="{work_days}" onchange="updateField('work_days', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일(또는 매일 단위) 근무, 주휴일 매주 
                <input type="text" data-key="weekly_holiday" data-form-id="{form_id}" value="{weekly_holiday}" onchange="updateField('weekly_holiday', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 요일
            </td>
        </tr>
        <tr>
            <td rowspan="5" class="label-cell" style="vertical-align: middle; text-align: center;">임금</td>
            <td>
                월(일, 시간)급 : <input type="text" data-key="monthly_wage" data-form-id="{form_id}" value="{monthly_wage}" onchange="updateField('monthly_wage', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000;"> 원
            </td>
        </tr>
        <tr>
            <td>
                상여금 : {checkbox_html('bonus_yes', bonus_yes)} 있음 
                <input type="text" data-key="bonus_amount" data-form-id="{form_id}" value="{bonus_amount}" onchange="updateField('bonus_amount', this.value, '{form_id}')" style="width: 100px; border: none; border-bottom: 1px solid #000;"> 원, 
                {checkbox_html('bonus_no', bonus_no)} 없음
            </td>
        </tr>
        <tr>
            <td>
                기타급여 : {checkbox_html('other_allowance_yes', other_allowance_yes)} 있음 
                <input type="text" data-key="other_allowance_amount" data-form-id="{form_id}" value="{other_allowance_amount}" onchange="updateField('other_allowance_amount', this.value, '{form_id}')" style="width: 100px; border: none; border-bottom: 1px solid #000;"> 원, 
                {checkbox_html('other_allowance_no', other_allowance_no)} 없음
            </td>
        </tr>
        <tr>
            <td>
                임금지급일 : 매월(매주 또는 매일) <input type="text" data-key="payment_day" data-form-id="{form_id}" value="{payment_day}" onchange="updateField('payment_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일(휴일의 경우는 전일 지급)
            </td>
        </tr>
        <tr>
            <td>
                지급방법 : {checkbox_html('payment_direct', payment_direct)} 근로자에게 직접지급 
                {checkbox_html('payment_bank', payment_bank)} 근로자 명의 예금통장에 입금
            </td>
        </tr>
        <tr>
            <td class="label-cell">연차유급휴가</td>
            <td>연차유급휴가는 근로기준법에서 정하는 바에 따라 부여함.</td>
        </tr>
        <tr>
            <td class="label-cell">사회보험 적용여부</td>
            <td>
                {checkbox_html('employment_insurance', employment_insurance)} 고용보험 
                {checkbox_html('industrial_accident', industrial_accident)} 산재보험 
                {checkbox_html('national_pension', national_pension)} 국민연금 
                {checkbox_html('health_insurance', health_insurance)} 건강보험
            </td>
        </tr>
        <tr>
            <td colspan="2" class="label-cell" style="font-size: 12pt; padding: 10px;">특기사항</td>
        </tr>
        <tr>
            <td colspan="2" style="padding: 15px; line-height: 1.8; font-size: 11pt;">
                1) 근로계약서 교부: 사업주는 근로계약을 체결함에 있어 근로자의 청구가 있거나 없거나 관계없이 근로계약서를 작성하여 근로자에게 교부하여야 한다.<br><br>
                2) 근로계약, 취업규칙 등의 성실한 이행의무: 사업주와 근로자는 서로 신의에 따라 근로계약을 지키고, 취업규칙 및 단체협약을 성실히 이행하여야 한다.<br><br>
                3) 기타: 이 계약에 정하지 아니한 사항은 근로기준법 및 관계법령에 따른다.
            </td>
        </tr>
    </table>
    
    </table>
    
    <!-- 하단 날인 영역 (표 외부) -->
    <div style="text-align: center; margin-top: 15px; font-size: 11pt; line-height: 1.6;">
        20 <input type="text" data-key="contract_year" data-form-id="{form_id}" value="{contract_year}" onchange="updateField('contract_year', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center; font-size: 10pt;"> 년 
        <input type="text" data-key="contract_month" data-form-id="{form_id}" value="{contract_month}" onchange="updateField('contract_month', this.value, '{form_id}')" style="width: 35px; border: none; border-bottom: 1px solid #000; text-align: center; font-size: 10pt;"> 월 
        <input type="text" data-key="contract_day" data-form-id="{form_id}" value="{contract_day}" onchange="updateField('contract_day', this.value, '{form_id}')" style="width: 35px; border: none; border-bottom: 1px solid #000; text-align: center; font-size: 10pt;"> 일
    </div>
    
    <div style="display: flex; justify-content: space-between; margin-top: 15px; font-size: 10pt;">
        <div style="width: 48%;">
            <strong>사업주</strong><br>
            사업체명: <input type="text" data-key="company_name" data-form-id="{form_id}" value="{company_name}" onchange="updateField('company_name', this.value, '{form_id}')" style="width: 200px; border: none; border-bottom: 1px solid #000;"><br>
            주 소: <input type="text" data-key="employer_address" data-form-id="{form_id}" value="{employer_address}" onchange="updateField('employer_address', this.value, '{form_id}')" style="width: 250px; border: none; border-bottom: 1px solid #000;"><br>
            전화번호: <input type="text" data-key="employer_phone" data-form-id="{form_id}" value="{employer_phone}" onchange="updateField('employer_phone', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000;"><br>
            대 표 자: <input type="text" data-key="representative" data-form-id="{form_id}" value="{representative}" onchange="updateField('representative', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000;"> (인)
        </div>
        <div style="width: 48%;">
            <strong>근로자</strong><br>
            주 소: <input type="text" data-key="employee_address" data-form-id="{form_id}" value="{employee_address}" onchange="updateField('employee_address', this.value, '{form_id}')" style="width: 250px; border: none; border-bottom: 1px solid #000;"><br>
            연락처: <input type="text" data-key="employee_phone" data-form-id="{form_id}" value="{employee_phone}" onchange="updateField('employee_phone', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000;"><br>
            성 명: <input type="text" data-key="employee_name_sign" data-form-id="{form_id}" value="{employee_name_sign}" onchange="updateField('employee_name_sign', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000;"> (인)
        </div>
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 30px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (버튼이 보이도록 여유 공간 추가)
    # 표 내용 + 하단 날인 영역 + 버튼 영역을 고려하여 높이 설정
    estimated_height = 1150
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_personnel_record_card_form(form_id='personnel_record_card'):
    """인사기록카드 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    name = form_data.get('name', '')
    resident_number = form_data.get('resident_number', '')
    address = form_data.get('address', '')
    phone = form_data.get('phone', '')
    email = form_data.get('email', '')
    dependents = form_data.get('dependents', '')
    job_task = form_data.get('job_task', '')
    skills_qualifications = form_data.get('skills_qualifications', '')
    education = form_data.get('education', '')
    experience = form_data.get('experience', '')
    military_service = form_data.get('military_service', '')
    dismissal_date = form_data.get('dismissal_date', '')
    retirement_date = form_data.get('retirement_date', '')
    reason = form_data.get('reason', '')
    employment_date = form_data.get('employment_date', '')
    contract_period = form_data.get('contract_period', '')
    contract_renewal_date = form_data.get('contract_renewal_date', '')
    payday = form_data.get('payday', '')
    workplace_contract = form_data.get('workplace_contract', '')
    bonus_contract = form_data.get('bonus_contract', '')
    special_notes = form_data.get('special_notes', '')
    
    # HTML 테이블 생성
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: 100%; table-layout: fixed;">
        <colgroup>
            <col style="width: 140px;">
            <col style="width: auto;">
            <col style="width: 140px;">
            <col style="width: auto;">
        </colgroup>
        <tr>
            <td colspan="4" style="text-align: center; font-size: 14pt; font-weight: bold; padding: 10px; background-color: #e7e6e6;">인사기록카드</td>
        </tr>
        <tr>
            <td colspan="4" class="label-cell" style="font-size: 12pt; background-color: #e7e6e6;">인적사항</td>
        </tr>
        <tr>
            <td class="label-cell">성명</td>
            <td><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">주민등록번호</td>
            <td><input type="text" data-key="resident_number" data-form-id="{form_id}" value="{resident_number}" onchange="updateField('resident_number', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">주소</td>
            <td colspan="3"><input type="text" data-key="address" data-form-id="{form_id}" value="{address}" onchange="updateField('address', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">전화번호</td>
            <td><input type="text" data-key="phone" data-form-id="{form_id}" value="{phone}" onchange="updateField('phone', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">이메일</td>
            <td><input type="text" data-key="email" data-form-id="{form_id}" value="{email}" onchange="updateField('email', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">부양가족 수</td>
            <td><input type="text" data-key="dependents" data-form-id="{form_id}" value="{dependents}" onchange="updateField('dependents', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">종사업무</td>
            <td><input type="text" data-key="job_task" data-form-id="{form_id}" value="{job_task}" onchange="updateField('job_task', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" class="label-cell" style="font-size: 12pt; background-color: #e7e6e6;">이력사항</td>
        </tr>
        <tr>
            <td class="label-cell">기능 및 자격</td>
            <td><input type="text" data-key="skills_qualifications" data-form-id="{form_id}" value="{skills_qualifications}" onchange="updateField('skills_qualifications', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">최종학력</td>
            <td><input type="text" data-key="education" data-form-id="{form_id}" value="{education}" onchange="updateField('education', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">경력</td>
            <td><input type="text" data-key="experience" data-form-id="{form_id}" value="{experience}" onchange="updateField('experience', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">병역</td>
            <td><input type="text" data-key="military_service" data-form-id="{form_id}" value="{military_service}" onchange="updateField('military_service', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" class="label-cell" style="font-size: 12pt; background-color: #e7e6e6;">퇴직사항</td>
        </tr>
        <tr>
            <td class="label-cell">해고일</td>
            <td><input type="text" data-key="dismissal_date" data-form-id="{form_id}" value="{dismissal_date}" onchange="updateField('dismissal_date', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">퇴직일</td>
            <td><input type="text" data-key="retirement_date" data-form-id="{form_id}" value="{retirement_date}" onchange="updateField('retirement_date', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">사유</td>
            <td colspan="3"><input type="text" data-key="reason" data-form-id="{form_id}" value="{reason}" onchange="updateField('reason', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" class="label-cell" style="font-size: 12pt; background-color: #e7e6e6;">고용사항</td>
        </tr>
        <tr>
            <td class="label-cell">고용일(계약기간)</td>
            <td>
                <input type="text" data-key="employment_date" data-form-id="{form_id}" value="{employment_date}" onchange="updateField('employment_date', this.value, '{form_id}')" style="width: 120px; border: none; border-bottom: 1px solid #000;">
                (<input type="text" data-key="contract_period" data-form-id="{form_id}" value="{contract_period}" onchange="updateField('contract_period', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000;">)
            </td>
            <td class="label-cell">근로계약 갱신일</td>
            <td><input type="text" data-key="contract_renewal_date" data-form-id="{form_id}" value="{contract_renewal_date}" onchange="updateField('contract_renewal_date', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" class="label-cell" style="font-size: 12pt; background-color: #e7e6e6;">기타사항</td>
        </tr>
        <tr>
            <td class="label-cell">근로계약조건</td>
            <td colspan="3" style="padding: 8px;">
                급여지급일: <input type="text" data-key="payday" data-form-id="{form_id}" value="{payday}" onchange="updateField('payday', this.value, '{form_id}')" style="width: 100px; border: none; border-bottom: 1px solid #000;"> 
                근무장소: <input type="text" data-key="workplace_contract" data-form-id="{form_id}" value="{workplace_contract}" onchange="updateField('workplace_contract', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000;"> 
                상여금: <input type="text" data-key="bonus_contract" data-form-id="{form_id}" value="{bonus_contract}" onchange="updateField('bonus_contract', this.value, '{form_id}')" style="width: 200px; border: none; border-bottom: 1px solid #000;">
            </td>
        </tr>
        <tr>
            <td class="label-cell">특기사항<br>(교육·건강·휴직)</td>
            <td colspan="3"><textarea data-key="special_notes" data-form-id="{form_id}" onchange="updateField('special_notes', this.value, '{form_id}')" rows="4" style="resize: vertical; width: 100%; border: none;">{special_notes}</textarea></td>
        </tr>
    </table>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (인사기록카드는 내용이 많으므로 넉넉히 설정)
    estimated_height = 1300
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_employment_notice_form(form_id='employment_notice'):
    """채용통지서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    applicant_name = form_data.get('applicant_name', '')
    application_number = form_data.get('application_number', '')
    assembly_year = form_data.get('assembly_year', '')
    assembly_month = form_data.get('assembly_month', '')
    assembly_day = form_data.get('assembly_day', '')
    assembly_time = form_data.get('assembly_time', '')
    assembly_location = form_data.get('assembly_location', '')
    required_documents = form_data.get('required_documents', '')
    deadline_year = form_data.get('deadline_year', '')
    deadline_month = form_data.get('deadline_month', '')
    deadline_day = form_data.get('deadline_day', '')
    submission_department = form_data.get('submission_department', '')
    notice_year = form_data.get('notice_year', '')
    notice_month = form_data.get('notice_month', '')
    notice_day = form_data.get('notice_day', '')
    contact_department = form_data.get('contact_department', '')
    contact_name = form_data.get('contact_name', '')
    contact_phone = form_data.get('contact_phone', '')
    hospital_name = form_data.get('hospital_name', '')
    director_name = form_data.get('director_name', '')
    
    # HTML 테이블 생성
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: 100%; table-layout: fixed;">
        <tr>
            <td colspan="5" style="text-align: center; font-size: 14pt; font-weight: bold; padding: 10px; background-color: #e7e6e6;">채용통지서</td>
        </tr>
    </table>
    
    <div style="text-align: center; padding: 15px 0; font-size: 11pt; line-height: 1.6;">
        이번 당사에서 실시한 공개채용시험에 응시해 주셔서 다시 한번 감사드립니다.<br>
        당사의 채용 심사 결과 귀하를 채용하게 되었음을 통지하며, 그 상세 내용은 다음과 같습니다.
    </div>
    
    <table class="form-table" style="width: 100%; table-layout: fixed;">
        <colgroup>
            <col style="width: 140px;">
            <col style="width: 100px;">
            <col style="width: auto;">
            <col style="width: 100px;">
            <col style="width: auto;">
        </colgroup>
        <tr>
            <td class="label-cell">대상자</td>
            <td class="label-cell">성명</td>
            <td><input type="text" data-key="applicant_name" data-form-id="{form_id}" value="{applicant_name}" onchange="updateField('applicant_name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">응시번호</td>
            <td><input type="text" data-key="application_number" data-form-id="{form_id}" value="{application_number}" onchange="updateField('application_number', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">소집일시</td>
            <td colspan="4">
                20 <input type="text" data-key="assembly_year" data-form-id="{form_id}" value="{assembly_year}" onchange="updateField('assembly_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="assembly_month" data-form-id="{form_id}" value="{assembly_month}" onchange="updateField('assembly_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="assembly_day" data-form-id="{form_id}" value="{assembly_day}" onchange="updateField('assembly_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일 
                (<input type="text" data-key="assembly_time" data-form-id="{form_id}" value="{assembly_time}" onchange="updateField('assembly_time', this.value, '{form_id}')" style="width: 60px; border: none; border-bottom: 1px solid #000; text-align: center;"> 시)
            </td>
        </tr>
        <tr>
            <td class="label-cell">소집장소</td>
            <td colspan="4"><input type="text" data-key="assembly_location" data-form-id="{form_id}" value="{assembly_location}" onchange="updateField('assembly_location', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="3" style="vertical-align: top;">입사서류 내역</td>
            <td colspan="4" style="padding: 8px; height: 200px;">
                <textarea data-key="required_documents" data-form-id="{form_id}" onchange="updateField('required_documents', this.value, '{form_id}')" rows="8" style="resize: vertical; width: 100%; border: none; height: 100%;">{required_documents}</textarea>
            </td>
        </tr>
        <tr>
            <td class="label-cell">서류 제출기한</td>
            <td colspan="3">
                20 <input type="text" data-key="deadline_year" data-form-id="{form_id}" value="{deadline_year}" onchange="updateField('deadline_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="deadline_month" data-form-id="{form_id}" value="{deadline_month}" onchange="updateField('deadline_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="deadline_day" data-form-id="{form_id}" value="{deadline_day}" onchange="updateField('deadline_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일 까지
            </td>
        </tr>
        <tr>
            <td class="label-cell">제출부서</td>
            <td colspan="3"><input type="text" data-key="submission_department" data-form-id="{form_id}" value="{submission_department}" onchange="updateField('submission_department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
    </table>
    
    <div style="padding: 15px 0; font-size: 10pt; line-height: 1.6;">
        ※ 제출기간 내 입사서류를 보내주시지 않으면 채용이 취소됨을 알려드립니다.
    </div>
    
    <div style="text-align: center; padding: 10px 0; font-size: 11pt;">
        20 <input type="text" data-key="notice_year" data-form-id="{form_id}" value="{notice_year}" onchange="updateField('notice_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
        <input type="text" data-key="notice_month" data-form-id="{form_id}" value="{notice_month}" onchange="updateField('notice_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
        <input type="text" data-key="notice_day" data-form-id="{form_id}" value="{notice_day}" onchange="updateField('notice_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
    </div>
    
    <div style="display: flex; justify-content: flex-end; margin-top: 20px;">
        <table class="form-table" style="width: 400px; table-layout: fixed;">
            <colgroup>
                <col style="width: 100px;">
                <col style="width: 100px;">
                <col style="width: 200px;">
            </colgroup>
            <tr>
                <td class="label-cell" rowspan="3" style="vertical-align: middle;">문의처</td>
                <td class="label-cell">부서명</td>
                <td><input type="text" data-key="contact_department" data-form-id="{form_id}" value="{contact_department}" onchange="updateField('contact_department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            </tr>
            <tr>
                <td class="label-cell">성명</td>
                <td><input type="text" data-key="contact_name" data-form-id="{form_id}" value="{contact_name}" onchange="updateField('contact_name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            </tr>
            <tr>
                <td class="label-cell">전화번호</td>
                <td><input type="text" data-key="contact_phone" data-form-id="{form_id}" value="{contact_phone}" onchange="updateField('contact_phone', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            </tr>
        </table>
    </div>
    
    <div style="text-align: center; margin-top: 50px; font-family: 'Malgun Gothic', '맑은 고딕', 'Nanum Gothic', '나눔고딕', sans-serif;">
        <div style="font-size: 18pt; font-weight: bold; margin-bottom: 10px;">
            <input type="text" data-key="hospital_name" data-form-id="{form_id}" value="{hospital_name}" onchange="updateField('hospital_name', this.value, '{form_id}')" style="width: 300px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 18pt; font-weight: bold; padding: 5px;">
        </div>
        <div style="font-size: 14pt; margin-top: 15px;">
            원장 <input type="text" data-key="director_name" data-form-id="{form_id}" value="{director_name}" onchange="updateField('director_name', this.value, '{form_id}')" style="width: 120px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 14pt; padding: 3px;"> (인)
        </div>
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산
    estimated_height = 950
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_employment_certificate_form(form_id='employment_certificate'):
    """재직증명서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    document_number = form_data.get('document_number', '')
    name = form_data.get('name', '')
    birthdate = form_data.get('birthdate', '')
    address = form_data.get('address', '')
    phone = form_data.get('phone', '')
    email = form_data.get('email', '')
    department = form_data.get('department', '')
    position = form_data.get('position', '')
    employment_start_year = form_data.get('employment_start_year', '')
    employment_start_month = form_data.get('employment_start_month', '')
    employment_start_day = form_data.get('employment_start_day', '')
    employment_end_year = form_data.get('employment_end_year', '')
    employment_end_month = form_data.get('employment_end_month', '')
    employment_end_day = form_data.get('employment_end_day', '')
    employment_days = form_data.get('employment_days', '')
    purpose = form_data.get('purpose', '')
    remarks = form_data.get('remarks', '')
    certificate_year = form_data.get('certificate_year', '')
    certificate_month = form_data.get('certificate_month', '')
    certificate_day = form_data.get('certificate_day', '')
    contact_department = form_data.get('contact_department', '')
    contact_name = form_data.get('contact_name', '')
    contact_phone = form_data.get('contact_phone', '')
    hospital_name = form_data.get('hospital_name', '')
    director_name = form_data.get('director_name', '')
    
    # HTML 테이블 생성
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: 100%; table-layout: fixed;">
        <colgroup>
            <col style="width: 140px;">
            <col style="width: 100px;">
            <col style="width: auto;">
            <col style="width: 100px;">
            <col style="width: auto;">
        </colgroup>
        <tr>
            <td colspan="5" style="text-align: center; font-size: 14pt; font-weight: bold; padding: 10px; background-color: #e7e6e6;">재직증명서</td>
        </tr>
        <tr>
            <td class="label-cell">문서번호</td>
            <td colspan="4">제 <input type="text" data-key="document_number" data-form-id="{form_id}" value="{document_number}" onchange="updateField('document_number', this.value, '{form_id}')" style="width: 100px; border: none; border-bottom: 1px solid #000; text-align: center;"> 호</td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="3" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold;">인적사항</td>
            <td class="label-cell">성 명</td>
            <td><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">생년월일</td>
            <td><input type="text" data-key="birthdate" data-form-id="{form_id}" value="{birthdate}" onchange="updateField('birthdate', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">주 소</td>
            <td colspan="3"><input type="text" data-key="address" data-form-id="{form_id}" value="{address}" onchange="updateField('address', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">전화번호</td>
            <td><input type="text" data-key="phone" data-form-id="{form_id}" value="{phone}" onchange="updateField('phone', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">이메일</td>
            <td><input type="text" data-key="email" data-form-id="{form_id}" value="{email}" onchange="updateField('email', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="2" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold;">재직사항</td>
            <td class="label-cell">부서명</td>
            <td><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell">직위</td>
            <td><input type="text" data-key="position" data-form-id="{form_id}" value="{position}" onchange="updateField('position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell">재직기간</td>
            <td colspan="3">
                20 <input type="text" data-key="employment_start_year" data-form-id="{form_id}" value="{employment_start_year}" onchange="updateField('employment_start_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="employment_start_month" data-form-id="{form_id}" value="{employment_start_month}" onchange="updateField('employment_start_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="employment_start_day" data-form-id="{form_id}" value="{employment_start_day}" onchange="updateField('employment_start_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일 ~ 
                20 <input type="text" data-key="employment_end_year" data-form-id="{form_id}" value="{employment_end_year}" onchange="updateField('employment_end_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="employment_end_month" data-form-id="{form_id}" value="{employment_end_month}" onchange="updateField('employment_end_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="employment_end_day" data-form-id="{form_id}" value="{employment_end_day}" onchange="updateField('employment_end_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일 
                (<input type="text" data-key="employment_days" data-form-id="{form_id}" value="{employment_days}" onchange="updateField('employment_days', this.value, '{form_id}')" style="width: 80px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일간)
            </td>
        </tr>
        <tr>
            <td class="label-cell" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold;">용 도</td>
            <td colspan="4"><input type="text" data-key="purpose" data-form-id="{form_id}" value="{purpose}" onchange="updateField('purpose', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold;">비 고</td>
            <td colspan="4"><textarea data-key="remarks" data-form-id="{form_id}" onchange="updateField('remarks', this.value, '{form_id}')" rows="4" style="resize: vertical; width: 100%; border: none;">{remarks}</textarea></td>
        </tr>
    </table>
    
    <div style="text-align: center; padding: 15px 0; font-size: 11pt; line-height: 1.6;">
        위와 같이 재직하고 있음을 증명(확인)합니다.
    </div>
    
    <div style="text-align: center; padding: 10px 0; font-size: 11pt;">
        20 <input type="text" data-key="certificate_year" data-form-id="{form_id}" value="{certificate_year}" onchange="updateField('certificate_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
        <input type="text" data-key="certificate_month" data-form-id="{form_id}" value="{certificate_month}" onchange="updateField('certificate_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
        <input type="text" data-key="certificate_day" data-form-id="{form_id}" value="{certificate_day}" onchange="updateField('certificate_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
    </div>
    
    <div style="margin-top: 30px;">
        <div style="display: flex; justify-content: flex-end; margin-bottom: 40px;">
            <table class="form-table" style="width: 300px; table-layout: fixed;">
                <colgroup>
                    <col style="width: 80px;">
                    <col style="width: 80px;">
                    <col style="width: 140px;">
                </colgroup>
                <tr>
                    <td class="label-cell" rowspan="3" style="vertical-align: middle;">담당자</td>
                    <td class="label-cell">부서명</td>
                    <td><input type="text" data-key="contact_department" data-form-id="{form_id}" value="{contact_department}" onchange="updateField('contact_department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
                </tr>
                <tr>
                    <td class="label-cell">성명</td>
                    <td><input type="text" data-key="contact_name" data-form-id="{form_id}" value="{contact_name}" onchange="updateField('contact_name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
                </tr>
                <tr>
                    <td class="label-cell">연락처</td>
                    <td><input type="text" data-key="contact_phone" data-form-id="{form_id}" value="{contact_phone}" onchange="updateField('contact_phone', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
                </tr>
            </table>
        </div>
        <div style="text-align: center;">
            <div style="font-size: 18pt; font-weight: bold; margin-bottom: 10px;">
                <input type="text" data-key="hospital_name" data-form-id="{form_id}" value="{hospital_name}" onchange="updateField('hospital_name', this.value, '{form_id}')" style="width: 300px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 18pt; font-weight: bold; padding: 5px;">
            </div>
            <div style="font-size: 14pt; margin-top: 10px;">
                원장 <input type="text" data-key="director_name" data-form-id="{form_id}" value="{director_name}" onchange="updateField('director_name', this.value, '{form_id}')" style="width: 120px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 14pt; padding: 3px;"> (인)
            </div>
        </div>
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (고정 높이 850, 버퍼 30)
    estimated_height = 850
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_career_certificate_form(form_id='career_certificate'):
    """경력증명서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    issue_number = form_data.get('issue_number', '')
    name = form_data.get('name', '')
    resident_number = form_data.get('resident_number', '')
    address = form_data.get('address', '')
    company_name = form_data.get('company_name', '')
    business_number = form_data.get('business_number', '')
    department = form_data.get('department', '')
    position = form_data.get('position', '')
    job_responsibilities = form_data.get('job_responsibilities', '')
    service_years = form_data.get('service_years', '')
    issuing_department = form_data.get('issuing_department', '')
    issuing_position = form_data.get('issuing_position', '')
    issuing_name = form_data.get('issuing_name', '')
    issuing_phone = form_data.get('issuing_phone', '')
    purpose = form_data.get('purpose', '')
    certificate_year = form_data.get('certificate_year', '')
    certificate_month = form_data.get('certificate_month', '')
    certificate_day = form_data.get('certificate_day', '')
    hospital_name = form_data.get('hospital_name', '')
    director_name = form_data.get('director_name', '')
    
    # HTML 테이블 생성 (5열 그리드 시스템)
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: 98%; table-layout: fixed;">
        <colgroup>
            <col style="width: 140px;">
            <col style="width: 100px;">
            <col style="width: auto;">
            <col style="width: 100px;">
            <col style="width: auto;">
        </colgroup>
        <tr>
            <td colspan="4" style="text-align: center; font-size: 14pt; font-weight: bold; padding: 10px; background-color: #e7e6e6; border-top: 1px solid #000 !important; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">경력증명서</td>
            <td style="text-align: right; padding: 5px; font-size: 10pt; border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">발급번호: <input type="text" data-key="issue_number" data-form-id="{form_id}" value="{issue_number}" onchange="updateField('issue_number', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000; text-align: center;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="3" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">인적사항</td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">성명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">주민등록번호</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="resident_number" data-form-id="{form_id}" value="{resident_number}" onchange="updateField('resident_number', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">주소</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="address" data-form-id="{form_id}" value="{address}" onchange="updateField('address', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="5" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">경력사항</td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">회사명</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="company_name" data-form-id="{form_id}" value="{company_name}" onchange="updateField('company_name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">사업자등록번호</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="business_number" data-form-id="{form_id}" value="{business_number}" onchange="updateField('business_number', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">근무부서</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">직위</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="position" data-form-id="{form_id}" value="{position}" onchange="updateField('position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">담당업무</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="job_responsibilities" data-form-id="{form_id}" value="{job_responsibilities}" onchange="updateField('job_responsibilities', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">근무연한</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="service_years" data-form-id="{form_id}" value="{service_years}" onchange="updateField('service_years', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="2" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">발급부서</td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">부서명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_department" data-form-id="{form_id}" value="{issuing_department}" onchange="updateField('issuing_department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">직위</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_position" data-form-id="{form_id}" value="{issuing_position}" onchange="updateField('issuing_position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">성명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_name" data-form-id="{form_id}" value="{issuing_name}" onchange="updateField('issuing_name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">전화번호</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_phone" data-form-id="{form_id}" value="{issuing_phone}" onchange="updateField('issuing_phone', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="vertical-align: top; background-color: #e7e6e6; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">발급용도</td>
            <td colspan="4" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="purpose" data-form-id="{form_id}" value="{purpose}" onchange="updateField('purpose', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
    </table>
    
    <div style="text-align: center; padding: 15px 0; font-size: 11pt; line-height: 1.6; font-weight: bold;">
        위와 같이 경력을 증명합니다.
    </div>
    
    <div style="text-align: center; padding: 10px 0; font-size: 11pt;">
        <input type="text" data-key="certificate_year" data-form-id="{form_id}" value="{certificate_year}" onchange="updateField('certificate_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
        <input type="text" data-key="certificate_month" data-form-id="{form_id}" value="{certificate_month}" onchange="updateField('certificate_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
        <input type="text" data-key="certificate_day" data-form-id="{form_id}" value="{certificate_day}" onchange="updateField('certificate_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
    </div>
    
    <div style="text-align: center; margin-top: 40px;">
        <div style="font-size: 18pt; font-weight: bold; margin-bottom: 10px;">
            <input type="text" data-key="hospital_name" data-form-id="{form_id}" value="{hospital_name}" onchange="updateField('hospital_name', this.value, '{form_id}')" style="width: 300px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 18pt; font-weight: bold; padding: 5px;">
        </div>
        <div style="font-size: 14pt; margin-top: 10px;">
            대표원장 <input type="text" data-key="director_name" data-form-id="{form_id}" value="{director_name}" onchange="updateField('director_name', this.value, '{form_id}')" style="width: 120px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 14pt; padding: 3px;"> (인)
        </div>
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (콘텐츠 길이에 맞춰 최적화)
    estimated_height = 900
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_resignation_letter_form(form_id='resignation_letter'):
    """사직서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    department = form_data.get('department', '')
    position = form_data.get('position', '')
    name = form_data.get('name', '')
    employee_id = form_data.get('employee_id', '')
    address = form_data.get('address', '')
    phone = form_data.get('phone', '')
    join_year = form_data.get('join_year', '')
    join_month = form_data.get('join_month', '')
    join_day = form_data.get('join_day', '')
    job_responsibilities = form_data.get('job_responsibilities', '')
    resignation_year = form_data.get('resignation_year', '')
    resignation_month = form_data.get('resignation_month', '')
    resignation_day = form_data.get('resignation_day', '')
    resignation_type = form_data.get('resignation_type', '')
    resignation_reason = form_data.get('resignation_reason', '')
    submit_year = form_data.get('submit_year', '')
    submit_month = form_data.get('submit_month', '')
    submit_day = form_data.get('submit_day', '')
    submitter_name = form_data.get('submitter_name', '')
    hospital_name = form_data.get('hospital_name', '')
    director_name = form_data.get('director_name', '')
    
    # HTML 테이블 생성 (4열 그리드 시스템)
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: 98%; table-layout: fixed;">
        <colgroup>
            <col style="width: 140px;">
            <col style="width: auto;">
            <col style="width: 140px;">
            <col style="width: auto;">
        </colgroup>
        <tr>
            <td colspan="4" style="text-align: center; font-size: 14pt; font-weight: bold; padding: 10px; background-color: #e7e6e6; border-top: 1px solid #000 !important; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">사직서</td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">부서명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">직위</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="position" data-form-id="{form_id}" value="{position}" onchange="updateField('position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">성명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">사원번호</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="employee_id" data-form-id="{form_id}" value="{employee_id}" onchange="updateField('employee_id', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">주소</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="address" data-form-id="{form_id}" value="{address}" onchange="updateField('address', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">입사일자</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">
                20 <input type="text" data-key="join_year" data-form-id="{form_id}" value="{join_year}" onchange="updateField('join_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="join_month" data-form-id="{form_id}" value="{join_month}" onchange="updateField('join_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="join_day" data-form-id="{form_id}" value="{join_day}" onchange="updateField('join_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
            </td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">전화번호</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="phone" data-form-id="{form_id}" value="{phone}" onchange="updateField('phone', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">담당업무</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="job_responsibilities" data-form-id="{form_id}" value="{job_responsibilities}" onchange="updateField('job_responsibilities', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">퇴직예정일</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">
                20 <input type="text" data-key="resignation_year" data-form-id="{form_id}" value="{resignation_year}" onchange="updateField('resignation_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="resignation_month" data-form-id="{form_id}" value="{resignation_month}" onchange="updateField('resignation_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="resignation_day" data-form-id="{form_id}" value="{resignation_day}" onchange="updateField('resignation_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
            </td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">퇴직구분</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="resignation_type" data-form-id="{form_id}" value="{resignation_type}" onchange="updateField('resignation_type', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="vertical-align: top; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">퇴직사유</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; padding: 8px; height: 150px;">
                <textarea data-key="resignation_reason" data-form-id="{form_id}" onchange="updateField('resignation_reason', this.value, '{form_id}')" rows="6" style="resize: vertical; width: 100%; border: none; height: 100%;">{resignation_reason}</textarea>
            </td>
        </tr>
        <tr>
            <td class="label-cell" style="vertical-align: top; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">준수사항</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; padding: 10px; font-size: 10pt; line-height: 1.8; color: #666;">
                1) 본인은 퇴직에 따른 업무 인수인계를 철저히 하며 퇴사시까지 직무 책임을 다하겠습니다.<br>
                2) 재직시 업무상 지득한 회사의 제반 기밀사항을 타인에게 일절 누설하지 않겠습니다.<br>
                3) 근무복, 회사 비품 등 반환 물품(금품)은 퇴직일 전일까지 반환하겠습니다.<br>
                4) 상기 사항 위반 시 이유 여하를 막론하고 민, 형사상의 책임과 손해배상 의무를 지겠습니다.
            </td>
        </tr>
    </table>
    
    <div style="text-align: center; padding: 15px 0; font-size: 11pt; line-height: 1.6; font-weight: bold;">
        위와 같이 사직서를 제출합니다.
    </div>
    
    <div style="display: flex; justify-content: space-between; align-items: center; padding: 10px 0; font-size: 11pt;">
        <div style="text-align: center; flex: 1;">
            <input type="text" data-key="submit_year" data-form-id="{form_id}" value="{submit_year}" onchange="updateField('submit_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
            <input type="text" data-key="submit_month" data-form-id="{form_id}" value="{submit_month}" onchange="updateField('submit_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
            <input type="text" data-key="submit_day" data-form-id="{form_id}" value="{submit_day}" onchange="updateField('submit_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
        </div>
        <div style="text-align: right; margin-right: 20px;">
            위 본인 : <input type="text" data-key="submitter_name" data-form-id="{form_id}" value="{submitter_name}" onchange="updateField('submitter_name', this.value, '{form_id}')" style="width: 120px; border: none; border-bottom: 1px solid #000; text-align: center;"> (인)
        </div>
    </div>
    
    <div style="text-align: center; margin-top: 40px;">
        <div style="font-size: 18pt; font-weight: bold; margin-bottom: 10px;">
            <input type="text" data-key="hospital_name" data-form-id="{form_id}" value="{hospital_name}" onchange="updateField('hospital_name', this.value, '{form_id}')" style="width: 300px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 18pt; font-weight: bold; padding: 5px;">
        </div>
        <div style="font-size: 14pt; margin-top: 10px;">
            대표원장 <input type="text" data-key="director_name" data-form-id="{form_id}" value="{director_name}" onchange="updateField('director_name', this.value, '{form_id}')" style="width: 120px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 14pt; padding: 3px;"> (인)
        </div>
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (base_height 1050, 버퍼 30)
    base_height = 1050
    estimated_height = base_height + 30
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_leave_absence_report_form(form_id='leave_absence_report'):
    """휴가·결근계 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    employee_id = form_data.get('employee_id', '')
    department = form_data.get('department', '')
    name = form_data.get('name', '')
    reason = form_data.get('reason', '')
    annual_leave = form_data.get('annual_leave', '') == 'checked'
    half_day_morning = form_data.get('half_day_morning', '') == 'checked'
    half_day_afternoon = form_data.get('half_day_afternoon', '') == 'checked'
    menstrual_leave = form_data.get('menstrual_leave', '') == 'checked'
    special_leave = form_data.get('special_leave', '') == 'checked'
    period = form_data.get('period', '')
    early_leave_time = form_data.get('early_leave_time', '')
    contact = form_data.get('contact', '')
    hr_confirmation = form_data.get('hr_confirmation', '')
    other_type = form_data.get('other_type', '')
    submit_year = form_data.get('submit_year', '')
    submit_month = form_data.get('submit_month', '')
    submit_day = form_data.get('submit_day', '')
    
    # 체크박스 HTML 생성 함수
    def checkbox_html(key, checked):
        checked_attr = 'checked' if checked else ''
        return f'<input type="checkbox" data-key="{key}" data-form-id="{form_id}" {checked_attr} onchange="updateField(\'{key}\', this.checked ? \'checked\' : \'\', \'{form_id}\')" style="margin-right: 5px;">'
    
    # HTML 테이블 생성 (12열 그리드 시스템)
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: calc(100% - 2px); table-layout: fixed;">
        <colgroup>
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
            <col style="width: 8.33%;">
        </colgroup>
        <tr>
            <td colspan="4" rowspan="2" style="text-align: center; font-size: 16pt; font-weight: bold; padding: 20px; background-color: #e7e6e6; vertical-align: middle; border-top: 1px solid #000 !important; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">휴가·결근계</td>
            <td class="label-cell" colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-top: 1px solid #000 !important; height: 25px;">부서장</td>
            <td class="label-cell" colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-top: 1px solid #000 !important; height: 25px;">부장</td>
            <td class="label-cell" colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-top: 1px solid #000 !important; height: 25px;">원장</td>
            <td class="label-cell" colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-top: 1px solid #000 !important; height: 25px;">병원장</td>
        </tr>
        <tr>
            <td colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 60px;"></td>
            <td colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 60px;"></td>
            <td colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 60px;"></td>
            <td colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 60px;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-left: 1px solid #000 !important;">사번</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="employee_id" data-form-id="{form_id}" value="{employee_id}" onchange="updateField('employee_id', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">소속</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">성명</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-left: 1px solid #000 !important;">사유</td>
            <td colspan="11" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="reason" data-form-id="{form_id}" value="{reason}" onchange="updateField('reason', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="2" style="vertical-align: top; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-left: 1px solid #000 !important;">종류</td>
            <td class="label-cell" rowspan="2" style="vertical-align: middle; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">연차</td>
            <td rowspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; text-align: center; vertical-align: middle;">{checkbox_html('annual_leave', annual_leave)}</td>
            <td class="label-cell" colspan="5" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">반차</td>
            <td class="label-cell" rowspan="2" style="vertical-align: middle; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">생리휴가</td>
            <td rowspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; text-align: center; vertical-align: middle;">{checkbox_html('menstrual_leave', menstrual_leave)}</td>
            <td class="label-cell" rowspan="2" style="vertical-align: middle; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">경조</td>
            <td rowspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; text-align: center; vertical-align: middle;">{checkbox_html('special_leave', special_leave)}</td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">오전</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; text-align: center;">{checkbox_html('half_day_morning', half_day_morning)}</td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">오후</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; text-align: center;">{checkbox_html('half_day_afternoon', half_day_afternoon)}</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-left: 1px solid #000 !important;">기간</td>
            <td colspan="6" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="period" data-form-id="{form_id}" value="{period}" onchange="updateField('period', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">조퇴시간</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="early_leave_time" data-form-id="{form_id}" value="{early_leave_time}" onchange="updateField('early_leave_time', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; border-left: 1px solid #000 !important;">연락처</td>
            <td colspan="6" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="contact" data-form-id="{form_id}" value="{contact}" onchange="updateField('contact', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">인사담당확인</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="hr_confirmation" data-form-id="{form_id}" value="{hr_confirmation}" onchange="updateField('hr_confirmation', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
    </table>
    
    <div style="text-align: center; padding: 20px 0; font-size: 11pt; line-height: 1.8;">
        위와 같이 휴가·결근·조퇴(기타 <input type="text" data-key="other_type" data-form-id="{form_id}" value="{other_type}" onchange="updateField('other_type', this.value, '{form_id}')" style="width: 100px; border: none; border-bottom: 1px solid #000; text-align: center;"> ) 하고자 하오니 허가하여 주시기 바랍니다.
    </div>
    
    <div style="text-align: center; padding: 10px 0; font-size: 11pt;">
        <input type="text" data-key="submit_year" data-form-id="{form_id}" value="{submit_year}" onchange="updateField('submit_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
        <input type="text" data-key="submit_month" data-form-id="{form_id}" value="{submit_month}" onchange="updateField('submit_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
        <input type="text" data-key="submit_day" data-form-id="{form_id}" value="{submit_day}" onchange="updateField('submit_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
    </div>
    
    <div style="text-align: center; padding: 10px 0; font-size: 11pt; font-weight: bold;">
        병 원 장 귀 하
    </div>
    
    <div style="text-align: center; padding: 15px 0; font-size: 9pt; color: #666; line-height: 1.6;">
        ※ 휴가계는 3일전에 제출하여 주시기 바랍니다. 단, 조퇴는 즉시 제출
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (base_height 850, 버퍼 30)
    # 높이 계산 (고정 높이 850)
    estimated_height = 850
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_tardiness_absence_reason_form(form_id='tardiness_absence_reason'):
    """지각·결근 사유서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    department = form_data.get('department', '')
    name = form_data.get('name', '')
    date = form_data.get('date', '')
    reason = form_data.get('reason', '')
    write_date = form_data.get('write_date', '')
    write_name = form_data.get('write_name', '')
    
    # HTML 테이블 생성 (2열 그리드 시스템)
    html_table = f'''
    <div class="document-container">
    <div style="text-align: center; font-size: 18pt; font-weight: bold; padding: 20px 0; margin-bottom: 10px;">
        &lt;지각&gt;, &lt;결근&gt; 사유서
    </div>
    <table class="form-table" style="width: calc(100% - 2px); table-layout: fixed;">
        <colgroup>
            <col style="width: 15%;">
            <col style="width: 35%;">
            <col style="width: 15%;">
            <col style="width: 35%;">
        </colgroup>
        <tr>
            <td class="label-cell" style="border-top: 1px solid #000 !important; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">소속</td>
            <td style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">성명</td>
            <td style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">날짜</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="date" data-form-id="{form_id}" value="{date}" onchange="updateField('date', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" style="text-align: center; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px; background-color: #f2f2f2; font-weight: bold;">사유 &lt; 아래에 기재해주세요 &gt;</td>
        </tr>
        <tr>
            <td colspan="4" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 250px; padding: 10px;">
                <textarea data-key="reason" data-form-id="{form_id}" onchange="updateField('reason', this.value, '{form_id}')" style="width: 100%; height: 100%; border: none; resize: none; font-family: inherit; font-size: inherit;">{reason}</textarea>
            </td>
        </tr>
        <tr>
            <td class="label-cell" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 40px;">작성날짜 및 성명</td>
            <td colspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; text-align: center;">
                <span style="display: inline-block; margin-right: 5px;">날짜</span>
                <input type="text" data-key="write_date" data-form-id="{form_id}" value="{write_date}" onchange="updateField('write_date', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;">
            </td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; text-align: right; padding-right: 20px;">
                <span>(인)</span>
            </td>
        </tr>
    </table>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (base_height 750, 버퍼 30)
    base_height = 750
    estimated_height = base_height + 30
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_apology_letter_form(form_id='apology_letter'):
    """시말서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    department = form_data.get('department', '')
    position = form_data.get('position', '')
    name = form_data.get('name', '')
    violation_details = form_data.get('violation_details', '')
    signer_name = form_data.get('signer_name', '')
    year = form_data.get('year', '')
    month = form_data.get('month', '')
    day = form_data.get('day', '')
    
    # HTML 테이블 생성 (2열 그리드 시스템)
    html_table = f'''
    <div class="document-container">
    <div style="text-align: center; font-size: 18pt; font-weight: bold; padding: 20px 0; margin-bottom: 10px;">
        시 말 서
    </div>
    <table class="form-table" style="width: calc(100% - 2px); table-layout: fixed;">
        <colgroup>
            <col style="width: 15%;">
            <col style="width: 35%;">
            <col style="width: 15%;">
            <col style="width: 35%;">
        </colgroup>
        <tr>
            <td class="label-cell" style="border-top: 1px solid #000 !important; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">소속</td>
            <td style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">직책</td>
            <td style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="position" data-form-id="{form_id}" value="{position}" onchange="updateField('position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">성명</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; padding: 15px; text-align: center; font-size: 9.5pt; line-height: 1.8;">
                상기 본인은 사규를 준수하고 맡은바 책임과 의무를 다하여 성실히 복무하여야 함에도 불구하고 아래와 같이 회사의 관련 규정을 위반하여 이에 시말서를 제출하고 그에 따른 처벌을 감수하며 차후 본건을 계기로 과오의 재발이 없을 것임을 서약합니다.
            </td>
        </tr>
        <tr>
            <td colspan="4" style="text-align: center; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px; background-color: #f2f2f2; font-weight: bold;">위 반 내 용</td>
        </tr>
        <tr>
            <td colspan="4" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 300px; padding: 10px;">
                <textarea data-key="violation_details" data-form-id="{form_id}" placeholder="(상세한 기출요청)" onchange="updateField('violation_details', this.value, '{form_id}')" style="width: 100%; height: 100%; border: none; resize: none; font-family: inherit; font-size: inherit;">{violation_details}</textarea>
            </td>
        </tr>
    </table>
    
    <div style="text-align: center; padding: 20px 0; font-size: 11pt; line-height: 1.8;">
        상기 내용은 사실이 틀림없음을 확인하며 본 시말서를 제출합니다.
    </div>
    
    <div style="text-align: right; padding: 10px 0; font-size: 11pt;">
        <input type="text" data-key="year" data-form-id="{form_id}" value="{year}" onchange="updateField('year', this.value, '{form_id}')" style="width: 60px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 년 
        <input type="text" data-key="month" data-form-id="{form_id}" value="{month}" onchange="updateField('month', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 월 
        <input type="text" data-key="day" data-form-id="{form_id}" value="{day}" onchange="updateField('day', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 일
    </div>
    
    <div style="text-align: center; padding: 30px 0; font-size: 11pt;">
        <div style="margin-bottom: 15px;">
            <input type="text" data-key="signer_name" data-form-id="{form_id}" value="{signer_name}" onchange="updateField('signer_name', this.value, '{form_id}')" style="width: 300px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;">
        </div>
        <div>
            <span>(인)</span>
        </div>
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (base_height 1000, 버퍼 30)
    base_height = 1000
    estimated_height = base_height + 30
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_leave_application_form(form_id='leave_application'):
    """휴직신청서 폼 렌더링"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    department = form_data.get('department', '')
    position = form_data.get('position', '')
    name = form_data.get('name', '')
    employee_id = form_data.get('employee_id', '')
    address = form_data.get('address', '')
    phone = form_data.get('phone', '')
    email = form_data.get('email', '')
    start_year = form_data.get('start_year', '')
    start_month = form_data.get('start_month', '')
    start_day = form_data.get('start_day', '')
    end_year = form_data.get('end_year', '')
    end_month = form_data.get('end_month', '')
    end_day = form_data.get('end_day', '')
    leave_days = form_data.get('leave_days', '')
    leave_reason = form_data.get('leave_reason', '')
    submit_year = form_data.get('submit_year', '')
    submit_month = form_data.get('submit_month', '')
    submit_day = form_data.get('submit_day', '')
    applicant_name = form_data.get('applicant_name', '')
    
    # HTML 테이블 생성 (4열 그리드 시스템)
    html_table = f'''
    <div class="document-container">
    <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 10px;">
        <div style="flex: 1; text-align: center; font-size: 18pt; font-weight: bold; padding: 20px 0;">
            휴직신청서
        </div>
        <div style="width: 200px; margin-left: 20px;">
            <table style="width: 100%; border-collapse: collapse; border: 1px solid #000;">
                <tr>
                    <td style="border: 1px solid #000; height: 30px; text-align: center; font-size: 9pt; background-color: #f2f2f2;">부서장</td>
                    <td style="border: 1px solid #000; height: 30px; text-align: center; font-size: 9pt; background-color: #f2f2f2;">부장</td>
                    <td style="border: 1px solid #000; height: 30px; text-align: center; font-size: 9pt; background-color: #f2f2f2;">원장</td>
                    <td style="border: 1px solid #000; height: 30px; text-align: center; font-size: 9pt; background-color: #f2f2f2;">병원장</td>
                </tr>
                <tr>
                    <td style="border: 1px solid #000; height: 60px;"></td>
                    <td style="border: 1px solid #000; height: 60px;"></td>
                    <td style="border: 1px solid #000; height: 60px;"></td>
                    <td style="border: 1px solid #000; height: 60px;"></td>
                </tr>
            </table>
        </div>
    </div>
    <table class="form-table" style="width: calc(100% - 2px); table-layout: fixed;">
        <colgroup>
            <col style="width: 12%;">
            <col style="width: 38%;">
            <col style="width: 12%;">
            <col style="width: 38%;">
        </colgroup>
        <tr>
            <td class="label-cell" style="border-top: 1px solid #000 !important; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">부서명</td>
            <td style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">직위</td>
            <td style="border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="position" data-form-id="{form_id}" value="{position}" onchange="updateField('position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">성명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">사원번호</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="employee_id" data-form-id="{form_id}" value="{employee_id}" onchange="updateField('employee_id', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">주소</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="address" data-form-id="{form_id}" value="{address}" onchange="updateField('address', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">연락처</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">
                <span style="margin-right: 5px;">H.P</span>
                <input type="text" data-key="phone" data-form-id="{form_id}" value="{phone}" onchange="updateField('phone', this.value, '{form_id}')" style="width: calc(100% - 50px); border: none;">
            </td>
            <td class="label-cell" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">E-Mail</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="email" data-form-id="{form_id}" value="{email}" onchange="updateField('email', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 35px;">휴직기간</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; padding: 5px;">
                <input type="text" data-key="start_year" data-form-id="{form_id}" value="{start_year}" onchange="updateField('start_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 년 
                <input type="text" data-key="start_month" data-form-id="{form_id}" value="{start_month}" onchange="updateField('start_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 월 
                <input type="text" data-key="start_day" data-form-id="{form_id}" value="{start_day}" onchange="updateField('start_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 일 ~ 
                <input type="text" data-key="end_year" data-form-id="{form_id}" value="{end_year}" onchange="updateField('end_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 년 
                <input type="text" data-key="end_month" data-form-id="{form_id}" value="{end_month}" onchange="updateField('end_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 월 
                <input type="text" data-key="end_day" data-form-id="{form_id}" value="{end_day}" onchange="updateField('end_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 일 
                (<input type="text" data-key="leave_days" data-form-id="{form_id}" value="{leave_days}" onchange="updateField('leave_days', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 일간)
            </td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="2" style="border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; vertical-align: middle; text-align: center;">휴직사유</td>
            <td colspan="3" rowspan="2" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important; height: 250px; padding: 10px;">
                <textarea data-key="leave_reason" data-form-id="{form_id}" onchange="updateField('leave_reason', this.value, '{form_id}')" style="width: 100%; height: 100%; border: none; resize: none; font-family: inherit; font-size: inherit;">{leave_reason}</textarea>
            </td>
        </tr>
        <tr></tr>
    </table>
    
    <div style="text-align: left; padding: 15px 0; font-size: 10pt; color: #666;">
        ※ 질병인 경우 진단서를 첨부할 것.
    </div>
    
    <div style="text-align: center; padding: 15px 0; font-size: 11pt; line-height: 1.8;">
        위와 같이 휴직원을 제출하오니 검토 후 승인하여 주시기 바랍니다.
    </div>
    
    <div style="text-align: center; padding: 10px 0; font-size: 11pt;">
        <input type="text" data-key="submit_year" data-form-id="{form_id}" value="{submit_year}" onchange="updateField('submit_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 년 
        <input type="text" data-key="submit_month" data-form-id="{form_id}" value="{submit_month}" onchange="updateField('submit_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 월 
        <input type="text" data-key="submit_day" data-form-id="{form_id}" value="{submit_day}" onchange="updateField('submit_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> 일
    </div>
    
    <div style="text-align: right; padding: 20px 0; font-size: 11pt;">
        신청인 : <input type="text" data-key="applicant_name" data-form-id="{form_id}" value="{applicant_name}" onchange="updateField('applicant_name', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000; text-align: center; display: inline-block;"> (인)
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (base_height 1000, 버퍼 30)
    base_height = 1000
    estimated_height = base_height + 30
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_retirement_certificate_form(form_id='retirement_certificate'):
    """퇴직증명서 폼 렌더링 (병원 전용)"""
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 세션 상태에서 데이터 가져오기
    form_data = st.session_state.get(f'form_data_{form_id}', {})
    
    # 필드 값 가져오기
    issue_number = form_data.get('issue_number', '')
    name = form_data.get('name', '')
    resident_number = form_data.get('resident_number', '')
    address = form_data.get('address', '')
    company_name = form_data.get('company_name', '')
    business_number = form_data.get('business_number', '')
    department = form_data.get('department', '')
    position = form_data.get('position', '')
    start_year = form_data.get('start_year', '')
    start_month = form_data.get('start_month', '')
    start_day = form_data.get('start_day', '')
    end_year = form_data.get('end_year', '')
    end_month = form_data.get('end_month', '')
    end_day = form_data.get('end_day', '')
    service_period = form_data.get('service_period', '')
    issuing_department = form_data.get('issuing_department', '')
    issuing_position = form_data.get('issuing_position', '')
    issuing_name = form_data.get('issuing_name', '')
    issuing_phone = form_data.get('issuing_phone', '')
    resignation_reason = form_data.get('resignation_reason', '')
    purpose = form_data.get('purpose', '')
    certificate_year = form_data.get('certificate_year', '')
    certificate_month = form_data.get('certificate_month', '')
    certificate_day = form_data.get('certificate_day', '')
    hospital_name = form_data.get('hospital_name', '')
    director_name = form_data.get('director_name', '')
    
    # HTML 테이블 생성 (5열 그리드 시스템)
    html_table = f'''
    <div class="document-container">
    <table class="form-table" style="width: 98%; table-layout: fixed; border-collapse: separate;">
        <colgroup>
            <col style="width: 140px;">
            <col style="width: 100px;">
            <col style="width: auto;">
            <col style="width: 100px;">
            <col style="width: auto;">
        </colgroup>
        <tr>
            <td colspan="4" style="text-align: center; font-size: 14pt; font-weight: bold; padding: 10px; background-color: #e7e6e6; border-top: 1px solid #000 !important; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">퇴직증명서</td>
            <td style="text-align: right; padding: 5px; font-size: 10pt; border-top: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">발급번호: <input type="text" data-key="issue_number" data-form-id="{form_id}" value="{issue_number}" onchange="updateField('issue_number', this.value, '{form_id}')" style="width: 150px; border: none; border-bottom: 1px solid #000; text-align: center;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="3" style="vertical-align: top; background-color: #f2f2f2; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">인적사항</td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">성명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="name" data-form-id="{form_id}" value="{name}" onchange="updateField('name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">주민등록번호</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="resident_number" data-form-id="{form_id}" value="{resident_number}" onchange="updateField('resident_number', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">주소</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="address" data-form-id="{form_id}" value="{address}" onchange="updateField('address', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td colspan="4" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="5" style="vertical-align: top; background-color: #f2f2f2; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">재직사항</td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">회사명</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="company_name" data-form-id="{form_id}" value="{company_name}" onchange="updateField('company_name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">사업자등록번호</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="business_number" data-form-id="{form_id}" value="{business_number}" onchange="updateField('business_number', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">부서명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="department" data-form-id="{form_id}" value="{department}" onchange="updateField('department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">직위</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="position" data-form-id="{form_id}" value="{position}" onchange="updateField('position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">입사일</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">
                <input type="text" data-key="start_year" data-form-id="{form_id}" value="{start_year}" onchange="updateField('start_year', this.value, '{form_id}')" placeholder="20  .  .  ." style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="start_month" data-form-id="{form_id}" value="{start_month}" onchange="updateField('start_month', this.value, '{form_id}')" placeholder="  ." style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="start_day" data-form-id="{form_id}" value="{start_day}" onchange="updateField('start_day', this.value, '{form_id}')" placeholder="  ." style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
            </td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">퇴사일</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">
                <input type="text" data-key="end_year" data-form-id="{form_id}" value="{end_year}" onchange="updateField('end_year', this.value, '{form_id}')" placeholder="20  .  .  ." style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
                <input type="text" data-key="end_month" data-form-id="{form_id}" value="{end_month}" onchange="updateField('end_month', this.value, '{form_id}')" placeholder="  ." style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
                <input type="text" data-key="end_day" data-form-id="{form_id}" value="{end_day}" onchange="updateField('end_day', this.value, '{form_id}')" placeholder="  ." style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
            </td>
        </tr>
        <tr>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">근속기간</td>
            <td colspan="3" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="service_period" data-form-id="{form_id}" value="{service_period}" onchange="updateField('service_period', this.value, '{form_id}')" placeholder="00년 00개월" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" rowspan="2" style="vertical-align: top; background-color: #f2f2f2; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">발급부서</td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">부서명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_department" data-form-id="{form_id}" value="{issuing_department}" onchange="updateField('issuing_department', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">직위</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_position" data-form-id="{form_id}" value="{issuing_position}" onchange="updateField('issuing_position', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">성명</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_name" data-form-id="{form_id}" value="{issuing_name}" onchange="updateField('issuing_name', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
            <td class="label-cell" style="background-color: #f2f2f2; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">전화번호</td>
            <td style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="issuing_phone" data-form-id="{form_id}" value="{issuing_phone}" onchange="updateField('issuing_phone', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="vertical-align: top; background-color: #f2f2f2; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">퇴직사유</td>
            <td colspan="4" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="resignation_reason" data-form-id="{form_id}" value="{resignation_reason}" onchange="updateField('resignation_reason', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
        <tr>
            <td class="label-cell" style="vertical-align: top; background-color: #f2f2f2; font-weight: bold; border-left: 1px solid #000 !important; border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;">발급용도</td>
            <td colspan="4" style="border-right: 1px solid #000 !important; border-bottom: 1px solid #000 !important;"><input type="text" data-key="purpose" data-form-id="{form_id}" value="{purpose}" onchange="updateField('purpose', this.value, '{form_id}')" style="width: 100%; border: none;"></td>
        </tr>
    </table>
    
    <div style="text-align: center; padding: 15px 0; font-size: 11pt; line-height: 1.6; font-weight: bold;">
        상기인은 당사에 재직하였음을 증명합니다.
    </div>
    
    <div style="text-align: center; padding: 10px 0; font-size: 11pt;">
        <input type="text" data-key="certificate_year" data-form-id="{form_id}" value="{certificate_year}" onchange="updateField('certificate_year', this.value, '{form_id}')" style="width: 50px; border: none; border-bottom: 1px solid #000; text-align: center;"> 년 
        <input type="text" data-key="certificate_month" data-form-id="{form_id}" value="{certificate_month}" onchange="updateField('certificate_month', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 월 
        <input type="text" data-key="certificate_day" data-form-id="{form_id}" value="{certificate_day}" onchange="updateField('certificate_day', this.value, '{form_id}')" style="width: 40px; border: none; border-bottom: 1px solid #000; text-align: center;"> 일
    </div>
    
    <div style="text-align: center; margin-top: 40px;">
        <div style="font-size: 18pt; font-weight: bold; margin-bottom: 10px;">
            <input type="text" data-key="hospital_name" data-form-id="{form_id}" value="{hospital_name}" onchange="updateField('hospital_name', this.value, '{form_id}')" style="width: 300px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 18pt; font-weight: bold; padding: 5px;">
        </div>
        <div style="font-size: 14pt; margin-top: 10px;">
            대표원장 <input type="text" data-key="director_name" data-form-id="{form_id}" value="{director_name}" onchange="updateField('director_name', this.value, '{form_id}')" style="width: 120px; text-align: center; border: none; border-bottom: 1px solid #000; font-size: 14pt; padding: 3px;"> (인)
        </div>
    </div>
    
    <div class="no-print" style="text-align: center; margin-top: 20px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;">
        <button onclick="printForm()" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #4CAF50; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🖨️ 인쇄
        </button>
        <button onclick="resetForm('{form_id}')" style="
            flex: 1;
            min-width: 200px;
            max-width: 400px;
            padding: 12px; 
            background-color: #2196F3; 
            color: white; 
            border: none; 
            border-radius: 8px; 
            font-size: 16px; 
            font-weight: bold; 
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
        ">
            🔄 새 양식 작성
        </button>
    </div>
    </div>
    '''
    
    # HTML을 components.html로 렌더링
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        {HWP_STYLE_CSS}
        {FORM_UPDATE_JS}
    </head>
    <body>
        {html_table}
    </body>
    </html>
    """
    
    # 높이 계산 (base_height 900, 버퍼 30)
    base_height = 900
    estimated_height = base_height + 30
    
    components.html(full_html, height=estimated_height, scrolling=True)

def render_standard_form(form_id='standard'):
    """표준 서식 렌더링 (공통 템플릿)"""
    # 표준근로계약서는 별도 함수로 처리
    if form_id == 'standard_labor_contract':
        render_labor_contract_form(form_id=form_id)
        return
    
    # 인사기록카드는 별도 함수로 처리
    if form_id == 'personnel_record_card':
        render_personnel_record_card_form(form_id=form_id)
        return
    
    # 채용통지서는 별도 함수로 처리
    if form_id == 'employment_notice':
        render_employment_notice_form(form_id=form_id)
        return
    
    # 재직증명서는 별도 함수로 처리
    if form_id == 'employment_certificate':
        render_employment_certificate_form(form_id=form_id)
        return
    
    # 경력증명서는 별도 함수로 처리
    if form_id == 'career_certificate':
        render_career_certificate_form(form_id=form_id)
        return
    
    # 사직서는 별도 함수로 처리
    if form_id == 'resignation_letter':
        render_resignation_letter_form(form_id=form_id)
        return
    
    # 휴가·결근계는 별도 함수로 처리
    if form_id == 'leave_absence_report':
        render_leave_absence_report_form(form_id=form_id)
        return
    
    # 지각·결근 사유서는 별도 함수로 처리
    if form_id == 'tardiness_absence_reason':
        render_tardiness_absence_reason_form(form_id=form_id)
        return
    
    # 시말서는 별도 함수로 처리
    if form_id == 'apology_letter':
        render_apology_letter_form(form_id=form_id)
        return
    
    # 휴직신청서는 별도 함수로 처리
    if form_id == 'leave_application':
        render_leave_application_form(form_id=form_id)
        return
    
    # 퇴직증명서는 별도 함수로 처리
    if form_id == 'retirement_certificate':
        render_retirement_certificate_form(form_id=form_id)
        return
    
    # 서식별 세션 상태 초기화
    if f'form_data_{form_id}' not in st.session_state:
        st.session_state[f'form_data_{form_id}'] = {}
    
    # 서식 이름 매핑
    form_names = {
        "daily_labor_contract": "일용근로계약서",
        "part_time_labor_contract": "단시간근로계약서",
        "personnel_record_card": "인사기록카드",
        "employment_notice": "채용통지서",
        "career_certificate": "경력증명서",
        "employment_certificate": "재직증명서",
        "resignation_letter": "사직서",
        "leave_letter": "휴직서",
        "parental_leave_letter": "육아휴직서",
        "retirement_certificate": "퇴직증명서"
    }
    
    form_name = form_names.get(form_id, "서식")
    
    # 임시로 빈 양식 표시
    st.info(f"{form_name} 양식은 준비 중입니다.")
    st.markdown(f"""
    <div style="padding: 50px; text-align: center; border: 2px dashed #ccc; border-radius: 10px; margin: 20px 0;">
        <h3>{form_name}</h3>
        <p>이 양식은 현재 개발 중입니다.</p>
    </div>
        """, unsafe_allow_html=True)
        
# ============================================================================
# 7. 메인 앱
# ============================================================================
def main():
    # ========================================================================
    # 공통 상단 영역 (모든 서식에서 공통으로 표시)
    # ========================================================================
    st.markdown(HWP_STYLE_CSS, unsafe_allow_html=True)
    st.markdown(FORM_UPDATE_JS, unsafe_allow_html=True)
    
    # ========================================================================
    # 사이드바 메뉴
    # ========================================================================
    with st.sidebar:
        st.header("📋 서식 선택")
        selected_form = st.selectbox(
            "서식을 선택하세요",
            [
                "1. 입사지원서",
                "2. 표준근로계약서",
                "3. 인사기록카드",
                "4. 채용통지서",
                "5. 경력증명서",
                "6. 재직증명서",
                "7. 사직서",
                "8. 휴가·결근계",
                "9. 지각·결근 사유서",
                "10. 시말서",
                "11. 휴직신청서",
                "12. 퇴직증명서"
            ],
            key="form_selector"
        )
    
    # ========================================================================
    # 선택된 서식에 따라 타이틀 결정
    # ========================================================================
    form_titles = {
        "1. 입사지원서": "📝 입사지원서 작성",
        "2. 표준근로계약서": "📄 표준근로계약서 작성",
        "3. 인사기록카드": "📋 인사기록카드 작성",
        "4. 채용통지서": "📝 채용통지서 작성",
        "5. 경력증명서": "📄 경력증명서 작성",
        "6. 재직증명서": "📄 재직증명서 작성",
        "7. 사직서": "📝 사직서 작성",
        "8. 휴가·결근계": "📝 휴가·결근계 작성",
        "9. 지각·결근 사유서": "📝 지각·결근 사유서 작성",
        "10. 시말서": "📝 시말서 작성",
        "11. 휴직신청서": "📝 휴직신청서 작성",
        "12. 퇴직증명서": "📄 퇴직증명서 작성"
    }
    
    page_title = form_titles.get(selected_form, "📝 서식 작성")
    
    # 상단 타이틀 영역 (링크 버튼 포함)
    st.markdown(f"""
    <div class="no-print" style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px; padding: 10px 0;">
        <div style="width: 150px;">
            <a href="https://cafe.naver.com/anesinformation" target="_blank" style="text-decoration: none;">
                <button style="
                    width: 100%; 
                    padding: 10px 15px; 
                    background-color: #ff4b4b; 
                    color: white; 
                    border: none; 
                    border-radius: 5px; 
                    cursor: pointer; 
                    font-weight: bold;
                    font-size: 14px;
                    transition: background-color 0.3s ease, transform 0.1s ease;
                    box-shadow: 0 2px 4px rgba(0,0,0,0.1);
                " onmouseover="this.style.backgroundColor='#e63946'; this.style.transform='scale(1.02)'" 
                   onmouseout="this.style.backgroundColor='#ff4b4b'; this.style.transform='scale(1)'">
                    [개원비밀공간]
                </button>
            </a>
        </div>
        <div style="flex-grow: 1; text-align: center;">
            <h2 style="margin: 0; color: #333;">{page_title}</h2>
        </div>
        <div style="width: 150px;">
            <a href="https://cafe.naver.com/medimanager1" target="_blank" style="text-decoration: none;">
                <button style="
                    width: 100%; 
                    padding: 10px 15px; 
                    background-color: #28a745; 
                    color: white; 
                    border: none; 
                    border-radius: 5px; 
                    cursor: pointer; 
                    font-weight: bold;
                    font-size: 14px;
                    transition: background-color 0.3s ease, transform 0.1s ease;
                    box-shadow: 0 2px 4px rgba(0,0,0,0.1);
                " onmouseover="this.style.backgroundColor='#218838'; this.style.transform='scale(1.02)'" 
                   onmouseout="this.style.backgroundColor='#28a745'; this.style.transform='scale(1)'">
                    [메디매니져]
                </button>
            </a>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    # ========================================================================
    # 선택된 서식에 따라 조건부 렌더링
    # ========================================================================
    form_mapping = {
        "1. 입사지원서": ("application", render_application_form),
        "2. 표준근로계약서": ("standard_labor_contract", render_standard_form),
        "3. 인사기록카드": ("personnel_record_card", render_standard_form),
        "4. 채용통지서": ("employment_notice", render_standard_form),
        "5. 경력증명서": ("career_certificate", render_standard_form),
        "6. 재직증명서": ("employment_certificate", render_standard_form),
        "7. 사직서": ("resignation_letter", render_standard_form),
        "8. 휴가·결근계": ("leave_absence_report", render_standard_form),
        "9. 지각·결근 사유서": ("tardiness_absence_reason", render_standard_form),
        "10. 시말서": ("apology_letter", render_standard_form),
        "11. 휴직신청서": ("leave_application", render_standard_form),
        "12. 퇴직증명서": ("retirement_certificate", render_standard_form)
    }
    
    if selected_form in form_mapping:
        form_id, render_func = form_mapping[selected_form]
        render_func(form_id=form_id)
    
    

if __name__ == "__main__":
    main()
