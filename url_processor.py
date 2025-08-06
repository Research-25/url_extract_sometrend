import pandas as pd
import requests
from bs4 import BeautifulSoup
import re
import openpyxl
from openpyxl import load_workbook
import time
import warnings
import urllib3
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
warnings.filterwarnings('ignore')
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

class URLProcessor:
    def __init__(self):
        # 광고 키워드 정의
        self.ad_keywords = [
            '광고', '홍보', 'sponsored', 'advertisement', 'promotion', '할인', '이벤트',
            '특가', '세일', '쿠폰', '프로모션', '마케팅', '구매', '구매하기', '바로가기',
            '클릭', '지금', '즉시', '무료', '체험', '샘플', '상품', '제품', '서비스',
            '문의', '연락', '전화', '이메일', '카카오톡', '네이버톡', '인스타그램',
            '페이스북', '유튜브', '블로그', '채널', '구독', '좋아요', '팔로우'
        ]
        
        # 긍정 키워드 정의
        self.positive_keywords = [
            '좋다', '훌륭하다', '완벽하다', '최고', '최상', '우수', '뛰어나다', '훌륭하다',
            '만족', '추천', '감사', '행복', '즐겁다', '신나다', '기쁘다', '좋은', '훌륭한',
            '완벽한', '최고의', '최상의', '우수한', '뛰어난', '만족스럽다', '추천한다',
            '감사하다', '행복하다', '즐겁다', '신나다', '기쁘다', '좋아하다', '사랑하다'
        ]
        
        # 부정 키워드 정의
        self.negative_keywords = [
            '나쁘다', '최악', '최하', '열등', '부족하다', '실망', '불만', '화나다',
            '짜증', '싫다', '미워하다', '싫어하다', '나쁜', '최악의', '최하의', '열등한',
            '부족한', '실망스럽다', '불만족', '화나다', '짜증나다', '싫은', '미운',
            '싫어하는', '나빠지다', '악화', '악화되다', '나빠지다', '악화되다'
        ]
        
        # 세션 설정
        self.session = requests.Session()
        
        # 재시도 전략 설정
        retry_strategy = Retry(
            total=3,
            backoff_factor=1,
            status_forcelist=[429, 500, 502, 503, 504],
        )
        
        adapter = HTTPAdapter(max_retries=retry_strategy)
        self.session.mount("http://", adapter)
        self.session.mount("https://", adapter)
        
        # User-Agent 설정
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'ko-KR,ko;q=0.8,en-US;q=0.5,en;q=0.3',
            'Accept-Encoding': 'gzip, deflate',
            'Connection': 'keep-alive',
            'Upgrade-Insecure-Requests': '1',
        })
    
    def find_url_column(self, sheet):
        """헤더 행에서 URL이 있는 열을 찾습니다."""
        try:
            # 헤더 행(1번 행)의 모든 셀을 확인
            for col in range(1, sheet.max_column + 1):
                cell_value = sheet.cell(row=1, column=col).value
                if cell_value and isinstance(cell_value, str):
                    # URL 패턴 확인 (헤더에 'URL'이 포함되어 있거나 실제 URL이 있는 경우)
                    if 'URL' in cell_value.upper() or re.search(r'https?://', cell_value):
                        return col
            return None
        except Exception as e:
            print(f"URL 열 찾기 중 오류: {str(e)}")
            return None
    
    def find_last_data_column(self, sheet):
        """데이터가 있는 마지막 열을 찾습니다."""
        try:
            last_col = 1
            for col in range(1, sheet.max_column + 1):
                for row in range(2, sheet.max_row + 1):  # 2번 행부터 확인
                    cell_value = sheet.cell(row=row, column=col).value
                    if cell_value is not None and str(cell_value).strip():
                        last_col = col
                        break
            return last_col
        except Exception as e:
            print(f"마지막 데이터 열 찾기 중 오류: {str(e)}")
            return 1
    
    def extract_text_from_url(self, url):
        """URL에서 텍스트 본문을 추출합니다."""
        try:
            # URL 유효성 검사
            if not url or url == '1' or not url.startswith(('http://', 'https://')):
                return "유효하지 않은 URL입니다."
            
            # SSL 검증 없이 요청
            response = self.session.get(url, timeout=15, verify=False, allow_redirects=True)
            response.raise_for_status()
            
            # 인코딩 설정
            if response.encoding == 'ISO-8859-1':
                response.encoding = response.apparent_encoding
            
            soup = BeautifulSoup(response.content, 'html.parser')
            
            # 불필요한 태그 제거 (자바스크립트 관련 태그도 포함)
            for tag in soup(['script', 'style', 'nav', 'header', 'footer', 'aside', 'iframe', 'form', 'noscript']):
                tag.decompose()
            
            # 자바스크립트 코드 제거
            for script in soup.find_all('script'):
                script.decompose()
            
            # 텍스트 추출
            text = soup.get_text()
            
            # 줄바꿈과 공백 정리
            text = re.sub(r'\n+', '\n', text)
            text = re.sub(r' +', ' ', text)
            text = re.sub(r'\n +', '\n', text)
            text = text.strip()
            
            # 자바스크립트 관련 텍스트 제거
            text = re.sub(r'javascript:', '', text, flags=re.IGNORECASE)
            text = re.sub(r'function\s*\([^)]*\)\s*\{[^}]*\}', '', text)
            text = re.sub(r'var\s+\w+\s*=\s*[^;]+;', '', text)
            text = re.sub(r'console\.log\([^)]*\);', '', text)
            
            # 너무 긴 텍스트는 잘라내기
            if len(text) > 2000:
                text = text[:2000] + "..."
            
            return text if text else "텍스트를 추출할 수 없습니다."
            
        except requests.exceptions.SSLError as e:
            return f"SSL 인증서 오류: {str(e)}"
        except requests.exceptions.ConnectionError as e:
            return f"연결 오류: {str(e)}"
        except requests.exceptions.Timeout as e:
            return f"시간 초과: {str(e)}"
        except requests.exceptions.HTTPError as e:
            return f"HTTP 오류: {str(e)}"
        except Exception as e:
            return f"URL 처리 중 오류 발생: {str(e)}"
    
    def summarize_text(self, text):
        """텍스트를 간단히 요약합니다."""
        try:
            if len(text) < 100:
                return text
            
            # 문장 단위로 분리
            sentences = re.split(r'[.!?]+', text)
            sentences = [s.strip() for s in sentences if s.strip()]
            
            # 첫 번째와 마지막 문장을 포함하여 요약
            if len(sentences) <= 3:
                return text
            
            summary_sentences = sentences[:2] + sentences[-1:]
            summary = '. '.join(summary_sentences) + '.'
            
            return summary if len(summary) < len(text) else text[:500] + "..."
            
        except Exception as e:
            return f"요약 중 오류 발생: {str(e)}"
    
    def analyze_sentiment(self, text):
        """텍스트의 감정을 분석합니다."""
        try:
            if len(text) < 10:
                return "중립"
            
            text_lower = text.lower()
            
            # 긍정/부정 키워드 카운트
            positive_count = sum(1 for keyword in self.positive_keywords if keyword in text_lower)
            negative_count = sum(1 for keyword in self.negative_keywords if keyword in text_lower)
            
            # 감정 판단
            if positive_count > negative_count:
                return "긍정"
            elif negative_count > positive_count:
                return "부정"
            else:
                return "중립"
                
        except Exception as e:
            return "중립"
    
    def detect_advertisement(self, text):
        """텍스트에서 광고 여부를 감지합니다."""
        try:
            text_lower = text.lower()
            
            # 광고 키워드 검사
            ad_count = sum(1 for keyword in self.ad_keywords if keyword in text_lower)
            
            # 광고 감지 기준
            if ad_count >= 2:
                return "O"
            else:
                return "X"
                
        except Exception as e:
            return "X"
    
    def process_excel_file(self, file_path):
        """엑셀 파일의 모든 시트를 처리합니다."""
        try:
            # 엑셀 파일 로드
            workbook = load_workbook(file_path)
            
            for sheet_name in workbook.sheetnames:
                print(f"시트 '{sheet_name}' 처리 중...")
                
                # 시트 데이터 읽기
                sheet = workbook[sheet_name]
                
                # URL 열 찾기
                url_column = self.find_url_column(sheet)
                if url_column is None:
                    print(f"시트 '{sheet_name}'에서 URL 열을 찾을 수 없습니다. 건너뜁니다.")
                    continue
                
                print(f"URL 열 발견: {chr(64 + url_column)}열")
                
                # 마지막 데이터 열 찾기
                last_data_column = self.find_last_data_column(sheet)
                print(f"마지막 데이터 열: {chr(64 + last_data_column)}열")
                
                # 요약 정보를 추가할 시작 열
                summary_start_column = last_data_column + 1
                
                # 요약 헤더 추가
                summary_headers = ['본문', '요약', '감정', '광고여부']
                for i, header in enumerate(summary_headers):
                    col = summary_start_column + i
                    sheet.cell(row=1, column=col, value=header)
                
                processed_count = 0
                max_urls_per_sheet = 30  # 시트당 최대 30개 URL 처리
                
                for row in range(2, sheet.max_row + 1):  # 2번 행부터 처리
                    if processed_count >= max_urls_per_sheet:
                        print(f"시트 '{sheet_name}'에서 {max_urls_per_sheet}개 URL 처리 완료. 다음 시트로 이동합니다.")
                        break
                    
                    url = sheet.cell(row=row, column=url_column).value
                    if url:
                        print(f"URL 처리 중 ({processed_count + 1}/{max_urls_per_sheet}): {url}")
                        
                        # URL에서 텍스트 추출
                        text = self.extract_text_from_url(url)
                        
                        # 요약 생성
                        summary = self.summarize_text(text)
                        
                        # 감정분석
                        sentiment = self.analyze_sentiment(text)
                        
                        # 광고 감지
                        is_ad = self.detect_advertisement(text)
                        
                        # 결과를 해당 행에 추가
                        sheet.cell(row=row, column=summary_start_column, value=text)
                        sheet.cell(row=row, column=summary_start_column + 1, value=summary)
                        sheet.cell(row=row, column=summary_start_column + 2, value=sentiment)
                        sheet.cell(row=row, column=summary_start_column + 3, value=is_ad)
                        
                        processed_count += 1
                        
                        # 요청 간 딜레이
                        time.sleep(0.5)
                
                print(f"시트 '{sheet_name}' 처리 완료: {processed_count}개 URL 처리됨")
            
            # 파일 저장
            import os
            base_name = os.path.splitext(file_path)[0]
            counter = 1
            while True:
                output_file = f"{base_name}_processed_{counter}.xlsx"
                if not os.path.exists(output_file):
                    break
                counter += 1
            workbook.save(output_file)
            print(f"처리 완료! 결과 파일: {output_file}")
            
        except Exception as e:
            print(f"파일 처리 중 오류 발생: {str(e)}")

def main():
    processor = URLProcessor()
    file_path = "lactofit.xlsx"
    processor.process_excel_file(file_path)

if __name__ == "__main__":
    main() 