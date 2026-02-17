/**
 * sheet-lead-pipeline - Config.gs
 * 전역 설정
 */

const CONFIG = {
  // 시트 이름
  SHEET_LEADS: '리드',
  SHEET_DASHBOARD: '대시보드',
  SHEET_SETTINGS: '설정',

  // 파이프라인 단계
  STAGES: ['캡처', '연락', '미팅', '제안', '전환', '실패'],

  // 리드 소스
  SOURCES: ['검색(SEO)', '유료광고(PPC)', '소개/추천', 'SNS', '이메일', '직접유입', '기타'],

  // 리드 스코어링 가중치 (합계 100)
  SCORE_WEIGHTS: {
    source: 20,       // 소스 품질
    engagement: 25,   // 참여도 (이메일 오픈, 클릭 등)
    budget: 20,       // 예산 규모
    timeline: 15,     // 구매 시급성
    fit: 20           // 제품/서비스 적합도
  },

  // 소스별 기본 점수 (0~100)
  SOURCE_SCORES: {
    '소개/추천': 90,
    '검색(SEO)': 75,
    '직접유입': 70,
    '이메일': 60,
    'SNS': 50,
    '유료광고(PPC)': 55,
    '기타': 40
  },

  // 팔로업 리마인더 (일 단위)
  FOLLOWUP_DAYS: {
    '캡처': 1,
    '연락': 3,
    '미팅': 2,
    '제안': 5,
    '전환': 0,
    '실패': 0
  },

  // 리드 시트 컬럼 순서
  COLUMNS: {
    ID: 1,
    NAME: 2,
    EMAIL: 3,
    PHONE: 4,
    COMPANY: 5,
    SOURCE: 6,
    STAGE: 7,
    SCORE: 8,
    BUDGET: 9,
    ENGAGEMENT: 10,
    TIMELINE: 11,
    FIT: 12,
    NOTES: 13,
    CREATED: 14,
    UPDATED: 15,
    NEXT_FOLLOWUP: 16,
    OWNER: 17
  },

  // 헤더 행
  HEADERS: [
    'ID', '이름', '이메일', '전화번호', '회사',
    '소스', '단계', '점수', '예산(1-5)', '참여도(1-5)',
    '시급성(1-5)', '적합도(1-5)', '메모', '생성일', '수정일',
    '다음 팔로업', '담당자'
  ]
};
