-- ============================================================================
-- 감사 조회서 회수 관리 트래커 (Audit Confirmation Tracker) - SQL Schema & Queries
-- ----------------------------------------------------------------------------
-- 목적:
--   1) SQLD 데이터 모델링(제3정규화, PK/FK 참조 무결성, CHECK 제약조건) 적용
--   2) 스프레드시트 기반 4단계 상태 큐(미회수/미소명/소명완료/정상회수)를 RDBMS 뷰(VIEW)로 구현
--   3) 감사 실무 검증 쿼리(경과일 독촉 대상, 중요성 기준금액 초과 차이 건, 유형별 회수율 집계) 제공
-- 기준 문법: 표준 SQL (MySQL 8.0+ 기준)
-- ============================================================================

-- ============================================================================
-- 1. DDL: 테이블 설계 (정규화 및 무결성 제약조건 적용)
-- ============================================================================

-- [1-1] 거래처 마스터 테이블 (기준 정보 분리 -> 삽입/갱신/삭제 이상 방지)
CREATE TABLE client_master (
    client_code  VARCHAR(10)  PRIMARY KEY,
    client_name  VARCHAR(100) NOT NULL,
    category     VARCHAR(20)  NOT NULL CHECK (category IN ('매출처', '매입처', '금융기관')),
    contact_name VARCHAR(50),
    email        VARCHAR(100),
    phone        VARCHAR(20)
);

-- [1-2] 조회서 발송·회수 내역 테이블 (FK 참조 무결성 & 회신금액 누락 방지 제약조건)
CREATE TABLE confirmation_log (
    conf_id      VARCHAR(20)    PRIMARY KEY,
    client_code  VARCHAR(10)    NOT NULL,
    conf_type    VARCHAR(20)    NOT NULL CHECK (conf_type IN ('매출채권', '매입채무', '금융거래')),
    sent_date    DATE           NOT NULL,
    book_amount  DECIMAL(18, 0) NOT NULL CHECK (book_amount >= 0),
    reply_amount DECIMAL(18, 0) NULL,
    is_returned  BOOLEAN        NOT NULL DEFAULT FALSE,
    is_resolved  BOOLEAN        NOT NULL DEFAULT FALSE,
    note         VARCHAR(255),

    CONSTRAINT fk_conf_client
        FOREIGN KEY (client_code) REFERENCES client_master (client_code),

    -- 업무 규칙: 회수완료(TRUE)인 경우 반드시 회신금액(reply_amount)이 존재해야 함
    CONSTRAINT chk_reply_required_when_returned
        CHECK (is_returned = FALSE OR reply_amount IS NOT NULL),

    -- 업무 규칙: 회수되지 않은 건은 소명완료(TRUE)가 될 수 없음
    CONSTRAINT chk_resolved_requires_returned
        CHECK (is_resolved = FALSE OR is_returned = TRUE)
);

-- ============================================================================
-- 2. DML: 가상 테스트 데이터 적재 (거래처 15곳, 조회서 20건)
-- ============================================================================

INSERT INTO client_master (client_code, client_name, category, contact_name, email, phone) VALUES
    ('C001', '(주)한빛전자', '매출처', '김도윤', 'dy.kim@hanbit-elec.co.kr', '02-6102-1101'),
    ('C002', '(주)서원정밀', '매출처', '이서연', 'sy.lee@seowon-pm.co.kr', '031-452-2034'),
    ('C003', '태성물류(주)', '매출처', '박지훈', 'jh.park@taesunglogis.co.kr', '032-881-3309'),
    ('C004', '(주)다온바이오', '매출처', '최유진', 'yj.choi@daonbio.co.kr', '02-549-4120'),
    ('C005', '미래모빌리티(주)', '매출처', '정민재', 'mj.jung@miraemobility.co.kr', '031-709-5512'),
    ('C006', '(주)청명소재', '매출처', '강하은', 'he.kang@cm-materials.co.kr', '043-211-6088'),
    ('C007', '(주)에이펙스유통', '매출처', '조현우', 'hw.cho@apexdist.co.kr', '02-3441-7290'),
    ('C008', '(주)대명부품', '매입처', '윤수빈', 'sb.yoon@daemyungparts.co.kr', '031-355-8102'),
    ('C009', '성진케미칼(주)', '매입처', '장우진', 'wj.jang@sungjinchem.co.kr', '052-274-9015'),
    ('C010', '(주)우림패키징', '매입처', '임지민', 'jm.lim@woorimpack.co.kr', '031-942-1187'),
    ('C011', '(주)동아기계공업', '매입처', '한승현', 'sh.han@dongamachine.co.kr', '055-283-4421'),
    ('C012', '코리아클라우드(주)', '매입처', '오지은', 'je.oh@k-cloud.co.kr', '02-6951-2240'),
    ('C013', '신한은행 여의도기업금융센터', '금융기관', '서정훈', 'jh.seo@shinhan-mock.co.kr', '02-780-1004'),
    ('C014', '국민은행 강남스타기업지점', '금융기관', '배민지', 'mj.bae@kb-mock.co.kr', '02-555-2048'),
    ('C015', '하나은행 판교테크노밸리지점', '금융기관', '권태양', 'ty.kwon@hana-mock.co.kr', '031-628-3091');

INSERT INTO confirmation_log (conf_id, client_code, conf_type, sent_date, book_amount, reply_amount, is_returned, is_resolved, note) VALUES
    ('CONF-001', 'C001', '매출채권', '2026-11-23', 150000000, 150000000, TRUE, FALSE, '정상 회수'),
    ('CONF-002', 'C002', '매출채권', '2026-11-23', 85000000, 72000000, TRUE, FALSE, '12월 말 출고분 미착 추정 (확인 중)'),
    ('CONF-003', 'C003', '매출채권', '2026-11-24', 42000000, NULL, FALSE, FALSE, '1차 독촉 메일 발송 예정'),
    ('CONF-004', 'C004', '매출채권', '2026-11-24', 210000000, 210000000, TRUE, FALSE, '정상 회수'),
    ('CONF-005', 'C005', '매출채권', '2026-11-25', 320000000, 305000000, TRUE, TRUE, '기말 송금 시차 확인 완료 (입금전표 대조)'),
    ('CONF-006', 'C006', '매출채권', '2026-11-25', 64000000, NULL, FALSE, FALSE, '담당자 부재중 (재발송 필요)'),
    ('CONF-007', 'C007', '매출채권', '2026-11-26', 95000000, 91500000, TRUE, FALSE, '반품 처리 누락 여부 확인 필요'),
    ('CONF-008', 'C008', '매입채무', '2026-11-26', 110000000, 110000000, TRUE, FALSE, '정상 회수'),
    ('CONF-009', 'C009', '매입채무', '2026-11-27', 180000000, NULL, FALSE, FALSE, '유선 연락 완료 (금주 중 회신 예정)'),
    ('CONF-010', 'C010', '매입채무', '2026-11-27', 53000000, 58000000, TRUE, FALSE, '매입 세금계산서 수취 시차 확인 중'),
    ('CONF-011', 'C011', '매입채무', '2026-11-28', 240000000, 240000000, TRUE, FALSE, '정상 회수'),
    ('CONF-012', 'C012', '매입채무', '2026-11-30', 78000000, 78000000, TRUE, FALSE, '정상 회수'),
    ('CONF-013', 'C013', '금융거래', '2026-12-01', 500000000, 500000000, TRUE, FALSE, '예금 및 차입금 잔액 일치'),
    ('CONF-014', 'C014', '금융거래', '2026-12-01', 350000000, NULL, FALSE, FALSE, '은행 회신 대기 중'),
    ('CONF-015', 'C015', '금융거래', '2026-12-02', 120000000, 120000000, TRUE, FALSE, '정상 회수'),
    ('CONF-016', 'C001', '매출채권', '2026-12-02', 135000000, 115000000, TRUE, FALSE, '대손충당금 설정 대상 채권 포함 여부 검토'),
    ('CONF-017', 'C003', '매출채권', '2026-12-03', 48000000, NULL, FALSE, FALSE, '신규 발송 (회신 대기)'),
    ('CONF-018', 'C008', '매입채무', '2026-12-04', 92000000, 90000000, TRUE, TRUE, '할인액 정산 완료 (증빙 수취)'),
    ('CONF-019', 'C011', '매입채무', '2026-12-05', 165000000, NULL, FALSE, FALSE, '회신 대기'),
    ('CONF-020', 'C004', '매출채권', '2026-11-24', 88000000, NULL, FALSE, FALSE, '2차 재발송 필요');

-- ============================================================================
-- 3. VIEW: 스프레드시트 4단계 상태별 큐(Queue)와 동일한 논리적 뷰 정의
-- ============================================================================

-- [View 1] 1_조회서리스트 (미회수 대기함)
CREATE VIEW v_unreturned_confirmations AS
SELECT
    l.conf_id,
    l.client_code,
    m.client_name,
    l.conf_type,
    l.sent_date,
    l.book_amount,
    DATEDIFF(CURRENT_DATE, l.sent_date) AS elapsed_days,
    m.email,
    l.note
FROM confirmation_log l
JOIN client_master m ON l.client_code = m.client_code
WHERE l.is_returned = FALSE;

-- [View 2] 2_미소명리스트 (회수 완료 + 금액 차이 존재 + 소명 미완료)
CREATE VIEW v_unresolved_differences AS
SELECT
    l.conf_id,
    l.client_code,
    m.client_name,
    l.conf_type,
    l.sent_date,
    l.book_amount,
    l.reply_amount,
    (l.book_amount - l.reply_amount) AS diff_amount,
    m.email,
    l.note
FROM confirmation_log l
JOIN client_master m ON l.client_code = m.client_code
WHERE l.is_returned = TRUE
  AND l.is_resolved = FALSE
  AND l.book_amount <> l.reply_amount;

-- [View 3] 3_소명완료리스트 (회수 완료 + 금액 차이 소명 완료)
CREATE VIEW v_resolved_differences AS
SELECT
    l.conf_id,
    l.client_code,
    m.client_name,
    l.conf_type,
    l.sent_date,
    l.book_amount,
    l.reply_amount,
    (l.book_amount - l.reply_amount) AS diff_amount,
    m.email,
    l.note
FROM confirmation_log l
JOIN client_master m ON l.client_code = m.client_code
WHERE l.is_returned = TRUE
  AND l.is_resolved = TRUE
  AND l.book_amount <> l.reply_amount;

-- [View 4] 4_정상회수리스트 (회수 완료 + 금액 차이 0원)
CREATE VIEW v_normal_returns AS
SELECT
    l.conf_id,
    l.client_code,
    m.client_name,
    l.conf_type,
    l.sent_date,
    l.book_amount,
    l.reply_amount,
    m.email,
    l.note
FROM confirmation_log l
JOIN client_master m ON l.client_code = m.client_code
WHERE l.is_returned = TRUE
  AND l.book_amount = l.reply_amount;

-- ============================================================================
-- 4. 실무 감사 검증 쿼리 (Audit Analytical Queries)
-- ============================================================================

-- [Query 1] 발송 후 7일 이상 경과한 미회수 거래처 추출 (2차 재발송 및 대체적 감사절차 검토 대상)
SELECT
    conf_id,
    client_name,
    conf_type,
    sent_date,
    book_amount,
    elapsed_days,
    email
FROM v_unreturned_confirmations
WHERE elapsed_days >= 7
ORDER BY elapsed_days DESC, book_amount DESC;

-- [Query 2] 수행중요성(예: 1,000만 원) 초과 미소명 차이 건 및 전체 미소명 차이 비중 산출 (윈도우 함수 활용)
SELECT
    conf_id,
    client_name,
    conf_type,
    book_amount,
    reply_amount,
    diff_amount,
    ROUND(
        ABS(diff_amount) * 100.0 / SUM(ABS(diff_amount)) OVER (),
        1
    ) AS pct_of_total_unresolved_diff,
    CASE
        WHEN ABS(diff_amount) >= 10000000 THEN '중요성 초과 (우선 소명)'
        ELSE '일반 차이'
    END AS materiality_flag,
    note
FROM v_unresolved_differences
ORDER BY ABS(diff_amount) DESC;

-- [Query 3] 조회유형별 회수율(건수 기준 / 금액 기준) 및 합계 대시보드 집계 (GROUP BY + ROLLUP)
SELECT
    COALESCE(conf_type, '합계') AS conf_type,
    COUNT(*) AS total_sent_cnt,
    SUM(CASE WHEN is_returned = TRUE THEN 1 ELSE 0 END) AS returned_cnt,
    SUM(CASE WHEN is_returned = FALSE THEN 1 ELSE 0 END) AS unreturned_cnt,
    ROUND(
        SUM(CASE WHEN is_returned = TRUE THEN 1 ELSE 0 END) * 100.0 / COUNT(*),
        1
    ) AS cnt_return_rate_pct,
    SUM(book_amount) AS total_book_amount,
    ROUND(
        SUM(CASE WHEN is_returned = TRUE THEN book_amount ELSE 0 END) * 100.0 / SUM(book_amount),
        1
    ) AS amt_return_rate_pct,
    SUM(CASE
        WHEN is_returned = TRUE AND is_resolved = FALSE AND book_amount <> reply_amount THEN 1
        ELSE 0
    END) AS unresolved_diff_cnt
FROM confirmation_log
GROUP BY conf_type WITH ROLLUP;

-- [Query 4] 전체 조회서 MECE 상태별 건수 및 장부금액 분포 점검 (데이터 누락·중복 검증)
SELECT
    CASE
        WHEN is_returned = FALSE THEN '1_미회수'
        WHEN book_amount <> reply_amount AND is_resolved = FALSE THEN '2_차이미소명'
        WHEN book_amount <> reply_amount AND is_resolved = TRUE THEN '3_차이소명완료'
        WHEN book_amount = reply_amount THEN '4_정상회수'
        ELSE '9_상태오류'
    END AS status_group,
    COUNT(*) AS conf_cnt,
    SUM(book_amount) AS sum_book_amount
FROM confirmation_log
GROUP BY status_group
ORDER BY status_group;
