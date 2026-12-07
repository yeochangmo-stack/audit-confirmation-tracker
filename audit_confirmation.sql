-- ============================================================================
-- 감사 조회서 회수 관리 트래커 (Audit Confirmation Tracker)
-- SQLD 데이터 모델링(정규화) 및 감사 절차 검증용 SQL 스크립트
-- ============================================================================

-- 1. 거래처 마스터 테이블 (정규화 적용: PK 설정으로 거래처 정보 중복 및 갱신 이상 방지)
CREATE TABLE client_master (
    client_code  VARCHAR(10)  PRIMARY KEY,
    client_name  VARCHAR(100) NOT NULL,
    category     VARCHAR(20)  NOT NULL, -- 매출처 / 매입처 / 금융기관
    contact_name VARCHAR(50),
    email        VARCHAR(100),
    phone        VARCHAR(20)
);

-- 2. 조회서 발송 및 회수 내역 테이블 (FK 참조 무결성 적용)
CREATE TABLE confirmation_log (
    conf_id      VARCHAR(20)    PRIMARY KEY,
    client_code  VARCHAR(10)    NOT NULL,
    conf_type    VARCHAR(20)    NOT NULL, -- 매출채권 / 매입채무 / 금융거래
    sent_date    DATE           NOT NULL,
    book_amount  DECIMAL(18, 0) NOT NULL,
    reply_amount DECIMAL(18, 0),
    is_returned  BOOLEAN        DEFAULT FALSE,
    is_resolved  BOOLEAN        DEFAULT FALSE,
    note         VARCHAR(255),
    CONSTRAINT fk_client_code FOREIGN KEY (client_code)
        REFERENCES client_master (client_code)
);

-- 3. [감사 검증 쿼리 1] 발송 후 7일 이상 경과한 장기 미회수 거래처 추출 (2차 독촉 대상)
SELECT
    l.conf_id,
    m.client_name,
    l.conf_type,
    l.sent_date,
    l.book_amount,
    DATEDIFF(CURRENT_DATE, l.sent_date) AS elapsed_days,
    m.contact_name,
    m.email
FROM confirmation_log l
INNER JOIN client_master m
    ON l.client_code = m.client_code
WHERE l.is_returned = FALSE
  AND DATEDIFF(CURRENT_DATE, l.sent_date) >= 7
ORDER BY elapsed_days DESC, l.book_amount DESC;

-- 4. [감사 검증 쿼리 2] 중요성 기준금액(예: 1,000만 원) 초과 미소명 차이 건 추출
SELECT
    l.conf_id,
    m.client_name,
    l.conf_type,
    l.book_amount,
    l.reply_amount,
    (l.book_amount - l.reply_amount) AS diff_amount,
    m.email,
    l.note
FROM confirmation_log l
INNER JOIN client_master m
    ON l.client_code = m.client_code
WHERE l.is_returned = TRUE
  AND l.is_resolved = FALSE
  AND ABS(l.book_amount - l.reply_amount) >= 10000000
ORDER BY ABS(l.book_amount - l.reply_amount) DESC;

-- 5. [대시보드 집계 쿼리] 조회유형별 건수 및 금액 기준 회수율 산출
SELECT
    conf_type,
    COUNT(*) AS total_count,
    SUM(CASE WHEN is_returned = TRUE THEN 1 ELSE 0 END) AS returned_count,
    ROUND(
        SUM(CASE WHEN is_returned = TRUE THEN 1 ELSE 0 END) * 100.0 / COUNT(*),
        1
    ) AS count_return_rate_pct,
    SUM(book_amount) AS total_book_amount,
    ROUND(
        SUM(CASE WHEN is_returned = TRUE THEN book_amount ELSE 0 END) * 100.0 / SUM(book_amount),
        1
    ) AS amount_return_rate_pct
FROM confirmation_log
GROUP BY conf_type
ORDER BY total_book_amount DESC;
