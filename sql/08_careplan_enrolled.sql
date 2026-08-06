---------------------------------------------------------------------------------------------------
-- 08_careplan_enrolled.sql
-- Identifies GLP-1 members enrolled in Advocacy Care Plans.
-- Matches the logic from GLP1_ADV_Dashboard_v2.sql:
--   1. CAREPLAN_ENROLLED: deduped on MAX(ACTIVE_VERSION_ID) per SSOID
--   2. Join to optum_claim_detail_vw on SSO_ID to resolve CURRENTGUID
-- Expected: ~369 out of 2,057 Optum population members.
---------------------------------------------------------------------------------------------------

WITH CAREPLAN_ENROLLED AS (
    SELECT DISTINCT
        A.SSOID,
        A.offering_desc,
        A.enrolled_date,
        A.status_name,
        A.completed_date,
        A.end_date,
        A.disqualified_date,
        LEAST(
            ISNULL(A.END_DATE, SYSDATE + 1),
            ISNULL(A.DISQUALIFIED_DATE, SYSDATE + 1),
            ISNULL(A.COMPLETED_DATE, SYSDATE + 1)
        ) AS INACTIVE_DATE_DERIVED
    FROM ADVOCACY.CP_CAREPLANS_MEMBER_VW A
    JOIN (
        SELECT DISTINCT SSOID, MAX(ACTIVE_VERSION_ID) AS MAX_ACTIVE_VERSION_ID
        FROM ADVOCACY.CP_CAREPLANS_MEMBER_VW
        GROUP BY 1
    ) B ON A.ACTIVE_VERSION_ID = B.MAX_ACTIVE_VERSION_ID
    WHERE A.ENROLLED_DATE::DATE >= '2024-01-01'
      AND UPPER(A.STATUS_NAME) IN ('ACTIVE', 'COMPLETED', 'NOT COMPLETED')
)
SELECT DISTINCT
    O.CURRENTGUID,
    CP.offering_desc AS CAREPLAN_TYPE,
    CP.enrolled_date AS CAREPLAN_ENROLLED_DATE,
    CP.status_name AS CAREPLAN_STATUS,
    1 AS ADVOCACY_ENROLLED
FROM CAREPLAN_ENROLLED CP
JOIN healthplan_sandbox.optum_claim_detail_vw O
    ON CP.SSOID = O.SSO_ID
