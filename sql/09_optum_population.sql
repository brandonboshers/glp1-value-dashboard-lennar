---------------------------------------------------------------------------------------------------
-- 09_optum_population.sql
-- Returns the full Optum-identified GLP-1 population with SSO_ID and CURRENTGUID.
-- Used to show the engagement funnel: Identified → Rx Fill → Advocacy Enrolled
---------------------------------------------------------------------------------------------------

SELECT
    CURRENTGUID,
    SSO_ID,
    GENDER,
    AGE,
    RELATIONSHIP,
    MIN_DATE_RECEIVED,
    MAX_DATE_RECEIVED
FROM healthplan_sandbox.optum_claim_detail_vw
