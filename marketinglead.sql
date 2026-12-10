-- Salary Adda: the partner is on Lead.source, and the campaign columns
-- come from MarketingLead matched on the last 10 digits of the phone.
--
-- Done as two CTEs rather than a LATERAL: regexp_replace cannot use an
-- index, so a LATERAL re-scans MarketingLead once per lead. This way the
-- table is read once and the phones are narrowed to the leads we keep.
WITH leads AS (
    SELECT
        LD.*,
        RIGHT(regexp_replace(LD.mobile, '\D', '', 'g'), 10) AS phone_key
    FROM public."Lead" AS LD
    WHERE LD.created_at >= TIMESTAMP '{{start_ist}}'
      AND LD.created_at < TIMESTAMP '{{end_ist}}'
      AND LOWER(TRIM(LD.source)) IN ({{sources}})
),

ml AS (
    -- One row per phone, filling the campaign wherever one exists: any row
    -- that carries a campaign wins, then this partner's, then the newest.
    -- Asked for deliberately. Since Sept 2026 the campaign columns stopped
    -- being written, so a filled one can come from an older record of the
    -- same phone and describe an earlier visit, not this lead.
    SELECT DISTINCT ON (RIGHT(regexp_replace(M.phone_number, '\D', '', 'g'), 10))
        RIGHT(regexp_replace(M.phone_number, '\D', '', 'g'), 10) AS phone_key,
        M.utm_campaign,
        M.utm_medium,
        M.clickid
    FROM public."MarketingLead" AS M
    WHERE RIGHT(regexp_replace(M.phone_number, '\D', '', 'g'), 10) IN (
              SELECT phone_key FROM leads WHERE phone_key <> ''
          )
    ORDER BY
        RIGHT(regexp_replace(M.phone_number, '\D', '', 'g'), 10),
        (NULLIF(TRIM(M.utm_campaign::text), '') IS NOT NULL) DESC,
        (LOWER(TRIM(M.source)) IN ({{sources}})) DESC,
        M.id DESC
)

SELECT
    LD.lead_no AS "Lead No",
    LD.mobile AS "Mobile Number",
    LD.salary AS "Salary",
    CU."employment type" AS "Employment Type",
    LD.pan AS "PAN Number",
    LD.is_reloan_case AS "Is Reloan Case",
    LD.source AS "Source",
    LD.loan_amount AS "Loan Amount",
    LD.rejection_remarks AS "Rejection Remarks",
    LD.lead_stage AS "Lead Stage",
    LD.created_at::date AS "Applied On",

    D.disbursal_date::date AS "Disbursal Date",

    CASE
        WHEN D.is_disbursed = TRUE
        THEN D.amount
        ELSE 0
    END AS "Amount Disbursed",

    LD.source AS "UTM Source",
    ML.utm_campaign AS "UTM Campaign",
    ML.utm_medium AS "UTM Medium",

    COALESCE(ML.clickid::text, LD.clickid::text) AS "Click ID"

FROM leads AS LD

LEFT JOIN public."Disbursal" AS D
    ON D.lead_id = LD.id
   AND D.is_disbursed = TRUE

LEFT JOIN ml AS ML
    ON ML.phone_key = LD.phone_key

LEFT JOIN public."customer" AS CU
    ON CU.id = LD.customer_id

ORDER BY LD.created_at DESC;
