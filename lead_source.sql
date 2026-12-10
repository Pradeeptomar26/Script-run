-- Salary Setu: the partner is on Lead.source, and UtmTracking is taken
-- unfiltered just for the campaign columns.
WITH ut AS (
    SELECT DISTINCT ON (lead_id)
        lead_id, utm_source, utm_campaign, utm_medium, click_id
    FROM public."UtmTracking"
    WHERE lead_id IS NOT NULL
    ORDER BY lead_id, id DESC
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

    UT.utm_source AS "UTM Source",
    UT.utm_campaign AS "UTM Campaign",
    UT.utm_medium AS "UTM Medium",

    COALESCE(UT.click_id::text, LD.clickid::text) AS "Click ID"

FROM public."Lead" AS LD

LEFT JOIN public."Disbursal" AS D
    ON D.lead_id = LD.id
   AND D.is_disbursed = TRUE

LEFT JOIN ut AS UT
    ON UT.lead_id = LD.id

LEFT JOIN public."customer" AS CU
    ON CU.id = LD.customer_id

WHERE LD.created_at >= TIMESTAMP '{{start_ist}}'
  AND LD.created_at < TIMESTAMP '{{end_ist}}'
  AND LOWER(TRIM(LD.source)) IN ({{sources}})

ORDER BY LD.created_at DESC;
