-- In-house brands that tag the partner on UtmTracking.utm_source.
-- Duniya, Tejas, Snap, Zaylo, Loanison, Financebabu, Fundsbull,
-- F1 Speed Loan, Fundobaba, Naukri, Rupee Raftaar, Salary Bolt, Dhanvarsha.
-- {{sources}} is the list of spellings, e.g. 'gocredit','go_credit'.
WITH latest_utm AS (
    SELECT DISTINCT ON (UT.lead_id)
        UT.lead_id,
        UT.utm_source,
        UT.utm_campaign,
        UT.utm_medium,
        UT.click_id
    FROM public."UtmTracking" AS UT
    WHERE LOWER(TRIM(UT.utm_source)) IN ({{sources}})
      -- Without this the CTE ranks every lead the partner ever sent, and
      -- on a big brand that is minutes of work thrown away by the join.
      AND UT.lead_id IN (
          SELECT LW.id
          FROM public."Lead" AS LW
          WHERE LW.created_at >= TIMESTAMP '{{start_ist}}'
            AND LW.created_at < TIMESTAMP '{{end_ist}}'
      )
    ORDER BY UT.lead_id, UT.id DESC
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

    COALESCE(
        UT.click_id::text,
        LD.clickid::text
    ) AS "Click ID"

FROM public."Lead" AS LD

LEFT JOIN public."Disbursal" AS D
    ON D.lead_id = LD.id
   AND D.is_disbursed = TRUE

INNER JOIN latest_utm AS UT
    ON UT.lead_id = LD.id

LEFT JOIN public."customer" AS CU
    ON CU.id = LD.customer_id

WHERE LD.created_at >= TIMESTAMP '{{start_ist}}'
  AND LD.created_at < TIMESTAMP '{{end_ist}}'

ORDER BY LD.created_at DESC;
