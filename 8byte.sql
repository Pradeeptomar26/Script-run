-- 8byte schema (loans / users / disbursements / utm_tracking).
-- metabase_pull.py fills the source list and the dates, once per brand.
--
-- The source filter sits on first_click and the join is INNER, so only loans
-- whose FIRST click came from this partner are counted. Without it a database
-- shared by several partners would report all of them together.
WITH loan_data AS (
    SELECT LN.*
    FROM public.loans AS LN

    INNER JOIN public.users AS U
        ON U.id = LN."userId"

    WHERE U."createdAt" >=
        TIMESTAMPTZ '{{start_utc}}'

      AND U."createdAt" <
        TIMESTAMPTZ '{{end_utc}}'

      AND LN."applicationDate" < DATE '{{app_before}}'
),

disbursal_data AS (
    SELECT
        D."loanId",
        SUM(D."netAmount") AS net_amount

    FROM public.disbursements AS D

    INNER JOIN loan_data AS LN
        ON LN.id = D."loanId"

    GROUP BY D."loanId"
),

first_click AS (
    SELECT DISTINCT ON (
        T."userId",
        T."brandId"
    )
        T."userId",
        T."brandId",
        T."utmSource",
        T."utmCampaign",
        T."utmMedium",
        T.clickid

    FROM public.utm_tracking AS T

    INNER JOIN (
        SELECT DISTINCT
            "userId",
            "brandId"
        FROM loan_data
    ) AS LU
        ON LU."userId" = T."userId"
       AND LU."brandId" = T."brandId"

    ORDER BY
        T."userId",
        T."brandId",
        T."capturedAt" ASC NULLS LAST,
        T.id ASC
),

manual_events AS (
    SELECT DISTINCT ON (H."loanId")
        H.id AS history_id,
        H."loanId"

    FROM public.loan_status_history AS H

    INNER JOIN loan_data AS LN
        ON LN.id = H."loanId"

    WHERE H.status::text = 'REJECTED'

    ORDER BY
        H."loanId",
        H."createdAt" DESC,
        H.id DESC
),

manual_reasons AS (
    SELECT
        M."loanId",

        STRING_AGG(
            DISTINCT NULLIF(
                TRIM(BSR.reason::text),
                ''
            ),
            ', '
        ) AS rejection_remarks

    FROM manual_events AS M

    INNER JOIN public.loan_status_brand_reasons AS LBR
        ON LBR."loanStatusHistoryId" = M.history_id

    INNER JOIN public.brand_status_reasons AS BSR
        ON BSR.id = LBR."brandStatusReasonId"

    GROUP BY M."loanId"
),

automated_events AS (
    SELECT DISTINCT ON (H."loanId")
        H."loanId",
        H."createdAt" AS rejection_at

    FROM public.loan_status_history AS H

    INNER JOIN loan_data AS LN
        ON LN.id = H."loanId"

    WHERE H.status::text IN (
        'HARD_REJECTED',
        'SOFT_REJECTED',
        'BRE_REJECTED'
    )

    ORDER BY
        H."loanId",
        H."createdAt" DESC,
        H.id DESC
),

automated_reasons AS (
    SELECT
        AE."loanId",
        AR.rejection_reason

    FROM automated_events AS AE

    INNER JOIN loan_data AS LN
        ON LN.id = AE."loanId"

    LEFT JOIN LATERAL (
        SELECT
            COALESCE(
                NULLIF(
                    TRIM(R."custom_reason"::text),
                    ''
                ),
                NULLIF(
                    TRIM(BSR.reason::text),
                    ''
                )
            ) AS rejection_reason

        FROM public.user_status_brand_reasons AS R

        LEFT JOIN public.brand_status_reasons AS BSR
            ON BSR.id = R."brandStatusReasonId"

        WHERE R."userId" = LN."userId"

          AND ABS(
              EXTRACT(EPOCH FROM (
                  R."createdAt" - AE.rejection_at
              ))
          ) <= 60

          AND COALESCE(
              NULLIF(TRIM(R."custom_reason"::text), ''),
              NULLIF(TRIM(BSR.reason::text), '')
          ) IS NOT NULL

          AND UPPER(TRIM(COALESCE(
              NULLIF(TRIM(R."custom_reason"::text), ''),
              NULLIF(TRIM(BSR.reason::text), '')
          ))) NOT IN (
              'OK',
              'SUCCESS',
              'APPROVED'
          )

        ORDER BY
            ABS(EXTRACT(EPOCH FROM (
                R."createdAt" - AE.rejection_at
            ))) ASC,
            R."createdAt" DESC

        LIMIT 1
    ) AS AR ON TRUE
)

SELECT
    U."formattedUserId" AS "Customer ID",

    U.mobile AS "Mobile Number",

    U.pan AS "PAN Number",

    U.salary AS "Salary",

    EM.employmenttype AS "Employment Type",

    LN.amount AS "Loan Amount",

    CASE
        WHEN LN.status::text IN (
            'ACTIVE',
            'COMPLETED',
            'SETTLED',
            'PARTIALLY_PAID'
        )
        AND LN."disbursementDate" IS NOT NULL
        AND DS."loanId" IS NOT NULL
            THEN 'Disbursed'

        WHEN LN.status::text = 'PENDING'
            THEN 'Loan Application Pending'

        ELSE LN.status::text
    END AS "Lead Stage",

    CASE
        WHEN LN.status::text = 'REJECTED'
            THEN MR.rejection_remarks

        WHEN LN.status::text IN (
            'HARD_REJECTED',
            'SOFT_REJECTED',
            'BRE_REJECTED'
        )
            THEN AR.rejection_reason

        ELSE NULL
    END AS "Rejection Remarks",

    CASE
        WHEN LN.is_repeat_loan = TRUE
            THEN 'REPEAT'
        WHEN LN.is_repeat_loan = FALSE
            THEN 'FRESH'
        ELSE 'UNKNOWN'
    END AS "Fresh/repeat",

    TO_CHAR(
        U."createdAt" AT TIME ZONE 'Asia/Kolkata',
        'DD-MM-YY'
    ) AS "Applied On",

    CASE
        WHEN LN.status::text IN (
            'ACTIVE',
            'COMPLETED',
            'SETTLED',
            'PARTIALLY_PAID'
        )
        AND LN."disbursementDate" IS NOT NULL
        AND DS."loanId" IS NOT NULL
            THEN DS.net_amount
        ELSE NULL
    END AS "Amount Disbursed",

    CASE
        WHEN LN.status::text IN (
            'ACTIVE',
            'COMPLETED',
            'SETTLED',
            'PARTIALLY_PAID'
        )
        AND DS."loanId" IS NOT NULL
            THEN TO_CHAR(
                LN."disbursementDate",
                'DD-MM-YY'
            )
        ELSE NULL
    END AS "Disbursal Date",

    UT."utmSource" AS "UTM Source (1st Click)",

    UT."utmCampaign" AS "UTM Campaign",

    UT."utmMedium" AS "UTM Medium",

    UT.clickid AS "Click ID"

FROM loan_data AS LN

INNER JOIN public.users AS U
    ON U.id = LN."userId"

LEFT JOIN disbursal_data AS DS
    ON DS."loanId" = LN.id

INNER JOIN first_click AS UT
    ON UT."userId" = LN."userId"
   AND UT."brandId" = LN."brandId"
   AND LOWER(TRIM(UT."utmSource")) IN ({{sources}})

LEFT JOIN manual_reasons AS MR
    ON MR."loanId" = LN.id

LEFT JOIN automated_reasons AS AR
    ON AR."loanId" = LN.id

-- one employment row per user, or a second record would double the lead
LEFT JOIN (
    SELECT DISTINCT ON ("userId")
        "userId",
        employmenttype
    FROM public."Employment"
    ORDER BY "userId", id DESC
) AS EM
    ON EM."userId" = LN."userId"

ORDER BY
    U."createdAt" ASC,
    LN.id;
