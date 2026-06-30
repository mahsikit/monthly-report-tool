"""
Thin Metabase API client — authenticate and download a card as xlsx bytes.
"""

import sys
import requests


def authenticate(base_url: str, username: str, password: str) -> str:
    """Return a Metabase session token, or raise RuntimeError on failure."""
    url = f"{base_url.rstrip('/')}/api/session"
    try:
        resp = requests.post(
            url,
            json={"username": username, "password": password},
            timeout=30,
        )
        resp.raise_for_status()
        token = resp.json().get("id")
        if not token:
            raise RuntimeError("Metabase auth succeeded but returned no session token.")
        return token
    except requests.exceptions.ConnectionError:
        raise RuntimeError(f"Cannot connect to Metabase at {base_url}. Check the URL.")
    except requests.exceptions.HTTPError as exc:
        status = exc.response.status_code
        if status == 401:
            raise RuntimeError("Metabase authentication failed: wrong username or password.")
        raise RuntimeError(f"Metabase auth returned HTTP {status}: {exc}")


def download_insured_filtered_csv(
    base_url: str, token: str, database_id: int, policy_nos: list,
) -> bytes:
    """Run a filtered version of card 85's SQL directly on the database.

    Filters product_type = 'IP' (INSURED) and policy_no IN (...) at the
    innermost CTE so the database only scans the rows we actually need.
    This replaces the full 315 MB / 68s download with a targeted query.
    """
    # Safely quote each policy number (values come from a hardcoded UI list)
    pol_csv = ", ".join(f"'{p.replace(chr(39), '')}'" for p in policy_nos)

    sql = f"""
WITH base_claims AS (
  SELECT *
  FROM mart_app_domain_health.sdi_claim_benefits
  WHERE company_name = 'TELEKOMUNIKASI SELULAR'
    AND product_type = 'IP'
    AND policy_no IN ({pol_csv})
),
product_tpa AS (
  SELECT DISTINCT product_type, tpa_code_1
  FROM stg_sdi_care_chiss_actuary_and_master.product_type
),
enriched_updated AS (
  SELECT
    'CLIENTCODE' AS payor_code,
    corporate_id AS coorporate_code,
    company_name AS corp_name,
    provider_regency AS city,
    company_group_id AS Passport_Country,
    company_branch AS Branch,
    Division,
    t1.emp_id AS nik,
    null AS card_no,
    t1.member_no AS member_id,
    t1.policy_no,
    Member_Type,
    employee_name AS principale_name,
    t1.member_name AS patient_name,
    claim_id AS claims_id,
    t1.provider_id,
    CASE
      WHEN claim_type = 'Reimbursement' THEN 'PROVIDER NOT FILLED'
      ELSE COALESCE(t1.hospital_name, 'PROVIDER NOT FILLED')
    END AS provider,
    admission_date,
    discharge_date,
    DATEDIFF(discharge_date, admission_date) AS los,
    tpa_code_1 AS coverage,
    t1.product_type,
    benefit_id AS benefit_code,
    benefit_description_indo,
    product_plan_b_amount AS plan_code,
    main_diagnosis_id,
    main_diagnosis_name,
    secondary_diagnosis_id,
    secondary_diagnosis_name,
    Claim_type,
    claim_status_code AS Claim_status,
    submission_amount AS Incurred,
    CASE
      WHEN claim_status_report = 'Rejected' THEN 0
      ELSE COALESCE(approval_amount, 0)
    END AS Approved,
    COALESCE(excess_amount, 0) AS Excess,
    first_received_date AS received_date,
    hospital_invoice_no AS hosp_invoice_no,
    remarks,
    member_birth_date AS DOB,
    member_age AS AGE,
    sub_company_id,
    'INSURED' AS is_aso,
    CASE claim_type
      WHEN 'Reimbursement' THEN first_received_date
      WHEN 'Cashless' THEN admission_date
      ELSE admission_date
    END AS filter_date,
    claim_status_report AS claim_status_system,
    ocno
  FROM base_claims t1
    LEFT JOIN product_tpa t3 ON t1.product_type = t3.product_type
),
total_claim AS (
  SELECT claim_id, ocno
  FROM base_claims
  WHERE claim_status_report = 'Approved'
  GROUP BY 1, 2
  HAVING SUM(approval_amount) <> 0
)
SELECT
  t1.payor_code, t1.coorporate_code, t1.corp_name, t1.city,
  t1.Passport_Country, t1.Branch, t1.Division, t1.nik, t1.card_no,
  t1.member_id, t1.policy_no, t1.Member_Type, t1.principale_name,
  t1.patient_name, t1.claims_id, t1.provider_id, t1.provider,
  t1.admission_date, t1.discharge_date, t1.los, t1.coverage,
  t1.product_type, t1.benefit_code, t1.benefit_description_indo,
  t1.plan_code, t1.main_diagnosis_id, t1.main_diagnosis_name,
  t1.secondary_diagnosis_id, t1.secondary_diagnosis_name,
  t1.Claim_type, t1.Claim_status, t1.Incurred, t1.Approved,
  t1.Excess, t1.received_date, t1.hosp_invoice_no, t1.remarks,
  t1.DOB, t1.AGE, t1.sub_company_id, t1.is_aso,
  t1.filter_date, t1.claim_status_system
FROM enriched_updated t1
  LEFT JOIN total_claim t2
    ON t1.claims_id = t2.claim_id AND t1.ocno = t2.ocno
WHERE (t1.claim_status_system <> 'Approved' OR t2.claim_id IS NOT NULL)
ORDER BY t1.claims_id, t1.benefit_code
"""

    url = f"{base_url.rstrip('/')}/api/dataset/csv"
    headers = {"X-Metabase-Session": token}
    payload = {
        "database": database_id,
        "type": "native",
        "native": {"query": sql, "template-tags": {}},
    }
    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=300)
        resp.raise_for_status()
        content_type = resp.headers.get("Content-Type", "")
        if "json" in content_type:
            error = resp.json()
            raise RuntimeError(f"Metabase query error: {error.get('message', error)}")
        return resp.content
    except requests.exceptions.HTTPError as exc:
        raise RuntimeError(f"HTTP {exc.response.status_code} on dataset query: {exc}")
