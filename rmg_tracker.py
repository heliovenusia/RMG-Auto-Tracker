import os
import time
from datetime import date, timedelta, datetime
from io import StringIO
from urllib.parse import urlencode
import pandas as pd
import requests
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl.utils import get_column_letter


def get_run_date():
    default_date = (date.today() - timedelta(days=1)).strftime("%d-%m-%Y")
    user_in = input(f"Enter date (DD-MM-YYYY) [default: {default_date}]: ").strip()

    if not user_in:
        return default_date

    
    try:
        datetime.strptime(user_in, "%d-%m-%Y")
        return user_in
    except ValueError:
        raise ValueError("Invalid date format. Use DD-MM-YYYY.")


FOIS_MAIN_URL = "https://www.fois.indianrail.gov.in/FOISWebPortal/pages/FWP_IRONORE.jsp"
FOIS_DTLS_BASE = "https://www.fois.indianrail.gov.in/FOISWebPortal/FWP_IRONOREDtls"
DIVISION = "CKP"
ZONE_CODE = "SE"                        
WAIT_SEC = 60
FROM_KEEP = {"BYFS","ISCG","SSMK","FOS","SOBK","HLSR","PBSB","IISM"}
TO_KEEP   = {"BSCS","BSPC","DSEY","IISD","NHSB","HSPG"}

def filter_detail(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    out = df.copy() 
    out["FROM"] = out["FROM"].astype(str).str.strip().str.upper()
    out["TO"]   = out["TO"].astype(str).str.strip().str.upper()

   
    out["UNITS"] = pd.to_numeric(out["UNITS"], errors="coerce")

    
    out = out[
        out["FROM"].isin(FROM_KEEP) &
        out["TO"].isin(TO_KEEP) &
        (out["UNITS"] > 0)
    ].copy()

    return out




OUTPUT_XLSX = "ironore_summary_details.xlsx"




def autosize_columns_for_sheet(ws, df: pd.DataFrame):
    for i, col in enumerate(df.columns, start=1):
        col_letter = get_column_letter(i)
        try:
            max_len = max([len(str(col))] + [len(str(v)) for v in df[col].astype(str).tolist()])
        except ValueError:
            max_len = len(str(col))
        ws.column_dimensions[col_letter].width = max_len + 2



def get_driver():
    options = webdriver.ChromeOptions()  
    options.add_argument("--headless=new")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")

    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    )

    service = Service(ChromeDriverManager().install())
    return webdriver.Chrome(service=service, options=options)


def js_set_value(driver, element, value: str):
    driver.execute_script(
        """
        const el = arguments[0];
        const val = arguments[1];
        el.removeAttribute('readonly');
        el.value = val;
        el.setAttribute('value', val);
        el.dispatchEvent(new Event('input', {bubbles:true}));
        el.dispatchEvent(new Event('change', {bubbles:true}));
        """,
        element,
        value,
    )


def flatten_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if isinstance(out.columns, pd.MultiIndex):
        out.columns = [
            " ".join([str(x) for x in col if str(x) != "nan"]).strip()
            for col in out.columns
        ]
    out.columns = [str(c).strip().upper() for c in out.columns]
    return out


def find_summary_table_in_current_context(driver):
   
    
    tables = driver.find_elements(By.XPATH, "//table")
    for t in tables:
        ths = t.find_elements(By.CSS_SELECTOR, "thead th")
        if not ths:
            continue

        header = " | ".join(h.text.strip().upper() for h in ths if h.text.strip())
        if ("DIVISION" in header and "CLUSTER" in header and "STATION" in header
            and "REGISTERED" in header and "ALLOT" in header):
            # ensure it has body cells
            if len(t.find_elements(By.CSS_SELECTOR, "tbody td")) > 0:
                return t
    return None


def locate_summary_table_across_frames(driver, wait: WebDriverWait):
   
    driver.switch_to.default_content()

    def _scan():
        driver.switch_to.default_content()
        summary = find_summary_table_in_current_context(driver)
        if summary is not None:
            return summary

        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        frames = driver.find_elements(By.TAG_NAME, "frame")
        candidates = list(iframes) + list(frames)

        for i, fr in enumerate(candidates):
            driver.switch_to.default_content()
            try:
                driver.switch_to.frame(fr)
                summary = find_summary_table_in_current_context(driver)
                if summary is not None:
                    
                    return summary
            except Exception:
                continue

        return None

    return wait.until(lambda d: _scan())


def selenium_get_left_df_and_cookies(date_str: str):
    driver = get_driver()
    wait = WebDriverWait(driver, WAIT_SEC)
    

    try:
       
        driver.get(FOIS_MAIN_URL)
        time.sleep(2)

       
        div = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@name='txtDvsn' or @id='txtDvsn']")))
        div.clear()
        div.send_keys(DIVISION)

        # Set ALL date-like inputs (FOIS sometimes mirrors)
        date_inputs = driver.find_elements(
            By.XPATH,
            "//input[contains(translate(@name,'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),'DATE') "
            "or contains(translate(@id,'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),'DATE')]"
        )
        if not date_inputs:
            raise RuntimeError("Could not find any date input on page.")
        for el in date_inputs:
            try:
                js_set_value(driver, el, date_str)
            except Exception:
                pass
       

       
        submit = wait.until(EC.element_to_be_clickable((
            By.XPATH,
            "//button[contains(translate(normalize-space(),'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),'SUBMIT')]"
            " | //input[contains(translate(@value,'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),'SUBMIT')]"
        )))
        driver.execute_script("arguments[0].click();", submit)

        time.sleep(2)
        

        # diagnostics
        driver.switch_to.default_content()

        summary_table = locate_summary_table_across_frames(driver, wait)

        left_html = summary_table.get_attribute("outerHTML")
        dfs = pd.read_html(StringIO(left_html))
        if not dfs:
            raise RuntimeError("pandas could not parse summary table HTML.")
        left_df = flatten_columns(dfs[0])

        cookies = driver.get_cookies()
        return left_df, cookies

    finally:
        driver.quit()



def session_from_cookies(cookies: list[dict]) -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    })
    for c in cookies:
        s.cookies.set(c["name"], c["value"])
    return s


def build_dtls_url(date_str: str, flag: str, sttn1: str, clst: str) -> str:
    params = {
        "strZoneCode": ZONE_CODE,
        "strDvsnCode": DIVISION,
        "strSttnCode": "",
        "strCmdt": "",
        "strDate": date_str,
        "txtFlag": flag,      # R or A
        "txtSttn1": sttn1,    # STATION
        "txtClst": clst,      # CLUSTER
    }
    return f"{FOIS_DTLS_BASE}?{urlencode(params)}"


def parse_detail_table(session: requests.Session, url: str, flag: str) -> pd.DataFrame:
    r = session.get(url, timeout=30)
    r.raise_for_status()

    dfs = pd.read_html(StringIO(r.text))
    if not dfs:
        return pd.DataFrame()

   
    picked = None
    for d in dfs:
        d = flatten_columns(d)
        cols = d.columns.tolist()
        if any(" FROM" in c for c in cols) and any(" TO" in c for c in cols):
            picked = d
            
            if any("UNIT" in c or "UNTS" in c for c in cols):
                break

    if picked is None:
        return pd.DataFrame()

    df = picked
    cols = df.columns.tolist()

   
    from_col = next((c for c in cols if "STATION FROM" in c), None)
    to_col   = next((c for c in cols if "STATION TO" in c), None)

    if from_col is None:
        cands = [c for c in cols if c.endswith(" FROM") or c == "FROM"]
        cands = [c for c in cands if "DIVISION" not in c] + [c for c in cands if "DIVISION" in c]
        from_col = cands[0] if cands else None

    if to_col is None:
        cands = [c for c in cols if c.endswith(" TO") or c == "TO"]
        cands = [c for c in cands if "DIVISION" not in c] + [c for c in cands if "DIVISION" in c]
        to_col = cands[0] if cands else None

    if not from_col or not to_col:
        return pd.DataFrame()

    
    if flag.upper() == "A":
        
        unit_candidates = [
            "ALLOTMENT UNIT",
            "ALLOTMENT  UNIT",
            "UNIT",
            "UNITS",
            "UNTS",
        ]
    else:
        
        unit_candidates = [
            "INDENTED UNTS",
            "INDENTED UNIT",
            "INDENTED UNITS",
            "UNIT",
            "UNITS",
            "UNTS",
        ]

    units_col = next((c for c in unit_candidates if c in cols), None)


    if units_col is None:
        units_col = next((c for c in cols if "UNIT" in c), None) or next((c for c in cols if "UNTS" in c), None)

    out = pd.DataFrame({
        "FROM": df[from_col].astype(str).str.strip(),
        "TO": df[to_col].astype(str).str.strip(),
    })

    if units_col:
        out["UNITS"] = pd.to_numeric(df[units_col], errors="coerce")
    else:
        
        out["UNITS"] = pd.NA

    out = out.dropna(subset=["FROM", "TO"])
    out = out[(out["FROM"] != "") & (out["TO"] != "")]
    return out




def main():
    date_str = get_run_date()
    print(f"Extracting data from Director's report for {date_str}..")
    print("Director's Report data parsed successfully")

    print("Running FOIS extraction for date:", date_str)


    script_dir = os.path.dirname(os.path.abspath(__file__))
    out_path = os.path.join(script_dir, OUTPUT_XLSX)

    left_df, cookies = selenium_get_left_df_and_cookies(date_str)


    
    cols = left_df.columns.tolist()

    def must_find(name_contains: str) -> str:
        u = name_contains.upper()
        for c in cols:
            if u == c or u in c:
                return c
        raise RuntimeError(f"Missing column containing '{name_contains}'. Columns: {cols}")

    col_div = must_find("DIVISION")
    col_clst = must_find("CLUSTER")
    col_stn = must_find("STATION")
    col_reg = must_find("REGISTERED")
    col_allo = must_find("ALLOTMENT")

    base = pd.DataFrame({
        "DIVISION": left_df[col_div],
        "CLUSTER": left_df[col_clst],
        "STATION": left_df[col_stn],
        "REGISTERED_COUNT_LEFT": pd.to_numeric(left_df[col_reg], errors="coerce"),
        "ALLOTTED_COUNT_LEFT": pd.to_numeric(left_df[col_allo], errors="coerce"),
    })
    
  
    base = base.dropna(subset=["STATION", "CLUSTER"])
    base["STATION"] = base["STATION"].astype(str).str.strip().str.upper()
    base["CLUSTER"] = base["CLUSTER"].astype(str).str.strip()
    
    base["REGISTERED_COUNT_LEFT"] = base["REGISTERED_COUNT_LEFT"].fillna(0).astype(int)
    base["ALLOTTED_COUNT_LEFT"] = base["ALLOTTED_COUNT_LEFT"].fillna(0).astype(int)
    
    
    base = base[(base["STATION"] != "") & (base["CLUSTER"] != "")]


    sess = session_from_cookies(cookies)

    reg_details = []
    allo_details = []
    reg_units_sum = []
    allo_units_sum = []
    
    


    reg_rows = base[base["REGISTERED_COUNT_LEFT"] > 0].copy()
    allo_rows = base[base["ALLOTTED_COUNT_LEFT"] > 0].copy()




    
    for i, row in reg_rows.iterrows():
        sttn1 = row["STATION"]
        clst = row["CLUSTER"]
        url_r = build_dtls_url(date_str, "R", sttn1, clst)
        df_r = parse_detail_table(sess, url_r, flag="R")
        if not df_r.empty:
            reg_details.append(df_r)
    
    
    for i, row in allo_rows.iterrows():
        sttn1 = row["STATION"]
        clst = row["CLUSTER"]
        url_a = build_dtls_url(date_str, "A", sttn1, clst)
        df_a = parse_detail_table(sess, url_a, flag="A")
        if not df_a.empty:
            allo_details.append(df_a)


        if (i + 1) % 10 == 0:
            print(f"  processed {i+1}/{len(base)} rows")

    base = base.reset_index(drop=True)
    base["REGISTERED_UNITS_SCRAPED"] = pd.Series(reg_units_sum, dtype="float")
    base["ALLOTTED_UNITS_SCRAPED"] = pd.Series(allo_units_sum, dtype="float")

    df_reg_detail = pd.concat(reg_details, ignore_index=True) if reg_details else pd.DataFrame()
    df_allo_detail = pd.concat(allo_details, ignore_index=True) if allo_details else pd.DataFrame()
    
    df_reg_detail  = filter_detail(df_reg_detail)
    df_allo_detail = filter_detail(df_allo_detail)


    print("[Writing Excel:", out_path)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        if not df_reg_detail.empty:
            df_reg_detail.to_excel(writer, sheet_name="DETAIL_REGISTERED", index=False)
            autosize_columns_for_sheet(writer.sheets["DETAIL_REGISTERED"], df_reg_detail)
    
        if not df_allo_detail.empty:
            df_allo_detail.to_excel(writer, sheet_name="DETAIL_ALLOTTED", index=False)
            autosize_columns_for_sheet(writer.sheets["DETAIL_ALLOTTED"], df_allo_detail)


    print("DONE")
    print("SUMMARY rows:", len(base))
    print("REGISTERED detail rows:", len(df_reg_detail))
    print("ALLOTTED detail rows:", len(df_allo_detail))


if __name__ == "__main__":
    main()
