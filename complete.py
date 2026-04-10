import requests
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm   # progress bar

BASE_URL = "http://10.7.252.13"
session = requests.Session()

# Set headers once and reuse
session.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
    "X-Requested-With": "XMLHttpRequest",
    "Referer": f"{BASE_URL}/lrims/app/?lang=ne",
    "Origin": BASE_URL
})

municipality_dict = {
    "275088": "बालुवा",
    "275090": "भगवानस्थान",
    "275080": "बौद्ध",
    "273097": "बुढानिलकण्ठ नगरपालिका",
    "275089": "चावहिल",
    "275021": "चपली भद्रकाली",
    "275019": "चुनीखेल",
    "275025": "गोकर्ण (गोकर्णेश्वर)",
    "273095": "गोर्कणेश्वर नगरपालिका",
    "275010": "गोठाटार",
    "275013": "जोरपाटी",
    "273096": "कागेश्वरी मनोहरा नगरपालिका",
    "275020": "कपन",
    "271092": "का.म.न.पा. (चावहिल)",
    "275024": "महांकाल",
    "275009": "मुलपानी",
    "273098": "टोखा नगरपालिका",
    "275022": "विष्णु (बुढानिलकण्ठ)"
}

# Reverse dictionary for lookup
name_to_value_dict = {v: k for k, v in municipality_dict.items()}

# Load Excel file (only 4 input columns: municipality_name, ward_no, sheet_no, parcel_no)
df = pd.read_excel("input.xlsx")

# Define all output columns you want to add
output_cols = [
    "area_meter", "moth", "pana_no", "registration_no", "transaction_date",
    "owner_name", "owner_contact", "owner_address",
    "owner_father_name", "owner_husband_name", "owner_grandfather_name",
    "agencyname", "agencyname_np", "rokkaagencyaddress",
    "rokkarequestdate", "rokkarequestreferenceno", "loanamount"
]

# Ensure these columns exist and are string dtype
for col in output_cols:
    if col not in df.columns:
        df[col] = ""
    df[col] = df[col].astype(str)

def process_row(idx):
    """Process one row: make API calls and return (results dict, success flag)."""
    municipality_vdc_name = df.iloc[idx, 0]
    ward = str(df.iloc[idx, 1])
    mapsheet = str(df.iloc[idx, 2])
    parcel = str(df.iloc[idx, 3])
    municipality_vdc_value = str(name_to_value_dict.get(municipality_vdc_name, ""))

    payload = {
        "ddlReportsDistrict": "27",
        "ddlReportsOffice": "272",
        "ddlReportsMunicipalityVDC": municipality_vdc_value,
        "ddlLandDetailsWardNumber": ward,
        "txtLandDetailsMapsheetno1Search": mapsheet,
        "txtLRReportParcelNo": parcel,
        "ddlApplicantDetailsGender": "",
        "txtLandDetailsPartNo": "",
        "ddlLandDetailsTypeofProperty": "",
        "ddlLandDetailsownershipType": "",
        "ddlLandDetailsOwnerShareType": "",
        "ddlLandDetailsVillageOrTole": "",
        "txtLRReportApplicationPIN": "",
        "ddlLRReportLandType": "",
        "ddlLRReportRoadType": "",
        "ddlLRReportClassType": "",
        "ddlLandDetailsArea": "",
        "ddlLandDetailsLandmark": "",
        "txtLandDetailsMothno": "",
        "txtLandDetailsPageno": "",
        "userid": "32269",
        "roleid": "2"
    }

    result = {col: "" for col in output_cols}

    try:
        response = session.post(f"{BASE_URL}/lrims/app/LandSpecific/",
                                data=payload, timeout=15, verify=False)
        if not response.ok:
            return result, False

        data = response.json()
        if not data or not isinstance(data, list):
            return result, False

        property_id = data[0].get("propertyid")
        result["area_meter"] = str(data[0].get("area5", ""))

        # --- Second call: moth/pana ---
        details_response = session.post(
            f"{BASE_URL}/lrims/app/GetMothPannaValueOnPropertyByPropertyId/{property_id}",
            timeout=15, verify=False
        )
        if details_response.ok:
            details = details_response.json()
            if details and isinstance(details, list):
                result["moth"], result["pana_no"] = details[0]

        # --- Transaction date ---
        transaction_date_response = session.get(
            f"{BASE_URL}/lrims/app/PropertyHistTrackingdetails/{property_id}",
            timeout=15, verify=False
        )
        if transaction_date_response.ok:
            hist = transaction_date_response.json()
            try:
                result["registration_no"] = str(hist[1][0].get("registrationno", ""))
                result["transaction_date"] = str(hist[1][0].get("dateofregistration", ""))
            except Exception:
                pass

        # --- Owner details ---
        owner_response = session.post(
            f"{BASE_URL}/lrims/app/showPropertyRelatedLandOwnerDetailsForPropertyReport/{property_id}",
            timeout=15, verify=False
        )
        if owner_response.ok:
            owner_details = owner_response.json()
            if owner_details:
                contact_type = int(owner_details[0].get("contacttypeid", 0))
                if contact_type == 12:  # Individual
                    owner_id = owner_details[0].get("id")
                    owner_full = session.get(
                        f"{BASE_URL}/lrims/app/getcontactdetailsForReport/{owner_id}",
                        timeout=15, verify=False
                    )
                    if owner_full.ok:
                        owner_json = owner_full.json()[0]
                        result["owner_name"] = f"{owner_json.get('firstname','')} {owner_json.get('lastname','')}"
                        result["owner_contact"] = owner_json.get("mobileno", "")
                        result["owner_address"] = f"{owner_json.get('distname','')}, {owner_json.get('muncname','')}, Ward {owner_json.get('wardnumber','')}"
                        result["owner_father_name"] = f"{owner_json.get('fatherfirstname','')} {owner_json.get('fatherlastname','')}"
                        result["owner_husband_name"] = f"{owner_json.get('husbandfirstname','')} {owner_json.get('husbandlastname','')}"
                        result["owner_grandfather_name"] = f"{owner_json.get('grandfatherfirstname','')} {owner_json.get('grandfatherlastname','')}"
                else:  # Organization
                    result["owner_name"] = owner_details[0].get("orgNameNepali", "")

        # --- Rokka details ---
        rokka_response = session.get(
            f"{BASE_URL}/lrims/app/propertyForFetchForReport/{property_id}/null",
            timeout=15, verify=False
        )
        if rokka_response.ok:
            rokka_data = rokka_response.json()
            try:
                rokka_status = rokka_data[0]["rokkaStatus"][0]
                result["rokkarequestdate"] = str(rokka_status.get("rokkarequestdate", ""))
                result["rokkaagencyaddress"] = str(rokka_status.get("rokkaagencyaddress", ""))
                result["rokkarequestreferenceno"] = str(rokka_status.get("rokkarequestreferenceno", ""))
                result["agencyname"] = str(rokka_status["tblrokkaagency"].get("agencyname", ""))
                result["agencyname_np"] = str(rokka_status["tblrokkaagency"].get("agencyname_np", ""))
                result["loanamount"] = str(rokka_status.get("loanamount", ""))
            except Exception:
                pass

        return result, True

    except Exception:
        return result, False

# Run in parallel with progress bar
results = {}
failed_rows = []
with ThreadPoolExecutor(max_workers=10) as executor:
    futures = {executor.submit(process_row, idx): idx for idx in range(len(df))}
    for future in tqdm(as_completed(futures), total=len(futures), desc="Processing rows"):
        idx = futures[future]
        res, success = future.result()
        results[idx] = res
        if not success:
            failed_rows.append(df.iloc[idx])

# Update DataFrame once
for idx, res in results.items():
    for col, val in res.items():
        df.at[idx, col] = str(val)

# Save updated Excel
df.to_excel("output.xlsx", index=False)
print("Results saved to output.xlsx")


# Save failed rows separately
if failed_rows:
    failed_df = pd.DataFrame(failed_rows)
    failed_df.to_csv("failed_rows.csv", index=False)
    print(f"{len(failed_rows)} rows failed. Saved to failed_rows.csv")
else:
    print("All rows processed successfully.")