import time
import requests
import pandas as pd

BASE_URL = "http://10.7.252.14"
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

# Load Excel file
df = pd.read_excel("gothatar_government.xlsx")

# Define all output columns you want to add
output_cols = [
    "R-A-P-D","area_meter", "moth", "pana_no", "registration_no", "transaction_date",
    "owner_name", "owner_contact", "owner_address",
    "owner_father_name", "owner_husband_name", "owner_grandfather_name"
]

# Ensure these columns exist and are string dtype
for col in output_cols:
    if col not in df.columns:
        df[col] = ""
    df[col] = df[col].astype(str)

def process_row(idx):
    """Process one row: make API calls and return (results dict, success flag)."""
    municipality_vdc_name = df.loc[idx, "municipality_name"]
    ward = str(df.loc[idx, "ward_no"])
    parcel = str(df.loc[idx, "parcel_no"])
    mapsheet = str(df.loc[idx, "sheet_no"])
    municipality_vdc_value = str(name_to_value_dict.get(municipality_vdc_name, ""))

    # print(f"\nProcessing row {idx+1}: {municipality_vdc_name}, Ward {ward}, Parcel {parcel}, Sheet {mapsheet}")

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
        # First call
        response = session.post(f"{BASE_URL}/lrims/app/LandSpecific/",
                                data=payload, timeout=15, verify=False)
        if not response.ok:
            print("❌ First API call failed")
            return result, False

        data = response.json()
        # print("Data received", data)
        if not data or not isinstance(data, list) or len(data) == 0:
            print("❌ No property data returned")
            return result, False

        property_id = data[0].get("propertyid")
        result["R-A-P-D"] = f"{data[0].get('area1','')}-{data[0].get('area2','')}-{data[0].get('area3','')}-{data[0].get('area4','')}"
        result["area_meter"] = str(data[0].get("area5", ""))
        # print(f"✅ Got property ID {property_id}")

        # Second call: moth/pana
        details_response = session.post(
            f"{BASE_URL}/lrims/app/GetMothPannaValueOnPropertyByPropertyId/{property_id}",
            timeout=15, verify=False
        )
        if details_response.ok:
            details = details_response.json()
            if details and isinstance(details, list) and len(details) > 0:
                result["moth"], result["pana_no"] = details[0]
                # print(f"✅ Moth {result['moth']}, Pana {result['pana_no']}")

        # Third call: transaction history
        transaction_date_response = session.get(
            f"{BASE_URL}/lrims/app/PropertyHistTrackingdetails/{property_id}",
            timeout=15, verify=False
        )
        if transaction_date_response.ok:
            hist = transaction_date_response.json()
            if isinstance(hist, list) and len(hist) > 1 and isinstance(hist[1], list) and len(hist[1]) > 0:
                result["registration_no"] = str(hist[1][0].get("registrationno", ""))
                result["transaction_date"] = str(hist[1][0].get("dateofregistration", ""))
                # print(f"✅ Registration {result['registration_no']}, Date {result['transaction_date']}")

        # Fourth call: owner details
        owner_response = session.post(
            f"{BASE_URL}/lrims/app/showPropertyRelatedLandOwnerDetailsForPropertyReport/{property_id}",
            timeout=15, verify=False
        )
        if owner_response.ok:
            owner_details = owner_response.json()
            if owner_details and isinstance(owner_details, list) and len(owner_details) > 0:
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
                        # print(f"✅ Owner {result['owner_name']}")
                else:  # Organization
                    result["owner_name"] = owner_details[0].get("orgNameNepali", "")
                    # print(f"✅ Organization Owner {result['owner_name']}")

        return result, True

    except Exception as e:
        print(f"❌ Exception: {e}")
        return result, False

results = {}
failed_rows = []

for idx in range(len(df)):
    res, success = process_row(idx)
    results[idx] = res
    print(f"Row {idx+1}/{len(df)}: {'Success' if success else 'Failed'}")
    if not success:
        failed_rows.append(df.iloc[idx])
    time.sleep(1)  # avoid hitting server limits

# Update DataFrame once
for idx, res in results.items():
    for col, val in res.items():
        df.at[idx, col] = str(val)

# Save updated Excel
df.to_excel("gothatar_government_output.xlsx", index=False)
print("\nResults saved to gothatar_government_output.xlsx")

# Save failed rows separately
if failed_rows:
    failed_df = pd.DataFrame(failed_rows)
    failed_df.to_csv("failed_rows.csv", index=False)
    print(f"{len(failed_rows)} failed rows saved to failed_rows.csv")