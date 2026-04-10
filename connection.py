import requests
import pandas as pd

BASE_URL = "http://10.7.252.13"
session = requests.Session()

# Load Excel file (only 4 input columns)
df = pd.read_excel("test_input.xlsx")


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

results = []

# Iterate through rows in Excel
for idx, row in df.iterrows():
    municipality_vdc_name = df.iloc[idx, 0]  # Municipality_vdc
    municipality_vdc_value = str(name_to_value_dict.get(municipality_vdc_name, ""))
    ward = str(df.iloc[idx, 1])  # Ward
    mapsheet = str(df.iloc[idx, 2])  # Mapsheet_no
    parcel = str(df.iloc[idx, 3])  # Parcel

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
    
    api_url = f"{BASE_URL}/lrims/app/LandSpecific/"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
        "X-Requested-With": "XMLHttpRequest",
        "Referer": f"{BASE_URL}/lrims/app/?lang=ne",
        "Origin": BASE_URL
    }

    results = []
    try:
        response = session.post(api_url, data=payload, headers=headers, timeout=15, verify=False)
        if response.ok:
            data = response.json()
            if data and isinstance(data, list) and len(data) > 0:
                # Extract details from response
                property_id = data[0].get("propertyid")
                area_meter = data[0].get("area5")

                # Store merged input + output
                combined = row.to_dict()
                for k, v in data.items():
                    combined[k] = v
                results.append(combined)
        else:
            print(f"Row {idx} API call failed: {response.status_code}")
    except Exception as e:
        print(f"Row {idx} error: {e}")

# Convert results to DataFrame
output_df = pd.DataFrame(results)

# Save updated DataFrame to new Excel file
output_df.to_excel("test.xlsx", index=True)
print("All rows processed. Results saved to test.xlsx")