import requests
import pandas as pd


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

municipality_vdc_value = "275010"  # Default value for testing
ward = "1"
parcel = "5"    
mapsheet = "102110901"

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

try:
    print("Calling land specific API...")
    response = session.post(f"{BASE_URL}/lrims/app/LandSpecific/", data=payload, timeout=15, verify=False)
    response.raise_for_status()
    data = response.json()
    print("Data received", data)
except requests.RequestException as e:
    print("API call failed:", e)