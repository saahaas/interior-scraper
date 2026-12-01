from playwright.sync_api import sync_playwright
import time, csv, re, urllib.parse, os
from datetime import datetime

# =====================================================================
#  INTERIOR DESIGN AGENCY SCRAPER - 30,000 SEARCHES
#  3000 AREAS (100 per city x 30 cities) x 10 INTERIOR KEYWORDS
#  Google Maps -> CSV (with / without website) -> final Excel report
#
#  Run:   pip install playwright openpyxl
#         python interior_scraper_india_30k.py
#
#  Safe to stop anytime (Ctrl+C). Run again and it resumes from the
#  next unfinished search (progress is saved in DONE_AREAS_FILE).
# =====================================================================

# ================= CONFIG =================

import platform, random

IS_WINDOWS = platform.system() == "Windows"

if IS_WINDOWS:
    CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    USER_DATA_DIR = r"C:\Users\ADMI\chrome_playwright_profile"
else:
    # On a Linux server: use Playwright's own Chromium (installed by
    # "python -m playwright install --with-deps chromium"), profile kept next to the script
    CHROME_PATH = os.environ.get("CHROME_PATH", "")
    USER_DATA_DIR = os.environ.get("USER_DATA_DIR", os.path.join(os.getcwd(), "chrome_profile"))

# Server has no screen -> headless by default on Linux. Override with HEADLESS=0
HEADLESS = os.environ.get("HEADLESS", "0" if IS_WINDOWS else "1") == "1"

# Optional: stop cleanly after N minutes (useful for GitHub Actions' 6-hour limit). 0 = no limit
MAX_RUNTIME_MINUTES = int(os.environ.get("MAX_RUNTIME_MINUTES", "0"))

# Rebuild the Excel every N finished searches so you always have a fresh report on the server
EXCEL_EVERY = int(os.environ.get("EXCEL_EVERY", "200"))

# If Google shows a captcha / "unusual traffic" page, wait this long before retrying
CAPTCHA_COOLDOWN_MIN = int(os.environ.get("CAPTCHA_COOLDOWN_MIN", "30"))

USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

SEARCH_KEYWORD = "interior designers"

# 10 keywords x 3000 areas = 30,000 searches.
# Each keyword surfaces different firms in the same area.
SEARCH_KEYWORDS = [
    "interior designers",
    "interior design company",
    "home interiors",
    "modular kitchen",
    "interior decorators",
    "office interior designers",
    "turnkey interior contractors",
    "wardrobe and modular furniture",
    "architects and interior designers",
    "false ceiling contractors",
]

MAX_SCROLLS = 35
CLICK_LIMIT = 120

# New output files for the interior run (old Bangalore CSVs are untouched)
OUTPUT_WITH_WEBSITE = "interior_india_30k_with_website.csv"
OUTPUT_NO_WEBSITE = "interior_india_30k_no_website.csv"
OUTPUT_EXCEL = "interior_india_30k_FINAL.xlsx"

# Resume support - every finished keyword+area search is written here
DONE_AREAS_FILE = "interior_india_30k_done_searches.txt"

# Only keep results whose Google category looks like interiors
# (set to False to keep everything Maps returns)
FILTER_INTERIOR_ONLY = True
INTERIOR_CATEGORY_WORDS = [
    "interior", "designer", "design", "decor", "furnish", "modular", "kitchen",
    "architect", "wardrobe", "furniture", "renovation", "contractor", "false ceiling",
]

# ================= OLD LIST (Bengaluru / Tumkuru / Mysuru) - kept as is =================

BANGALORE_KARNATAKA_AREAS = [
    # ========== BENGALURU - CENTRAL / CORE AREAS ==========
    "chamrajpet","Banaswadi", "HBR Layout", "HRBR Layout", "Kammanahalli", "Lingarajapuram", "Vijayanagar", "HSR Layout", "BTM Layout", "Indiranagar", "Koramangala", "Jayanagar", "JP Nagar", "Banashankari",
    "Basavanagudi", "Malleshwaram", "Rajajinagar", "Electronic City", "Whitefield", "Marathahalli", "Yelahanka", "Hebbal", "Kengeri", "Peenya", "Jalahalli",
    "Kundalahalli", "Kundalahalli Gate", "Varthur", "Varthur Road", "Varthur Main Road", "Varthur Lake", "Varthur Cross", "Varthur Circle", "Varthur Industrial Area",
    "Basaveshwaranagar", "Kamakshipalya", "Mahalakshmipuram Layout", "Laggere", "Herohalli", "Peenya", "Jalahalli",
    "Nandini Layout", "Attiguppe", "Chandra Layout", "Nagarabhavi", "Sun City", "Kottigepalya", "Jnanabharathi",
    "Pattanagere", "Ideal Homes Township", "Ramohalli", "Kumbalgodu", "BHEL", "Attibele", "Chandapura", "Hennur",
    "Baiyyappanahalli", "KR Puram", "Mahadevapura", "Doddanekkundi", "Pai Layout", "Bhattarahalli", "Devanahalli",
    "Sadahalli", "Bagalur", "Kothanur", "Jakkur", "Chikkabanavara", "Hesaraghatta", "Doddaballapur", "Nelamangala",
    "Dasarahalli", "Sahakara Nagar", "Ganganagar", "RT Nagar", "Vidyaranyapura", "BEL Layout", "HMT Layout",
    "Yelahanka", "Allalasandra", "Singapura", "Kattigenahalli", "Hulimavu", "Bannerghatta Road", "Bannerghatta",
    "Arekere", "Mico Layout", "Gottigere", "Konanakunte", "Bilekahalli", "Dommasandra", "Sarakki Nagar",
    "Hebbagodi", "Parappana Agrahara", "Sarjapur", "Bidarahalli", "Kadugondanahalli", "Horamavu", "Ramamurthy Nagar",
    "Banaswadi Main Road", "Binnamangala", "Hoysala Nagar", "Sudhama Nagar", "Konena Agrahara", "Bhoopasandra",
    "Sankey Road", "Palace Road", "Race Course Road", "Nrupathunga Road", "Kasturba Road", "Wood Street", "Grant Road",
    "Johnson Market", "Ashok Nagar", "Trinity Circle", "Mahatma Gandhi Road", "General Cariappa Road", "Coles Road",
    "Promenade Road", "Hutchins Road", "St John's Road", "Barton Centre", "Garrison Road", "Parade Ground",
    "HSR Layout", "BTM Layout", "Indiranagar", "Koramangala", "Jayanagar", "JP Nagar", "Banashankari",
    "Basavanagudi", "Malleshwaram", "Rajajinagar", "Electronic City", "Whitefield", "Marathahalli",

    # # ========== ADDITIONAL AREAS ==========
    "Abbigere", "Acharya Layout", "Adarsha Layout", "Adarsh Nagar", "Agara", "Agrahara", "Ambedkar Nagar",
    "Amruthahalli", "Anand Nagar", "Ananth Nagar", "Anchepalya", "Andrahalli", "Anjanapura", "Annanahalli",
    "Arakere", "Aranya Nagar", "Arasinakunte", "Ardeshanahalli", "Arishinakunte", "Arjun Nagar", "Ashraya Nagar",
    "Ashwath Nagar", "Atthiguppe", "Attur", "Avalahalli", "Ayyappa Layout", "B Narayanapura", "Badavala Nagar",
    "Bagaluru", "Bangalore University", "Bangarapete", "Bannerughatta", "Basaveshwara Nagar", "BEML Colony",
    "Bennigana Halli", "Bharath Nagar", "Bhashyam Layout", "Bhimanakuppe", "Bhuvaneshwari Nagar", "Bikasipura",
    "Billekallu", "Binny Layout", "Bommanahalli", "Bommasandra Industrial Area", "Borewell Road", "Brindavan Layout",
    "Budihal", "Bytarayanapura", "Cambridge Layout", "Cauvery Nagar", "Central Silk Board", "Chakravarthy Layout",
    "Chamarajapete", "Chamundeshwari Layout", "Channasandra",
    "Chikkalasandra", "Chikkanayakanahalli",
    "Chikkathoguru", "Chikka Tirupathi", "Chinnapanahalli", "Cholanayakanahalli", "Chunchaghatta", "Coffee Board Layout",
    "CV Raman Nagar Main Road", "Dairy Circle", "Dasarahalli Main Road", "Dattagalli", "Dattatreya Nagar",
    "Deivasandra", "Devarachikkanahalli", "Devaraj Urs Layout", "Devasandra", "Devinagar", "Dharmaram College",
    "Diamond District", "Dinnur", "Dodda Banaswadi", "Dodda Bommasandra", "Dodda Gubbi", "Dodda Kammanahalli",
    "Doddabommasandra", "Doddagubbi", "Doddakallasandra", "Doddakannelli", "Doddanekkundi", "Dommasandra Circle",
    "Dr Ambedkar Colony", "Dwaraka Nagar", "East End Layout", "East Patel Nagar", "Ejipura", "Electronics City Phase 1",
    "Electronics City Phase 2", "Electronics City Phase 3", "Ellisandra", "EPIP Area", "Essel Gardens", "Fairoaks Layout",
    "Fernandez Layout", "Gandhi Nagar", "Gangamma Circle", "Garden City", "Garvebhavi Palya", "Gavipuram",
    "Gayatri Layout", "Ghousia Nagar", "Giri Nagar", "Girish Nagar", "GK Vale", "GKVK Campus", "Global Village Tech Park",
    "GM Palya", "Gollarahatti", "Gollahalli", "Gopalapura", "Goravanahalli", "Govindaraja Nagar", "Gowda Layout",
    "Gowdanapalya", "Green Garden Layout", "Greens Layout", "Gubbi Cross", "Guddadahalli", "Gulakamale",
    "Gunjur Circle", "Guru Nanak Nagar", "Gurudev Layout", "Guruguntepalya", "H Colony", "Habeeb Nagar", "Hafeezpet",
    "Hagadur", "HAL 2nd Stage", "HAL 3rd Stage", "HAL Colony", "HAL Main Road", "Halehalli", "Hampinagar",
    "Hamsa Layout", "Hanuman Nagar", "Hanumanthanagar", "Haralur Road", "Harapanahalli", "Harohalli", "Harsha Layout",
    "Hassan Road", "Hebbal 1st Stage", "Hebbal 2nd Stage", "Hebbal 3rd Stage", "Hebbal 4th Stage", "Hebbal 5th Stage",
    "Hebbal 6th Stage", "Hebbal 7th Stage", "Hebbal 8th Stage", "Hebbal 9th Stage", "Hebbal 10th Stage", "Heelalige",
    "Hejjala", "Hemur Cross", "Hennagara", "Hennur Bagalur Road", "Hennur Bande", "Hennur Cross", "Hennur Gardens",
    "Hennur Main Road", "Hesaraghatta Main Road", "Hesaraghatta Lake", "Hilal Nagar", "Hindupura", "Hirandahalli Cross",
    "HMT Layout", "Hodigere", "Hombegowda Nagar", "Hommadevanahalli", "Honnenahalli", "Hoodi Circle", "Hoodi Main Road",
    "Hoodi Village", "Hope Farm Circle", "Hope Farm Junction", "Horamavu Main Road", "Hormavu Agara", "Hormavu Circle",
    "Hosahalli", "Hosakerehalli", "Hosakote", "Hosa Road Junction", "Hosapalya", "Hosapete", "Hoskerehalli",
    "Hoysala Circle", "Hudco Layout", "Hulimangala Main Road", "Hulimavu Circle", "Hulimavu Gate",
    "Hunasamaranahalli Circle", "Hunsamaranahalli", "Hussain Nagar", "HVF Estate", "I T I Layout", "ICICI Layout",
    "IDBI Layout", "Iggalur", "IISC Campus", "Ilyas Nagar", "Imperial Layout", "Industrial Area Peenya",
    "Infantry Road Main", "Infosys Campus", "Infosys Gate", "International Airport Road", "ISRO Layout Main Road",
    "ITC Factory Area", "ITPL Main Road", "Ittamadu", "Veerasandra", "Huskur", "Muthanallur", "Jigani Industrial Area",
    "Anekal Town", "Chandapura Circle", "Attibele Industrial Area", "Marasur", "Yadavanahalli", "Rayasandra",
    "Bidarahalli", "Kadugondanahalli", "Kothigepalya", "Rajanukunte", "Hirandahalli", "Budigere", "Mandur",
    "Vibhutipura", "Pragathi Nagar", "Doddabanasawadi", "Horamavu Agara", "Kalkere", "Ramamurthy Nagar",
    "Maruthi Nagar", "B Channasandra", "Venkateshpuram", "Lakshmipura", "Kacharakanahalli", "Seethappa Layout",
    "Muneshwara Nagar", "Kavalbyrasandra", "Byrasandra", "CMH Road Indiranagar", "Double Road Indiranagar",
    "Hoysala Nagar", "Sudhama Nagar", "Lakshmi Narayana Puram", "Ayappa Indiranagar", "Konena Agrahara",
    "Shanthala Nagar", "Richards Park", "EJ Pura", "DJ Halli", "Muthiah Reddy Layout", "Palace Cross Road",
    "Guttahalli", "Dispensary Road", "Wheeler Road Extension", "Pottery Road", "Duke's Road", "Jasma Bhavan Road",
    "Dharmaraja Koil Street",

    # ========== TUMKURU AREAS ==========
    "Tumkuru", "Tumakuru", "Tumkur", "Tumkur City", "Tumkur North", "Tumkur South", "Tumkur East", "Tumkur West",
    "Tumkur Central", "Tumkur Bypass", "Tumkur Main Road", "Tumkur Industrial Area", "Tumkur University",
    "Tumkur Railway Station", "Tumkur Bus Stand", "SIT Tumkur", "Siddaganga Matha", "Kyathasandra",
    "Hebbur", "Mallasandra", "Gubbi", "Koratagere", "Tiptur", "Turuvekere", "Kunigal", "Sira", "Pavagada",
    "Madhugiri", "Chikkanayakanahalli",

    # ========== MYSURU AREAS ==========
    "Mysuru", "Mysore", "Mysore City", "Mysore North", "Mysore South", "Mysore East", "Mysore West", "Mysore Central",
    "Mysore Main Road", "Mysore Bypass", "Mysore Industrial Area", "Mysore University", "Mysore Palace",
    "Mysore Railway Station", "Mysore Bus Stand", "Jayanagar Mysore", "Kuvempunagar Mysore", "Vijayanagar Mysore",
    "Saraswathipuram Mysore", "Gokulam Mysore", "Vontikoppal Mysore", "Yadavgiri Mysore", "Lakshmipuram Mysore",
    "Shivrampete Mysore", "Chamundipuram Mysore", "Nazarbad Mysore", "Bannimantap Mysore", "Metagalli Mysore",
    "Hebbal Mysore", "Belagola Mysore", "Srirampura Mysore"
]

# ================= TOP 405 AREAS ACROSS INDIA'S TOP 30 CITIES =================
# Each area is searched as "<area>, <city>" so Google Maps doesn't confuse
# same-named localities (e.g. Civil Lines, MG Road, Vijay Nagar) across cities.

INDIA_TOP30_CITY_AREAS = {
    "Mumbai": [
        "Andheri West", "Andheri East", "Bandra West", "Bandra East", "Juhu", "Santacruz",
        "Vile Parle", "Goregaon", "Malad", "Kandivali", "Borivali", "Dahisar", "Powai",
        "Ghatkopar", "Kurla", "Chembur", "Dadar", "Worli", "Lower Parel", "Colaba", "Fort", "Mulund",
    ],
    "Delhi": [
        "Connaught Place", "Karol Bagh", "Rajouri Garden", "Janakpuri", "Dwarka", "Lajpat Nagar",
        "South Extension", "Saket", "Hauz Khas", "Greater Kailash", "Vasant Kunj", "Defence Colony",
        "Nehru Place", "Kalkaji", "Mayur Vihar", "Laxmi Nagar", "Preet Vihar", "Pitampura",
        "Rohini", "Model Town", "Chandni Chowk", "Punjabi Bagh",
    ],
    "Bengaluru": [
        "Koramangala", "Indiranagar", "HSR Layout", "Whitefield", "Jayanagar", "JP Nagar",
        "BTM Layout", "Marathahalli", "Electronic City", "Malleshwaram", "Rajajinagar", "Basavanagudi",
        "Banashankari", "Hebbal", "Yelahanka", "Bellandur", "Sarjapur Road", "Hennur", "KR Puram", "Vijayanagar",
    ],
    "Hyderabad": [
        "Banjara Hills", "Jubilee Hills", "Gachibowli", "HITEC City", "Madhapur", "Kondapur",
        "Kukatpally", "Ameerpet", "Begumpet", "Secunderabad", "Somajiguda", "Himayatnagar",
        "Abids", "Dilsukhnagar", "LB Nagar", "Uppal", "Miyapur", "Manikonda", "Mehdipatnam", "Kompally",
    ],
    "Chennai": [
        "T Nagar", "Anna Nagar", "Adyar", "Velachery", "Mylapore", "Nungambakkam", "Egmore",
        "Tambaram", "Porur", "Guindy", "Besant Nagar", "Kodambakkam", "Vadapalani", "Ashok Nagar",
        "KK Nagar", "Chromepet", "Sholinganallur", "Perungudi", "OMR", "Ambattur",
    ],
    "Kolkata": [
        "Park Street", "Salt Lake", "New Town", "Ballygunge", "Gariahat", "Behala", "Tollygunge",
        "Jadavpur", "Dum Dum", "Howrah", "Esplanade", "Bhowanipore", "Alipore", "Rajarhat",
        "Garia", "Kasba", "Lake Town",
    ],
    "Pune": [
        "Kothrud", "Hinjewadi", "Wakad", "Baner", "Aundh", "Viman Nagar", "Kharadi", "Hadapsar",
        "Koregaon Park", "Shivajinagar", "Deccan", "Camp", "Pimpri", "Chinchwad", "Magarpatta",
        "Wagholi", "Katraj",
    ],
    "Ahmedabad": [
        "Navrangpura", "Satellite", "Vastrapur", "Bodakdev", "Prahlad Nagar", "SG Highway",
        "Maninagar", "Bopal", "Gota", "Chandkheda", "Naranpura", "Paldi", "Thaltej",
        "Ellisbridge", "Nikol", "Vastral",
    ],
    "Surat": [
        "Adajan", "Vesu", "Athwa", "Piplod", "Citylight", "Varachha", "Katargam", "Udhna",
        "Pal", "Althan", "Ghod Dod Road", "Rander",
    ],
    "Jaipur": [
        "Malviya Nagar", "Vaishali Nagar", "Mansarovar", "C Scheme", "Raja Park", "Tonk Road",
        "Jagatpura", "Sodala", "Bani Park", "Vidhyadhar Nagar", "Sanganer", "Pratap Nagar",
        "MI Road", "Jhotwara",
    ],
    "Lucknow": [
        "Gomti Nagar", "Hazratganj", "Aliganj", "Indira Nagar", "Alambagh", "Aminabad",
        "Mahanagar", "Jankipuram", "Vikas Nagar", "Chinhat", "Ashiyana", "Rajajipuram", "Sushant Golf City",
    ],
    "Kanpur": [
        "Swaroop Nagar", "Kakadeo", "Kidwai Nagar", "Govind Nagar", "Civil Lines", "Arya Nagar",
        "Kalyanpur", "Panki", "Shyam Nagar", "Barra",
    ],
    "Nagpur": [
        "Dharampeth", "Sitabuldi", "Sadar", "Civil Lines", "Manish Nagar", "Pratap Nagar",
        "Wardha Road", "Hingna", "Manewada", "Nandanvan", "Ramdaspeth", "Gandhibagh",
    ],
    "Indore": [
        "Vijay Nagar", "Palasia", "Rajwada", "Bhawarkuan", "AB Road", "MG Road", "Sudama Nagar",
        "Rau", "Annapurna", "Scheme 54", "Nipania", "Bengali Square",
    ],
    "Thane": [
        "Ghodbunder Road", "Vartak Nagar", "Naupada", "Majiwada", "Kolshet", "Hiranandani Estate",
        "Manpada", "Kalwa", "Wagle Estate", "Vasant Vihar",
    ],
    "Bhopal": [
        "MP Nagar", "Arera Colony", "New Market", "Kolar Road", "Hoshangabad Road", "Shahpura",
        "Bairagarh", "Ayodhya Bypass", "Indrapuri", "Habibganj", "Awadhpuri",
    ],
    "Visakhapatnam": [
        "MVP Colony", "Dwaraka Nagar", "Gajuwaka", "Madhurawada", "Siripuram", "Seethammadhara",
        "Akkayyapalem", "Rushikonda", "Pendurthi", "Asilmetta", "Maddilapalem",
    ],
    "Patna": [
        "Boring Road", "Kankarbagh", "Bailey Road", "Rajendra Nagar", "Patliputra Colony",
        "Fraser Road", "Danapur", "Ashok Rajpath", "Kidwaipuri", "Anisabad", "Gandhi Maidan",
    ],
    "Vadodara": [
        "Alkapuri", "Akota", "Gotri", "Manjalpur", "Karelibaug", "Fatehgunj", "Sayajigunj",
        "Vasna Road", "Waghodia Road", "Nizampura", "Sama",
    ],
    "Ghaziabad": [
        "Indirapuram", "Vaishali", "Raj Nagar Extension", "Kaushambi", "Vasundhara",
        "Crossings Republik", "Raj Nagar", "Kavi Nagar", "Vijay Nagar", "Mohan Nagar",
    ],
    "Ludhiana": [
        "Sarabha Nagar", "Model Town", "BRS Nagar", "Civil Lines", "Ferozepur Road",
        "Pakhowal Road", "Dugri", "Ghumar Mandi", "Focal Point", "Haibowal",
    ],
    "Agra": [
        "Sanjay Place", "Kamla Nagar", "Dayal Bagh", "Sikandra", "Tajganj", "Shahganj",
        "Civil Lines", "Fatehabad Road", "Belanganj", "Khandari",
    ],
    "Nashik": [
        "College Road", "Gangapur Road", "Nashik Road", "Panchavati", "Indira Nagar", "Satpur",
        "Ambad", "CIDCO", "Dwarka", "Pathardi Phata",
    ],
    "Faridabad": [
        "Sector 15", "Sector 21", "NIT", "Old Faridabad", "Ballabgarh", "Greater Faridabad",
        "Sector 16", "Neharpar", "Surajkund", "Sector 37",
    ],
    "Gurugram": [
        "DLF Phase 1", "DLF Phase 2", "DLF Phase 3", "DLF Phase 4", "Sohna Road", "Golf Course Road",
        "MG Road", "Cyber City", "Sector 14", "Sushant Lok", "Palam Vihar", "South City", "Udyog Vihar",
    ],
    "Noida": [
        "Sector 18", "Sector 62", "Sector 50", "Sector 15", "Sector 63", "Sector 76", "Sector 137",
        "Noida Extension", "Greater Noida", "Sector 44", "Sector 27", "Sector 104", "Sector 128",
    ],
    "Coimbatore": [
        "RS Puram", "Gandhipuram", "Peelamedu", "Saibaba Colony", "Race Course", "Singanallur",
        "Saravanampatti", "Ramanathapuram", "Vadavalli", "Ukkadam", "Avinashi Road", "Kuniyamuthur",
    ],
    "Kochi": [
        "Edappally", "Kakkanad", "Kaloor", "Palarivattom", "Vyttila", "MG Road", "Fort Kochi",
        "Ernakulam North", "Panampilly Nagar", "Thrippunithura", "Aluva", "Kadavanthra",
    ],
    "Chandigarh": [
        "Sector 17", "Sector 22", "Sector 35", "Sector 8", "Sector 9", "Sector 43",
        "Industrial Area Phase 1", "Manimajra", "Mohali", "Zirakpur", "Panchkula", "Sector 34",
    ],
    "Navi Mumbai": [
        "Vashi", "Nerul", "Belapur", "Kharghar", "Airoli", "Ghansoli", "Kopar Khairane",
        "Sanpada", "Seawoods", "Panvel", "Kamothe", "Ulwe",
    ],
}

INDIA_TOP30_AREAS = [
    f"{area}, {city}"
    for city, areas in INDIA_TOP30_CITY_AREAS.items()
    for area in areas
]

# ================= NEW: EXTRA 595 AREAS -> 1000 TOTAL ACROSS THE SAME 30 CITIES =================

INDIA_EXTRA_CITY_AREAS = {
    "Mumbai": [
        "Lokhandwala", "Versova", "Jogeshwari", "Khar", "Matunga", "Sion", "Wadala", "Parel",
        "Prabhadevi", "Mahim", "Byculla", "Marine Lines", "Churchgate", "Nariman Point", "Malabar Hill",
        "Breach Candy", "Tardeo", "Grant Road", "Bhandup", "Vikhroli", "Kanjurmarg", "Chandivali",
        "Saki Naka", "Marol", "Oshiwara", "Mira Road", "Bhayandar", "Charni Road",
    ],
    "Delhi": [
        "Vasant Vihar", "Chanakyapuri", "Green Park", "Safdarjung Enclave", "Malviya Nagar", "Sarita Vihar",
        "Jasola", "Okhla", "Kirti Nagar", "Patel Nagar", "Paschim Vihar", "Uttam Nagar", "Vikaspuri",
        "Tilak Nagar", "Shalimar Bagh", "Ashok Vihar", "Kamla Nagar", "Civil Lines", "Shahdara",
        "Vivek Vihar", "Krishna Nagar", "Dilshad Garden", "Mehrauli", "Chhatarpur", "Sheikh Sarai",
        "Moti Nagar", "Naraina", "Rajendra Place",
    ],
    "Bengaluru": [
        "Sadashivanagar", "Frazer Town", "Richmond Town", "MG Road", "Ulsoor", "Domlur", "CV Raman Nagar",
        "Banaswadi", "Kalyan Nagar", "HBR Layout", "RT Nagar", "Sahakara Nagar", "Thanisandra", "Kengeri",
        "Nagarbhavi", "Basaveshwaranagar", "RR Nagar", "Uttarahalli", "Kanakapura Road", "Bannerghatta Road",
        "Bommanahalli", "Hulimavu", "Begur", "Haralur", "Kadubeesanahalli", "Brookefield", "Mahadevapura",
        "Hoodi", "Varthur", "Peenya",
    ],
    "Hyderabad": [
        "Film Nagar", "Nallagandla", "Tellapur", "Narsingi", "Kokapet", "Financial District", "Nanakramguda",
        "Shaikpet", "Tolichowki", "Attapur", "Kothapet", "Nagole", "Habsiguda", "Tarnaka", "Malkajgiri",
        "AS Rao Nagar", "ECIL", "Alwal", "Bowenpally", "Sainikpuri", "Moosapet", "KPHB Colony",
        "Nizampet", "Bachupally", "Chandanagar",
    ],
    "Chennai": [
        "Alwarpet", "RA Puram", "Kilpauk", "Purasawalkam", "Royapettah", "Thiruvanmiyur", "Neelankarai",
        "Injambakkam", "Thoraipakkam", "Pallikaranai", "Medavakkam", "Madipakkam", "Nanganallur", "Saidapet",
        "West Mambalam", "Valasaravakkam", "Virugambakkam", "Mogappair", "Kolathur", "Perambur",
        "Ashok Pillar", "Navalur", "Kelambakkam", "Pallavaram", "Teynampet",
    ],
    "Kolkata": [
        "Camac Street", "Elgin Road", "Lake Gardens", "Golf Green", "Jodhpur Park", "Southern Avenue",
        "Hazra", "Kalighat", "EM Bypass", "Mukundapur", "Santoshpur", "Baguiati", "Kestopur", "Shyambazar",
        "Bagbazar", "Sealdah", "Beliaghata", "Phoolbagan", "Topsia", "Tiljala", "Barasat", "Sodepur", "Belgharia",
    ],
    "Pune": [
        "Balewadi", "Pashan", "Bavdhan", "Erandwane", "Karve Nagar", "Warje", "Sinhagad Road", "Dhayari",
        "Bibwewadi", "Kondhwa", "NIBM Road", "Undri", "Wanowrie", "Fatima Nagar", "Kalyani Nagar", "Yerawada",
        "Vishrantwadi", "Dhanori", "Lohegaon", "Pimple Saudagar", "Pimple Nilakh", "Ravet", "Akurdi",
    ],
    "Ahmedabad": [
        "Ambawadi", "Shahibaug", "Memnagar", "Gurukul", "Science City", "Sola", "Shela", "South Bopal",
        "Ghatlodia", "Sabarmati", "Motera", "Naroda", "Bapunagar", "Odhav", "Isanpur", "Vejalpur",
        "Juhapura", "Jodhpur", "Makarba", "Iscon Cross Road", "Usmanpura", "Ashram Road",
    ],
    "Surat": [
        "Dumas Road", "Bhatar", "Parle Point", "Majura Gate", "Nanpura", "Ring Road", "Sarthana",
        "Mota Varachha", "Yogi Chowk", "Puna", "Amroli", "Jahangirpura", "Palanpur", "Bhestan",
        "Pandesara", "Sachin", "Kamrej", "Dindoli",
    ],
    "Jaipur": [
        "Civil Lines", "Ajmer Road", "Gopalpura", "Durgapura", "Shyam Nagar", "Nirman Nagar", "Jawahar Nagar",
        "Adarsh Nagar", "Bapu Nagar", "Lal Kothi", "Tilak Nagar", "Sitapura", "Muhana", "Khatipura",
        "Murlipura", "Shastri Nagar", "Kalwar Road", "Chitrakoot", "Amer Road", "Gandhi Nagar", "Sikar Road",
    ],
    "Lucknow": [
        "Kapoorthala", "Nirala Nagar", "Charbagh", "Lalbagh", "Rajendra Nagar", "Telibagh", "Faizabad Road",
        "Kursi Road", "Sitapur Road", "Raebareli Road", "Vrindavan Yojana", "Gomti Nagar Extension",
        "Shaheed Path", "Thakurganj", "Chowk", "Krishna Nagar", "Sarojini Nagar", "LDA Colony", "Nishatganj",
    ],
    "Kanpur": [
        "Mall Road", "Tilak Nagar", "Azad Nagar", "Ashok Nagar", "Pandu Nagar", "Sharda Nagar", "Vikas Nagar",
        "Keshav Nagar", "Naubasta", "Yashoda Nagar", "Rawatpur", "Gumti No 5", "Lal Bangla", "Jajmau", "Shastri Nagar",
    ],
    "Nagpur": [
        "Bajaj Nagar", "Laxmi Nagar", "Shankar Nagar", "Gokulpeth", "Trimurti Nagar", "Khamla", "Besa",
        "Somalwada", "Narendra Nagar", "Ajni", "Mankapur", "Katol Road", "Koradi Road", "Wathoda",
        "Hudkeshwar", "Itwari", "Medical Square", "Chhatrapati Square",
    ],
    "Indore": [
        "Saket Nagar", "Old Palasia", "New Palasia", "Rajendra Nagar", "Bicholi Mardana", "Kanadia Road",
        "Mahalaxmi Nagar", "Scheme 78", "Scheme 140", "Silicon City", "Khajrana", "LIG Square", "MR 10",
        "Ring Road", "Navlakha", "Tilak Nagar", "Manorama Ganj", "Geeta Bhawan",
    ],
    "Thane": [
        "Thane West", "Thane East", "Kopri", "Pokhran Road", "Panchpakhadi", "Louiswadi", "Kasarvadavali",
        "Owale", "Balkum", "Kapurbawdi", "Dhokali", "Teen Hath Naka", "Uthalsar", "Mumbra", "Brahmand",
    ],
    "Bhopal": [
        "Bittan Market", "Shivaji Nagar", "Char Imli", "Gulmohar Colony", "Saket Nagar", "Misrod",
        "Bawadia Kalan", "Chuna Bhatti", "Lalghati", "Kohefiza", "Idgah Hills", "Ashoka Garden",
        "Govindpura", "Piplani", "Karond", "TT Nagar", "Jahangirabad",
    ],
    "Visakhapatnam": [
        "Beach Road", "Daba Gardens", "Jagadamba Junction", "Waltair Uplands", "Lawsons Bay Colony",
        "Pedawaltair", "Visalakshi Nagar", "Yendada", "PM Palem", "Kommadi", "Marripalem", "NAD Junction",
        "Kancharapalem", "Murali Nagar", "Sheela Nagar", "Simhachalam", "Arilova",
    ],
    "Patna": [
        "Exhibition Road", "Bankipur", "Kadamkuan", "Shastri Nagar", "Raja Bazar", "Saguna More",
        "Ashiana Nagar", "Khagaul", "Phulwari Sharif", "Digha", "Bypass Road", "Kurji", "Punaichak",
        "Lohanipur", "Sri Krishna Puri",
    ],
    "Vadodara": [
        "Race Course", "Old Padra Road", "New VIP Road", "Harni", "Ajwa Road", "Tarsali", "Makarpura",
        "Atladara", "Vasna Bhayli Road", "Bhayli", "Subhanpura", "Diwalipura", "Chhani", "Productivity Road",
        "Sevasi", "Gorwa", "Mandvi",
    ],
    "Ghaziabad": [
        "Shalimar Garden", "Rajendra Nagar", "Nehru Nagar", "Patel Nagar", "Govindpuram", "Lal Kuan",
        "Shastri Nagar", "Sahibabad", "Pratap Vihar", "Siddharth Vihar", "Nyay Khand", "Ahinsa Khand",
        "Shakti Khand", "Vaibhav Khand", "Loni",
    ],
    "Ludhiana": [
        "Rajguru Nagar", "Kitchlu Nagar", "Gurdev Nagar", "Shastri Nagar", "Udham Singh Nagar", "Civil City",
        "Jawahar Nagar", "South City", "Model Gram", "Chandigarh Road", "Jamalpur", "Sahnewal", "Mall Road",
        "Kailash Nagar", "Lodhi Club Road",
    ],
    "Agra": [
        "Bodla", "Shastripuram", "Agra Cantt", "Raja Ki Mandi", "Hari Parvat", "Lohamandi", "Kargil Chauraha",
        "Awas Vikas Colony", "Trans Yamuna Colony", "Rambagh", "Delhi Gate", "Sadar Bazaar", "MG Road",
        "Kalindi Vihar", "Shamshabad Road",
    ],
    "Nashik": [
        "Mahatma Nagar", "Canada Corner", "Tidke Colony", "Govind Nagar", "Ashok Stambh", "Trimbak Road",
        "Mumbai Naka", "Upnagar", "Jail Road", "Deolali Camp", "Adgaon", "Makhmalabad Road", "Hirawadi",
        "Old Nashik", "Rajiv Nagar",
    ],
    "Faridabad": [
        "Sector 9", "Sector 11", "Sector 12", "Sector 14", "Sector 17", "Sector 28", "Sector 29", "Sector 31",
        "Sector 46", "Sector 81", "Sector 86", "Sector 88", "Sainik Colony", "Ashoka Enclave", "Charmwood Village",
    ],
    "Gurugram": [
        "DLF Phase 5", "Sector 29", "Sector 43", "Sector 45", "Sector 46", "Sector 49", "Sector 50", "Sector 56",
        "Sector 57", "Sector 65", "Sector 67", "Sector 82", "Golf Course Extension Road", "Sohna",
        "Nirvana Country", "Malibu Town", "Ardee City", "Old Gurgaon", "Sadar Bazaar", "New Colony",
        "Rajiv Chowk", "Manesar", "Dwarka Expressway", "Huda City Centre", "Shivaji Nagar",
    ],
    "Noida": [
        "Sector 1", "Sector 2", "Sector 4", "Sector 10", "Sector 11", "Sector 12", "Sector 16", "Sector 19",
        "Sector 22", "Sector 25", "Sector 29", "Sector 37", "Sector 41", "Sector 51", "Sector 52", "Sector 58",
        "Sector 59", "Sector 61", "Sector 71", "Sector 75", "Sector 78", "Sector 93", "Sector 94",
        "Sector 120", "Sector 150",
    ],
    "Coimbatore": [
        "Town Hall", "Ganapathy", "Kalapatti", "Vilankurichi", "Thudiyalur", "Kavundampalayam", "Sundarapuram",
        "Podanur", "Kovaipudur", "Selvapuram", "Sowripalayam", "Ramnagar", "Tatabad", "Sitra", "Hope College",
        "Ondipudur", "Neelambur", "Thondamuthur", "Edayarpalayam", "Pappanaickenpalayam",
    ],
    "Kochi": [
        "Marine Drive", "Elamakkara", "Chittoor Road", "Kacheripady", "Ravipuram", "Thevara", "Kundannoor",
        "Maradu", "Vazhakkala", "Thrikkakara", "Infopark", "Kalamassery", "Cheranalloor", "Eroor",
        "Mattancherry", "Thoppumpady", "Willingdon Island", "Elamkulam", "Vennala", "Palluruthy",
    ],
    "Chandigarh": [
        "Sector 7", "Sector 10", "Sector 11", "Sector 15", "Sector 20", "Sector 21", "Sector 26", "Sector 27",
        "Sector 32", "Sector 33", "Sector 37", "Sector 38", "Sector 44", "Sector 46", "Industrial Area Phase 2",
        "Mohali Phase 7", "Mohali Sector 70", "Kharar", "Panchkula Sector 5", "Panchkula Sector 20",
    ],
    "Navi Mumbai": [
        "Juinagar", "Turbhe", "Rabale", "Kalamboli", "Taloja", "Karanjade", "New Panvel", "Sector 17 Vashi",
        "Palm Beach Road", "Nerul West", "Nerul East", "Mahape", "Dronagiri", "Uran", "Khandeshwar", "Darave",
    ],
}

# Merge 405 + 595 = 1000, city by city (keeps each city's areas together)
INDIA_1000_CITY_AREAS = {
    city: INDIA_TOP30_CITY_AREAS.get(city, []) + INDIA_EXTRA_CITY_AREAS.get(city, [])
    for city in INDIA_TOP30_CITY_AREAS
}

INDIA_1000_AREAS = [
    f"{area}, {city}"
    for city, areas in INDIA_1000_CITY_AREAS.items()
    for area in areas
]

# Active list the scraper loops over.
# Other options: INDIA_TOP30_AREAS (405) or BANGALORE_KARNATAKA_AREAS
ALL_AREAS = INDIA_1000_AREAS

# ================= NEW: 3000 AREAS - 100 PER CITY x 30 CITIES =================
# First the hand-picked areas above, then real India Post office localities
# for that city, then real sector numbers for planned cities (Noida, Gurugram,
# Faridabad, Chandigarh, Navi Mumbai, Ghaziabad), and finally nearby
# post-office villages where a city needed a few more.

INDIA_3000_CITY_AREAS = {
    'Mumbai': [
        'Andheri West', 'Andheri East', 'Bandra West', 'Bandra East', 'Juhu', 'Santacruz', 'Vile Parle',
        'Goregaon', 'Malad', 'Kandivali', 'Borivali', 'Dahisar', 'Powai', 'Ghatkopar', 'Kurla', 'Chembur',
        'Dadar', 'Worli', 'Lower Parel', 'Colaba', 'Fort', 'Mulund', 'Lokhandwala', 'Versova', 'Jogeshwari',
        'Khar', 'Matunga', 'Sion', 'Wadala', 'Parel', 'Prabhadevi', 'Mahim', 'Byculla', 'Marine Lines',
        'Churchgate', 'Nariman Point', 'Malabar Hill', 'Breach Candy', 'Tardeo', 'Grant Road', 'Bhandup',
        'Vikhroli', 'Kanjurmarg', 'Chandivali', 'Saki Naka', 'Marol', 'Oshiwara', 'Mira Road', 'Bhayandar',
        'Charni Road', 'Aareymilk Colony', 'Agripada', 'Ambewadi', 'Andheri', 'Antop Hill', 'Anushakti Nagar',
        'Asvini', 'Azad Nagar', 'BPC Jacob Circle', 'Bandra', 'Bangur Nagar', 'Barc', 'Barve Nagar',
        'Bazargate', 'Bhandup East', 'Bhandup Ind. Estate', 'Bhandup West', 'Bharat Nagar', 'Bhawani Shankar',
        'Bhawani Shankar Rd', 'Borivali East', 'Borivali West', 'Central Building', 'Chakala Midc',
        'Chamarbaug', 'Charkop', 'Chaupati', 'Chembur Extension', 'Chembur Rs', 'Chinchbunder', 'Chinchpokli',
        'Chunabhatti', 'Colaba Bazar', 'Cumballa Hill', 'Cumballa Sea Face', 'Dadar Colony', 'Dahisar RS',
        'Danda', 'Daulat Nagar', 'Delisle Road', 'Dharavi', 'Dharavi Road', 'Dockyard Road',
        'Dr Deshmukh Marg', 'Falkland Road', 'Fci', 'Ghatkopar West', 'Girgaon', 'Gokhale Road',
        'Goregaon East',
    ],
    'Delhi': [
        'Connaught Place', 'Karol Bagh', 'Rajouri Garden', 'Janakpuri', 'Dwarka', 'Lajpat Nagar',
        'South Extension', 'Saket', 'Hauz Khas', 'Greater Kailash', 'Vasant Kunj', 'Defence Colony',
        'Nehru Place', 'Kalkaji', 'Mayur Vihar', 'Laxmi Nagar', 'Preet Vihar', 'Pitampura', 'Rohini',
        'Model Town', 'Chandni Chowk', 'Punjabi Bagh', 'Vasant Vihar', 'Chanakyapuri', 'Green Park',
        'Safdarjung Enclave', 'Malviya Nagar', 'Sarita Vihar', 'Jasola', 'Okhla', 'Kirti Nagar',
        'Patel Nagar', 'Paschim Vihar', 'Uttam Nagar', 'Vikaspuri', 'Tilak Nagar', 'Shalimar Bagh',
        'Ashok Vihar', 'Kamla Nagar', 'Civil Lines', 'Shahdara', 'Vivek Vihar', 'Krishna Nagar',
        'Dilshad Garden', 'Mehrauli', 'Chhatarpur', 'Sheikh Sarai', 'Moti Nagar', 'Naraina', 'Rajendra Place',
        'Abul Fazal Enclave-I', 'Adrash Nagar', 'Ajmeri Gate Extension', 'Alaknanda', 'Aliganj', 'Alipur',
        'Amar Colony', 'Anand Niketan', 'Anand Parbat', 'Anand Parbat Indl. Area', 'Anand Vihar',
        'Anandvas Shakurpur', 'Andrewsganj', 'Ansari Nagar', 'Arjungarh', 'Aruna Nagar', 'Ashok Nagar',
        'Ashoka Park Extension', 'Avantika', 'Azad Nagar', 'Babarpur', 'Badarpur', 'Badli', 'Balbir Nagar',
        'Bank Street', 'Baratooti', 'Baroda House', 'Bawana', 'Bazar Road', 'Bengali Market',
        'Bhagat Singh Market', 'Bhajan Pura', 'Bhola Nath Nagar', 'Bijwasan', 'Brahampuri', 'Btps', 'Burari',
        'Chand Nagar', 'Chattarpur', 'Chawri Bazar', 'Chhawla', 'Chittranjan Park', 'Cod',
        'Constitution House', 'Dakshinpuri Phase-I', 'Dakshinpuri Phase-II', 'Dakshinpuri Phase-III',
        'Dareeba', 'Dargah Sharif', 'Darya Ganj',
    ],
    'Bengaluru': [
        'Koramangala', 'Indiranagar', 'HSR Layout', 'Whitefield', 'Jayanagar', 'JP Nagar', 'BTM Layout',
        'Marathahalli', 'Electronic City', 'Malleshwaram', 'Rajajinagar', 'Basavanagudi', 'Banashankari',
        'Hebbal', 'Yelahanka', 'Bellandur', 'Sarjapur Road', 'Hennur', 'KR Puram', 'Vijayanagar',
        'Sadashivanagar', 'Frazer Town', 'Richmond Town', 'MG Road', 'Ulsoor', 'Domlur', 'CV Raman Nagar',
        'Banaswadi', 'Kalyan Nagar', 'HBR Layout', 'RT Nagar', 'Sahakara Nagar', 'Thanisandra', 'Kengeri',
        'Nagarbhavi', 'Basaveshwaranagar', 'RR Nagar', 'Uttarahalli', 'Kanakapura Road', 'Bannerghatta Road',
        'Bommanahalli', 'Hulimavu', 'Begur', 'Haralur', 'Kadubeesanahalli', 'Brookefield', 'Mahadevapura',
        'Hoodi', 'Varthur', 'Peenya', 'Adugodi', 'Agram', 'Anandnagar', 'Anekal', 'Anjanapura', 'Ashoknagar',
        'Attibele', 'Austin Town', 'B Sk II Stage', 'Banashankari III Stage', 'Bangalore', 'Bangalore Bazaar',
        'Bangalore City', 'Bangalore Corporation Building', 'Bangalore Dist Offices Bldg',
        'Bangalore Sub Foreign Post', 'Bannerghatta', 'Benson Town', 'Bettahalsur', 'Bhattarahalli',
        'Bnagalore Viswavidalaya', 'Bommasandra Industrial Estate', 'CMP Centre And School', 'Carmelram',
        'Chamrajpet', 'Chandapura', 'Chandra Lay Out', 'Chickpet', 'Chikkabidarkal', 'Chikkalasandra',
        'Dasarahalli', 'Deepanjalinagar', 'Devasandra', 'Doddakallasandra', 'Doorvaninagar',
        'Dr. Ambedkar Veedhi', 'Dr. Shivarama Karanth Nagar', 'Electronics City', 'Epip', 'Fraser Town',
        'Gaviopuram Extension', 'Gayathrinagar', 'Girinagar', 'Gottigere', 'Hampinagar', 'Hebbal Kempapura',
        'Herohalli', 'HighCourt', 'Hulsur Bazaar', 'Industrial Estate',
    ],
    'Hyderabad': [
        'Banjara Hills', 'Jubilee Hills', 'Gachibowli', 'HITEC City', 'Madhapur', 'Kondapur', 'Kukatpally',
        'Ameerpet', 'Begumpet', 'Secunderabad', 'Somajiguda', 'Himayatnagar', 'Abids', 'Dilsukhnagar',
        'LB Nagar', 'Uppal', 'Miyapur', 'Manikonda', 'Mehdipatnam', 'Kompally', 'Film Nagar', 'Nallagandla',
        'Tellapur', 'Narsingi', 'Kokapet', 'Financial District', 'Nanakramguda', 'Shaikpet', 'Tolichowki',
        'Attapur', 'Kothapet', 'Nagole', 'Habsiguda', 'Tarnaka', 'Malkajgiri', 'AS Rao Nagar', 'ECIL',
        'Alwal', 'Bowenpally', 'Sainikpuri', 'Moosapet', 'KPHB Colony', 'Nizampet', 'Bachupally',
        'Chandanagar', 'A.Gs Office', 'Administrative Buildings', 'Amberpet', 'Anandbagh', 'Anandnagar',
        'Andhra Mahila Sabha', 'Aoc Records', 'Aphb Colony Moulali', 'Ashoknagar', 'Balanagar Township',
        'Barkatpura', 'Basheerabad', 'Bazarghat', 'Begumbazar', 'Begumpet Policelines', 'Bharat Nagar Colony',
        'Bhaskar Nagar', 'Bolarum', 'Bolarum Bazar', 'Bompalli', 'CIE Balangar', 'Chaithanyapuri Colony',
        'Chevella', 'Cuc', 'Cyberabad', 'Darushifa', 'Dharur', 'Dilsukhnagar Colony', 'Dr As Rao Nagar',
        'Dr.B R Ambedkar O.U', 'EME Records', 'Erragadda', 'Falaknuma', 'Fatehdarwaza', 'Fathenagar Colony',
        'Gagan Mahal', 'Gandhinagar', 'Ghatkesar', 'Golconda', 'Golconda Chowrastha', 'Gsi Bandlaguda',
        'HMT Township', 'Haiglines', 'Hakimpet', 'Hayatnagar', 'Himayathnagar', 'Himmatnagar',
        'Hindustan Cables Ltd', 'Humayunnagar', 'Hussainialam', 'Hyderabad Jubilee',
        'Hyderabad Public School', 'Hydershahkote', 'IDA Jeedimetla', 'Ibrahim Bagh Lines',
    ],
    'Chennai': [
        'T Nagar', 'Anna Nagar', 'Adyar', 'Velachery', 'Mylapore', 'Nungambakkam', 'Egmore', 'Tambaram',
        'Porur', 'Guindy', 'Besant Nagar', 'Kodambakkam', 'Vadapalani', 'Ashok Nagar', 'KK Nagar',
        'Chromepet', 'Sholinganallur', 'Perungudi', 'OMR', 'Ambattur', 'Alwarpet', 'RA Puram', 'Kilpauk',
        'Purasawalkam', 'Royapettah', 'Thiruvanmiyur', 'Neelankarai', 'Injambakkam', 'Thoraipakkam',
        'Pallikaranai', 'Medavakkam', 'Madipakkam', 'Nanganallur', 'Saidapet', 'West Mambalam',
        'Valasaravakkam', 'Virugambakkam', 'Mogappair', 'Kolathur', 'Perambur', 'Ashok Pillar', 'Navalur',
        'Kelambakkam', 'Pallavaram', 'Teynampet', 'Agaram', 'Alwarthirunagar', 'Ambattur Indl Estate',
        'Aminjikarai', 'Anna Nagar East', 'Anna Nagar Western Extension', 'Anna Road', 'Arumbakkam', 'Avadi',
        'Aynavaram', 'Chepauk', 'Chetput', 'Chintadripet', 'Choolaimedu', 'Cvrde', 'Edapalayam', 'Egmore ND',
        'Ekkaduthangal', 'Ennore RS', 'Ennore Thermal Station', 'Ernavur', 'Ethiraj Salai', 'Flower Bazaar',
        'Flowers Road', 'Fort St George', 'Gopalapuram', 'Greams Road', 'Guindy Industrial Estate',
        'Guindy North', 'Hindi Prachar Sabha', 'Icf Colony', 'Jafferkhanpet', 'Jawahar Nagar', 'Kadirvedu',
        'Kaladipet', 'Kalaignar Karunanidhi Nagar', 'Kamarajnagar', 'Kasturibai Nagar', 'Kodungaiyur',
        'Korattur', 'Korattur RS', 'Kotturpuram', 'Kovur', 'Koyambedu', 'Koyambedu Wholesale Market Com',
        'Kumaran Nagar', 'Lloyds Estate', 'Madhavaram', 'Madhavaram Milk Colony', 'Madras Electricity System',
        'Maduravoyal', 'Mambalam R.S', 'Manali', 'Manali New Town', 'Mandaveli',
    ],
    'Kolkata': [
        'Park Street', 'Salt Lake', 'New Town', 'Ballygunge', 'Gariahat', 'Behala', 'Tollygunge', 'Jadavpur',
        'Dum Dum', 'Howrah', 'Esplanade', 'Bhowanipore', 'Alipore', 'Rajarhat', 'Garia', 'Kasba', 'Lake Town',
        'Camac Street', 'Elgin Road', 'Lake Gardens', 'Golf Green', 'Jodhpur Park', 'Southern Avenue',
        'Hazra', 'Kalighat', 'EM Bypass', 'Mukundapur', 'Santoshpur', 'Baguiati', 'Kestopur', 'Shyambazar',
        'Bagbazar', 'Sealdah', 'Beliaghata', 'Phoolbagan', 'Topsia', 'Tiljala', 'Barasat', 'Sodepur',
        'Belgharia', 'A.Road', 'Abinash Chaowdhury Lane', 'Ahritola', 'Alambazar', 'Alipore Bodyguard Line',
        'Alipore Dist Board', 'Amrita Bazar Partika', 'Andul Road', 'Archana', 'Ashokegarh', 'Asylum Lane',
        'B.Garden', 'Badartala', 'Baghajatin', 'Baghbazar', 'Baisnabpara Bazar', 'Bakery Road', 'Baksara',
        'Bakultala', 'Balitikuri', 'Ballygunge RS', 'Bamangachi', 'Bamboovila', 'Bandhaghat', 'Barabazar',
        'Baranagar', 'Barisha', 'Bartala', 'Batiatala', 'Beadon Street', 'Bediapara',
        'Behala Municipal Market', 'Beleghata', 'Belgachia', 'Belgachia Mansatala', 'Belgachia Road',
        'Bengal Chemical', 'Bengal Immunity', 'Bhairab Dutta Lane', 'Bhawanipore', 'Bidhan Sarani',
        'Bidhangarh', 'Bijoygarh', 'Bonhooghly', 'Bosepukur Road', 'Bowbazar', 'Brace Bridge',
        'Brahma Samaj Road', 'Chakraberia', 'Chatterjee Hat', 'Chetla', 'Chittaranjan Avenue', 'Circular Rd',
        'Circus Avenue', 'Cmda Abasan', 'Colootola', 'Cossipore', 'Council House Street', 'Cows Ghat Rd',
        'Customs House',
    ],
    'Pune': [
        'Kothrud', 'Hinjewadi', 'Wakad', 'Baner', 'Aundh', 'Viman Nagar', 'Kharadi', 'Hadapsar',
        'Koregaon Park', 'Shivajinagar', 'Deccan', 'Camp', 'Pimpri', 'Chinchwad', 'Magarpatta', 'Wagholi',
        'Katraj', 'Balewadi', 'Pashan', 'Bavdhan', 'Erandwane', 'Karve Nagar', 'Warje', 'Sinhagad Road',
        'Dhayari', 'Bibwewadi', 'Kondhwa', 'NIBM Road', 'Undri', 'Wanowrie', 'Fatima Nagar', 'Kalyani Nagar',
        'Yerawada', 'Vishrantwadi', 'Dhanori', 'Lohegaon', 'Pimple Saudagar', 'Pimple Nilakh', 'Ravet',
        'Akurdi', 'Afmc', 'Anandnagar', 'Armament', 'Aundh T.S', 'Bajirao Road', 'Baner Road', 'Bhavani Peth',
        'Bhosari I.E', 'Bhosarigoan', 'Bhusari Colony', 'Bibvewadi', 'Botanical Garden', 'Chikhali',
        'Chinchwad East', 'Chinchwadgaon', 'Cod Dehu Road', 'Congress House Road', 'Dapodi', 'Dapodi Bazar',
        'Deccan Gymkhana', 'Dehu', 'Dhankawadi', 'Dr.B.A. Chowk', 'Dukirkline', 'East Khadki',
        'Ex. Serviceman Colony', 'Ganeshkhind', 'Ghorpade Peth', 'Ghorpuri Bazar', 'Govt. Polytechnic',
        'Guruwar Peth', 'Hadpsar I.E', 'Indrayaninagar', 'Infotech Park', 'Kapad Ganj', 'Kasarwadi',
        'Kasba Peth', 'Khadakwasla R.S', 'Khadki', 'Khadki Bazar', 'Khed Shivapur Baug', 'Koregaon Bhima',
        'Lohogaon', 'Lokmanyanagar', 'Loni Kalbhor', 'M.Phulenagar', 'Mangalwar Peth', 'Manjari Farm',
        'Market Yard', 'Masulkar Colony', 'Model Colony', 'Mohamadwadi', 'Mundhva AV', 'Nana Peth',
        'Narayan Peth', 'Navsahyadri', 'Nehrunagar', 'Parvati', 'Parvati Gaon', 'Phursungi',
    ],
    'Ahmedabad': [
        'Navrangpura', 'Satellite', 'Vastrapur', 'Bodakdev', 'Prahlad Nagar', 'SG Highway', 'Maninagar',
        'Bopal', 'Gota', 'Chandkheda', 'Naranpura', 'Paldi', 'Thaltej', 'Ellisbridge', 'Nikol', 'Vastral',
        'Ambawadi', 'Shahibaug', 'Memnagar', 'Gurukul', 'Science City', 'Sola', 'Shela', 'South Bopal',
        'Ghatlodia', 'Sabarmati', 'Motera', 'Naroda', 'Bapunagar', 'Odhav', 'Isanpur', 'Vejalpur', 'Juhapura',
        'Jodhpur', 'Makarba', 'Iscon Cross Road', 'Usmanpura', 'Ashram Road', 'Amraiwadi', 'Anandnagar',
        'Asarwa Chakla', 'Asarwa Ext South', 'Aslali', 'Azad Society', 'Behrampura', 'Bhairavnath Road',
        'Calico Mills', 'Ctm Char Rasta', 'D Cabin', 'Dariapur', 'Daxini Society', 'Delhi Gate',
        'Digvijaynagar', 'Dudheshwar Tavdipura', 'Gandhi Ashram', 'Gandhi Road', 'Gheekanta Road', 'Ghodasar',
        'Girdharnagar', 'Gita Mandir Road', 'Gomtipur', 'Jamalpur', 'Jantanagar', 'Jawahar Chowk',
        'Jivraj Park', 'Jodhpur Char Rasta', 'Kabir Chowk', 'Kalupur Chakla', 'Kathwada Maize Product',
        'Khadia', 'Khanpur', 'Khodiyarnagar', 'Khokhara Mehmadabad', 'Krishnanagar', 'Kubernagar',
        'Kubernagar B A', 'Lal Darwaja', 'Madhupura Market', 'Manek Chowk', 'Manekbag', 'Meghaningar',
        'Municipal Corporation', 'Nandej', 'Naranpura Vistar', 'Narayannagar', 'Naroda I E', 'Naroda Road',
        'Naroda S A', 'Narol', 'Nava Vadaj', 'Navjivan', 'Nirnaynagar', 'Noblenagar',
        'Odhav Industrial Estate', 'Polytechnic', 'Public Office', 'Raikhad', 'Railwaypura', 'Raipur',
        'Rajpur Gomtipur',
    ],
    'Surat': [
        'Adajan', 'Vesu', 'Athwa', 'Piplod', 'Citylight', 'Varachha', 'Katargam', 'Udhna', 'Pal', 'Althan',
        'Ghod Dod Road', 'Rander', 'Dumas Road', 'Bhatar', 'Parle Point', 'Majura Gate', 'Nanpura',
        'Ring Road', 'Sarthana', 'Mota Varachha', 'Yogi Chowk', 'Puna', 'Amroli', 'Jahangirpura', 'Palanpur',
        'Bhestan', 'Pandesara', 'Sachin', 'Kamrej', 'Dindoli', 'Adityanagar', 'Anand Mahal Road',
        'Athwalines', 'Baleshwar', 'Bhagal', 'Bhatha', 'Bhavanivad', 'Bombay Market', 'Chalthan', 'Dumas',
        'Gangadhara RS', 'Ghala', 'Gopipura', 'Hajira', 'Inderpura', 'Jhampa', 'Kadodara',
        'Kamrej Char Rasta', 'Katargam GIDC', 'Kathor', 'Khatodara', 'Kholvad', 'Kim', 'Kosamba',
        'Kribhconagar', 'Lajpore', 'Limbayat', 'Mahidharpura', 'Mor', 'Mosali', 'Nandniketan', 'Nawabwadi',
        'Olpad', 'Orna', 'Palsana', 'Parvat Patia', 'Puna Kumbharia', 'Puni', 'Ramnagar', 'Rustampura',
        'Sachin G.I.D.C', 'Sagrampura Putli', 'Sevni', 'Surat City', 'Surat RS', 'Surat Textile Market',
        'Udhnagam', 'Umbhel', 'Varachha Road', 'Variavi Bhagal', 'Vasta Devdi Road', 'Vav Kathodara', 'Abhva',
        'Abrama', 'Adajan Dn', 'Amalsadi', 'Ambheta', 'Ambheti', 'Anita', 'Antroli', 'Ariana', 'Asnad',
        'Asta', 'Bagumara', 'Bamroli', 'Barasado', 'Barbodhan', 'Bhadol', 'Bhagwa', 'Bhandut',
    ],
    'Jaipur': [
        'Malviya Nagar', 'Vaishali Nagar', 'Mansarovar', 'C Scheme', 'Raja Park', 'Tonk Road', 'Jagatpura',
        'Sodala', 'Bani Park', 'Vidhyadhar Nagar', 'Sanganer', 'Pratap Nagar', 'MI Road', 'Jhotwara',
        'Civil Lines', 'Ajmer Road', 'Gopalpura', 'Durgapura', 'Shyam Nagar', 'Nirman Nagar', 'Jawahar Nagar',
        'Adarsh Nagar', 'Bapu Nagar', 'Lal Kothi', 'Tilak Nagar', 'Sitapura', 'Muhana', 'Khatipura',
        'Murlipura', 'Shastri Nagar', 'Kalwar Road', 'Chitrakoot', 'Amer Road', 'Gandhi Nagar', 'Sikar Road',
        'Achrol', 'Amarsar', 'Amba Bari', 'Amer', 'Amer Clark Hotel', 'Andhi', 'Arjun Lal Sethi Nagar',
        'Ashok Nagar', 'Badhal', 'Bagru', 'Bajaj Nagar', 'Barkat Nagar', 'Bassi', 'Bhabroo', 'Bhankrota',
        'Bhura Tiba', 'Chaksu', 'Chandpole Bazar', 'Chittora Renwal', 'Chomu', 'Dehar Ka Balaji', 'Dudu',
        'Dwarikapuri', 'Etwa Bhopji', 'Gathwadi', 'Govind Nagar', 'Govindgarh', 'Haldiyon Ka Rasta',
        'Harmada', 'Heerapura', 'Indra Bazar', 'Industrial Area Jhotwara', 'Industrial Estate', 'Jahota',
        'Jaipur City', 'Jaipur R.S', 'Jaisinghpura Khore', 'Jaitpura I A', 'Jamdoli', 'Jamwaramgarh',
        'Janta Colony', 'Jhalana Doongri', 'Jobner', 'Kaladera', 'Kalwad', 'Kanota', 'Khatipura Road',
        'Khejroli', 'Kishanpole Bazar', 'Kotkhawada', 'Kotputli', 'Krishi Upaj Mandi', 'Krishna Mandir',
        'Madhorajpura', 'Mahindra World City', 'Malviya Nagar Sector 11,12', 'Manoharpur', 'Med', 'Morija',
        'Moti Doongari Road', 'Mozmabad', 'Mrec Jaipur', 'Nangal Jaisabohara', 'Naraina', 'Nareda',
    ],
    'Lucknow': [
        'Gomti Nagar', 'Hazratganj', 'Aliganj', 'Indira Nagar', 'Alambagh', 'Aminabad', 'Mahanagar',
        'Jankipuram', 'Vikas Nagar', 'Chinhat', 'Ashiyana', 'Rajajipuram', 'Sushant Golf City', 'Kapoorthala',
        'Nirala Nagar', 'Charbagh', 'Lalbagh', 'Rajendra Nagar', 'Telibagh', 'Faizabad Road', 'Kursi Road',
        'Sitapur Road', 'Raebareli Road', 'Vrindavan Yojana', 'Gomti Nagar Extension', 'Shaheed Path',
        'Thakurganj', 'Chowk', 'Krishna Nagar', 'Sarojini Nagar', 'LDA Colony', 'Nishatganj', '32 Bn PAC',
        'Aashiana', 'Adarsh Nagar', 'Aishbagh', 'Aliganj Extension', 'Amausi Ad', 'Aminabad Park',
        'Anandnagar', 'Arya Nagar', 'Avas Vikas Colony', 'Bakshi Ka Talab', 'Banthra', 'Barha',
        'Blunt Square', 'C&w Work Shop', 'CPMG Campus', 'Canal Colony', 'Chandganj', 'Cimap', 'Daliganj',
        'Darul Safa', 'Dilkusha', 'FFTC Indaurabagh', 'Ganesh Ganj', 'Ghazipur', 'Gokhley Marg', 'Golaganj',
        'Gomtinagar Vistar', 'Gosainganj', 'Gurdwara', 'Hasnain Market', 'Husainabad', 'Iim Mubarakpur',
        'Ind.Area Sarojininagar', 'Indiranagar Sector 14', 'Indiranagar Sector 18', 'Indiranagar Sector 21',
        'Industria Area Chinhat', 'Industrial Area', 'Itaunja', 'Jankipuram Extension', 'Kakori', 'Kalyanpur',
        'Locomotive W Shop', 'Lonikatra', 'Lucknow Chowk', 'Maharishi Vidya Mandir', 'Malihabad', 'Mall',
        'Manaknagar', 'Manasnagar', 'Mansoor Nagar', 'Mohanlalganj', 'Nadwa', 'Nagram', 'Narain Nagar',
        'Naubasta', 'Navinmandi', 'Naya Gaon', 'New Ganeshganj', 'New Hyderabad', 'Nigohan', 'Pandariba',
        'Pawanpuri', 'Rahimabad', 'Raja Bazar', 'Saadatganj', 'Sanatan Dharam Vidya Peeth',
    ],
    'Kanpur': [
        'Swaroop Nagar', 'Kakadeo', 'Kidwai Nagar', 'Govind Nagar', 'Civil Lines', 'Arya Nagar', 'Kalyanpur',
        'Panki', 'Shyam Nagar', 'Barra', 'Mall Road', 'Tilak Nagar', 'Azad Nagar', 'Ashok Nagar',
        'Pandu Nagar', 'Sharda Nagar', 'Vikas Nagar', 'Keshav Nagar', 'Naubasta', 'Yashoda Nagar', 'Rawatpur',
        'Gumti No 5', 'Lal Bangla', 'Jajmau', 'Shastri Nagar', 'Anand Nagar', 'Anwarganj', 'Armapore',
        'Armapore Estate', 'Avas Vikas Yojna No. 3', 'Barra Vishwa Bank Sector-A', 'Bidhnoo', 'Bima Vihar',
        'Birhana Raod', 'Cambridge Road', 'Cat', 'Chakarpur', 'Chakeri Aerodrum', 'Chaubepur', 'Chauki Jarib',
        'Cod', 'Colonelganj', 'Dhankutti', 'Dmsrde', 'Elgin Mills', 'Fahimabad', 'Farrashkhana',
        'Gandhi Grame', 'Ghatampur', 'Govind Nagar West', 'Gwaltoli', 'Harjinder Nagar', 'Hatia', 'Hbti',
        'Hns Nagar', 'Indira Nagar', 'Industrial Estate', 'Jawahar Nagar', 'Juhi Colony', 'Kanpur West',
        'Kaushalpuri', 'Keshav Puram', 'Khapra Mohal', 'Krishna Nagar', 'Mandhana', 'Motijheel',
        'Munshipurwa', 'Napier Road', 'Naramau', 'Narwal', 'Naveen Market', 'Naveen Nagar', 'Nawabganj',
        'Nayaganj', 'New Pac Lines', 'Nirala Nagar', 'Nsi', 'Philkhana', 'Purana Kanpur', 'RBI Colony',
        'Railganj', 'Rambagh', 'Ratan Lal Nagar', 'Sachendi', 'Saketpuri', 'Sarsaul', 'Sarvodaya Nagar',
        'Shivaji Nagar', 'Shiwans Tanney', 'Sisamau', 'Swarup Nagar', 'Udyog Nagar', 'Vijai Nagar', 'Amour',
        'Aranjhami', 'Baikuthpur', 'Bairi', 'Baraigarh', 'Bausar', 'Behta Gambhirpur',
    ],
    'Nagpur': [
        'Dharampeth', 'Sitabuldi', 'Sadar', 'Civil Lines', 'Manish Nagar', 'Pratap Nagar', 'Wardha Road',
        'Hingna', 'Manewada', 'Nandanvan', 'Ramdaspeth', 'Gandhibagh', 'Bajaj Nagar', 'Laxmi Nagar',
        'Shankar Nagar', 'Gokulpeth', 'Trimurti Nagar', 'Khamla', 'Besa', 'Somalwada', 'Narendra Nagar',
        'Ajni', 'Mankapur', 'Katol Road', 'Koradi Road', 'Wathoda', 'Hudkeshwar', 'Itwari', 'Medical Square',
        'Chhatrapati Square', 'Abhyankar Nagar', 'Ayodhya Nagar', 'BESA Road', 'Bagadganj', 'Bezonbagh',
        'Borgaon Road', 'Bori', 'Bureau Of Mines', 'Coal Estate', 'Congress Nagar', 'Dattawadi', 'Dhantoli',
        'Dighori Naka', 'Dr.Ambedkar Marg', 'Ganjipeth', 'Giripeth', 'Godhani', 'Hanuman Nagar', 'Hitavada',
        'Imamwada', 'Indl.Area Nagpur', 'Industrial Area Butibori', 'Jaitala', 'Jaripatka',
        'Kalmna Market Yard', 'Kamthi', 'Kamthi City', 'Kasturchand Park', 'Khare Town', 'MIDC Nagpur',
        'Mahal', 'Mahatma Fule Bazar', 'Manewada Road', 'Mhalginagar', 'Mohan Nagar', 'Mominpura',
        'Nadt Campus', 'Nagpur City', 'Nandavan Colony', 'Nayapura', 'Neeri', 'Netaji Market',
        'Panchsheel Nagar', 'Parvati Nagar', 'Patwardhan Ground', 'Raje Raghujinagar', 'Ranapratap Nagar',
        'Ravi Nagar', 'Sadar Bazar', 'Samartha Nagar', 'Seminary Hills', 'Shradhananpeth', 'Srpf',
        'Ujwal Nagar', 'Uppalwadi', 'Vayusena Nagar', 'Vishwakarma Nagar', 'Vivekanand Nagar', 'Wadi',
        'Adegaon', 'Amgaon Deori', 'Ashta', 'Bazargaon', 'Bela', 'Bhandewadi', 'Borkhedi', 'Dawlameti',
        'Deoli Kalbande', 'Dhamna', 'Dongargaon',
    ],
    'Indore': [
        'Vijay Nagar', 'Palasia', 'Rajwada', 'Bhawarkuan', 'AB Road', 'MG Road', 'Sudama Nagar', 'Rau',
        'Annapurna', 'Scheme 54', 'Nipania', 'Bengali Square', 'Saket Nagar', 'Old Palasia', 'New Palasia',
        'Rajendra Nagar', 'Bicholi Mardana', 'Kanadia Road', 'Mahalaxmi Nagar', 'Scheme 78', 'Scheme 140',
        'Silicon City', 'Khajrana', 'LIG Square', 'MR 10', 'Ring Road', 'Navlakha', 'Tilak Nagar',
        'Manorama Ganj', 'Geeta Bhawan', 'Bijasan Road', 'Gurunanak Chauk', 'Iim Campus Rao', 'Indore Cat',
        'Indore City-2', 'Indore Cloth Market', 'Indore Courts', 'Indore DDU Nagar', 'Indore Industrial Area',
        'Indore Kanadia Road', 'Indore Khajrana', 'Indore Kumar Khadi', 'Indore Manorama Ganj',
        'Indore Nagar', 'Indore Pardesipura', 'Indore R.S.S.Nagar', 'Indore Raj Mohalla', 'Indore Ram Bagh',
        'Indore Siyaganj', 'Indore Takshashila', 'Indore Tillaknagar', 'Indore Tukoganj', 'Industrial Estate',
        'Juni Indore', 'Kasturbagram', 'Khatiwala Tank', 'Lokmanya Nagar Indore', 'Manglia', 'Manpur', 'Mhow',
        'Nanda Nagar', 'Pagnispaga Indore', 'Radio Colony Indore', 'Rao', 'Rasalpura', 'Sanwer',
        'Sanwer Link Road Indore', 'Shri Aurobindo', 'Sonway Bhensolay Audygik Kshet', 'Vallabhnagar',
        'Ajnod', 'Ambachandan', 'Badgonda', 'Badodia Khan', 'Bai', 'Baloda Tkun', 'Baoliakhurd',
        'Barlai Jagir', 'Bhagirath Pura', 'Bhagora', 'Bhatkhedi', 'Burankhedi', 'Chhota Bangarda', 'Chittoda',
        'Choral', 'Chordia', 'Dakachia', 'Datoda', 'Dharnaka', 'Dudhia', 'FC Ganj', 'Gawlipalasia',
        'Gujarkheda', 'Guran', 'Harsola', 'Hasalpur', 'Jamli', 'Jhalaria', 'Jindakheda', 'Joshiguradia',
    ],
    'Thane': [
        'Ghodbunder Road', 'Vartak Nagar', 'Naupada', 'Majiwada', 'Kolshet', 'Hiranandani Estate', 'Manpada',
        'Kalwa', 'Wagle Estate', 'Vasant Vihar', 'Thane West', 'Thane East', 'Kopri', 'Pokhran Road',
        'Panchpakhadi', 'Louiswadi', 'Kasarvadavali', 'Owale', 'Balkum', 'Kapurbawdi', 'Dhokali',
        'Teen Hath Naka', 'Uthalsar', 'Mumbra', 'Brahmand', 'Agashi', 'Apna Bazar', 'Arnala', 'Bassein',
        'Bassein Road', 'Bhayander East', 'Bhayander West', 'Boisar', 'Chinchani', 'Dahanu', 'Dahanu Road',
        'Dahanu TPS', 'Dapchari', 'Ganeshpuri', 'Gokhale Road', 'Jawhar', 'Jekegram', 'Kasa', 'Kelwa',
        'Kelwa-mahim', 'Kopri Colony', 'Manor', 'Mira', 'Mira Road', 'Mokhada', 'Nallosapare E', 'Nirmal',
        'Palghar', 'Papdi', 'Sandozbaugh', 'Satpati', 'Sopara', 'Suryanagar', 'Talasari', 'Tarapur',
        'Tarapur App', 'Tarapur Ti', 'Thane Bazar', 'Thane R.S', 'Umbarpada', 'Uttan', 'Vajreshwari',
        'Vangaon', 'Vasai East IE', 'Vasai Road E', 'Vikramgad', 'Virar', 'Virar East', 'Wagle I.E', 'Acchad',
        'Agarwadi', 'Agawan', 'Akkarpatti', 'Asangaon', 'Ase', 'Ashagad', 'Audhani', 'Badapokharan',
        'Bandhan', 'Bapugaon', 'Bategaon', 'Bavada', 'Beriste', 'Bhatane', 'Bhopoli', 'Bhuigaon', 'Bolinj',
        'Chandansar', 'Chandigaon', 'Charoti', 'Chas', 'Chikhal Dongre', 'Chikhale', 'Chitalsar Manpada',
        'Dabhadi',
    ],
    'Bhopal': [
        'MP Nagar', 'Arera Colony', 'New Market', 'Kolar Road', 'Hoshangabad Road', 'Shahpura', 'Bairagarh',
        'Ayodhya Bypass', 'Indrapuri', 'Habibganj', 'Awadhpuri', 'Bittan Market', 'Shivaji Nagar',
        'Char Imli', 'Gulmohar Colony', 'Saket Nagar', 'Misrod', 'Bawadia Kalan', 'Chuna Bhatti', 'Lalghati',
        'Kohefiza', 'Idgah Hills', 'Ashoka Garden', 'Govindpura', 'Piplani', 'Karond', 'TT Nagar',
        'Jahangirabad', '1100 Qrts', '3 EME Centre', 'Aiims', 'Air Port', 'Anand Nagar', 'Arera Hills',
        'Ayodhaya Nagar', 'Bag Mungalia', 'Bangrasia', 'Barkheda H.E', 'Barkhedi', 'Bazaria Shahajahanabad',
        'Berasia Bhopal', 'Berasia Road', 'Bhel', 'Chandbad', 'Chhola Road', 'Chouk', 'Dillod', 'E-2 Sector',
        'Gandhi Nagar', 'Hamidia Road', 'IISER Bhouri', 'Industrial Estate', 'Itwara', 'Jumerati',
        'Kamla Nagar', 'Lalariya', 'Mahaveer Nagar', 'Mandideep', 'Misord', 'Nazirabad', 'Nishatpura',
        'Obedullaganj', 'Old Secretriate', 'Peoples Campus', 'Rgpv', 'Satpura', 'Shahajahanabad',
        'Shastri Nagar', 'Shiksha Mandal', 'Sikandri Sarai', 'Subhash Nagar', 'Suraj Nagar', 'Trilanga',
        'Tulsi Nagar', 'Vidya Vihar', 'Amarawat Kalan', 'Arwaliya', 'Bagroda', 'Bairagarh Chichali',
        'Bairagarh Kalan', 'Balachoan', 'Balampur', 'Barkheda', 'Barkheda Baramad', 'Barkheda Nathu', 'Basai',
        'Bawachiya', 'Bhonri', 'Bilakho', 'Bishankhedi', 'Dhamarra', 'Dhaturiya', 'Dungariya', 'Fanda',
        'Gada Jangeer', 'Gunga', 'Harra Kheda', 'Imaliya', 'Islam Nagar', 'Jamunia Kalan',
    ],
    'Visakhapatnam': [
        'MVP Colony', 'Dwaraka Nagar', 'Gajuwaka', 'Madhurawada', 'Siripuram', 'Seethammadhara',
        'Akkayyapalem', 'Rushikonda', 'Pendurthi', 'Asilmetta', 'Maddilapalem', 'Beach Road', 'Daba Gardens',
        'Jagadamba Junction', 'Waltair Uplands', 'Lawsons Bay Colony', 'Pedawaltair', 'Visalakshi Nagar',
        'Yendada', 'PM Palem', 'Kommadi', 'Marripalem', 'NAD Junction', 'Kancharapalem', 'Murali Nagar',
        'Sheela Nagar', 'Simhachalam', 'Arilova', 'Aganampudi', 'Autonagar', 'Bheemunipatnam', 'Chinawaltair',
        'Chittivalasa', 'Fortward', 'Gandhigram', 'Ghandhi Place', 'Gnanapuram', 'Gopalapatnam',
        'Govt Dairy Farm', 'IRSD Area', 'Industrial Estate', 'Isakathota', 'Jawaharlalnehru Pharmacity',
        'Kgh', 'Kurupam Market', 'LIC Building', 'Maharanipeta', 'Malkapuram', 'Marripalem Vuda Colony',
        'Nausenabagh', 'New Colony', 'P & T Colony', 'Pedagantyada', 'Pendurthy', 'Pithapuram Colony',
        'Pothinamallayapalem', 'Salagramapuram', 'Sujatha Nagar', 'Turners Choultry', 'Ukkunagaram',
        'VM Bus Station', 'VM Steel Projrct Town Ship', 'Vadlapudi', 'Vepagunta', 'Visakhapatnam Port',
        'Visakhapatnam Steel Project', 'Waltair R S', 'Zinc Smelter P', 'Annavaram', 'Balacheruvu',
        'Boddapalem', 'Boni', 'Boyapalem', 'Chepaluppada', 'Chinamushidiwada', 'Chinnapuram',
        'Chintalaagaraharam', 'Chintalapalem', 'Chippada', 'Dakamarri', 'Dayalnagar', 'Devada', 'Dibbapalem',
        'Durganagar', 'Duvvada', 'Gandhavaram', 'Gandigundam', 'Gangavaram', 'Gidijala', 'Gorapalle',
        'Gottupalli', 'Gudilova', 'Gudivada', 'Gurrampalem', 'INS Kalinga', 'Islampeta', 'Jaggayyapalem',
        'Korada', 'Kovvada', 'Kusuluwada',
    ],
    'Patna': [
        'Boring Road', 'Kankarbagh', 'Bailey Road', 'Rajendra Nagar', 'Patliputra Colony', 'Fraser Road',
        'Danapur', 'Ashok Rajpath', 'Kidwaipuri', 'Anisabad', 'Gandhi Maidan', 'Exhibition Road', 'Bankipur',
        'Kadamkuan', 'Shastri Nagar', 'Raja Bazar', 'Saguna More', 'Ashiana Nagar', 'Khagaul',
        'Phulwari Sharif', 'Digha', 'Bypass Road', 'Kurji', 'Punaichak', 'Lohanipur', 'Sri Krishna Puri',
        'Aiims', 'Ashok Nagar', 'Bank Road', 'Bankipore', 'Bataganj', 'Begampur', 'Bihta', 'Chiraiyatand',
        'Chitragupta Nagar', 'Chowk Shikarpur', 'Danapur Bazar', 'Darul Mallick', 'Dighaghat',
        'Diwan Mohalla', 'Gardanibagh', 'Gulzarbagh', 'Hotel Republic', 'Indian Nation', 'Jamal Road',
        'K.Sector', 'Katra Bazar', 'Keshari Nagar', 'Khagaul Bazar', 'Kumhrar', 'Lai', 'Lohia Nagar',
        'Machharhatta', 'Machhuatoli', 'Mahavir Asthan', 'Mahendru', 'Makhdumpur Digha', 'Maner', 'Marufganj',
        'Mithapur', 'Nanmuhia', 'Naubatpur', 'Navshakti', 'Naya Tola', 'Neora', 'New Jaganpura',
        'New Jakkanpur', 'Pachhim Darwaza', 'Patel Nagar', 'Patliputra', 'Patna Aerodrome', 'Patna City',
        'Patna Collectoriate', 'Patna Sectt', 'Postal Park', 'R.Block', 'Rajapur Mainpura',
        'Ram Krishna Nagar', 'Sadaquat Ashram', 'Sadisopur', 'Sahay Nagar', 'Sheikhpura', 'Sri Madhoji Mills',
        'Vidyut Parisad', 'West Lohianagar', 'Ajwan', 'Akilpur', 'Alampur Gonpura', 'Alipur Bihta',
        'Amarpura', 'Amhara', 'Anandpur', 'Anda', 'Bahpura', 'Bairia', 'Bajitpur', 'Balua', 'Beapur', 'Beur',
        'Bindaul',
    ],
    'Vadodara': [
        'Alkapuri', 'Akota', 'Gotri', 'Manjalpur', 'Karelibaug', 'Fatehgunj', 'Sayajigunj', 'Vasna Road',
        'Waghodia Road', 'Nizampura', 'Sama', 'Race Course', 'Old Padra Road', 'New VIP Road', 'Harni',
        'Ajwa Road', 'Tarsali', 'Makarpura', 'Atladara', 'Vasna Bhayli Road', 'Bhayli', 'Subhanpura',
        'Diwalipura', 'Chhani', 'Productivity Road', 'Sevasi', 'Gorwa', 'Mandvi', 'Bajwa', 'Baranpura',
        'Bhadarwa', 'Bhaily', 'Bhalod', 'Chemical Industries', 'Chhani Rd', 'Choranda', 'Desar', 'Eme',
        'Fartilizer Nagar', 'Fateganj', 'Fatepura', 'Geb', 'Harni Colony', 'Industrial Estate', 'Jarod',
        'Jawahar Nagar', 'Kandari', 'Karkhadi', 'Khanderao Market', 'Koyali', 'Madanzampa', 'Maneja',
        'Masar Road', 'Miyagam Karjan', 'Mobha Road', 'Nandesari Ind. Estate', 'Padra', 'Panchvati',
        'Petrochemical', 'Petrochemical T Ship', 'Por', 'Pratapganj', 'Pratapnagar', 'Pratapnagar R.S',
        'Ranoli', 'Ranu', 'Rustampura', 'SRP Group I', 'Sadhli', 'Samlaya R S', 'Sandasal',
        'Santkawnar Colony', 'Sardar Nagar Society', 'Savli', 'Sayajiganj', 'Sharadnagar', 'Sokhda',
        'Soma Talav', 'Tundav', 'Vaghodia', 'Valan', 'Vidhyut Nagar Colony', 'Wadi S.N. Road', 'Abhol',
        'Adiran', 'Ajod', 'Ajwa Compound', 'Alva', 'Amaliyara', 'Ambada', 'Ambali', 'Amla', 'Amodar', 'Ampad',
        'Anastu', 'Angadh', 'Anjesar', 'Ankhol', 'Ankodia', 'Anti',
    ],
    'Ghaziabad': [
        'Indirapuram', 'Vaishali', 'Raj Nagar Extension', 'Kaushambi', 'Vasundhara', 'Crossings Republik',
        'Raj Nagar', 'Kavi Nagar', 'Vijay Nagar', 'Mohan Nagar', 'Shalimar Garden', 'Rajendra Nagar',
        'Nehru Nagar', 'Patel Nagar', 'Govindpuram', 'Lal Kuan', 'Shastri Nagar', 'Sahibabad', 'Pratap Vihar',
        'Siddharth Vihar', 'Nyay Khand', 'Ahinsa Khand', 'Shakti Khand', 'Vaibhav Khand', 'Loni',
        'Arya Nagar', 'Ashok Nagar', 'Babugarh', 'Bahadurgarh', 'Bharat Nagar', 'Bhopura', 'Chander Nagar',
        'Chikamberpur', 'Crossing Republik', 'Dhaulana', 'Garh Town', 'Garhmukhteshwer', 'Ghaziabad City',
        'Govindpuri', 'Gyan Lok', 'Hapur', 'Hapur Mandi', 'Harmukhpuri', 'Hindan Nagar', 'Hindon Air Field',
        'Kamla Nehru Nagar', 'Kishan Ganj', 'Kuchesar Chopla', 'Meerut Road', 'Model Town', 'Modi Nagar',
        'Murad Nagar', 'Murad Nagar Bazar', 'New Market Pilkhauwa', 'New Raj Nagar', 'Noida Sector 27',
        'Noida Sector 41', 'Old Raj Nagar', 'Raknpa', 'Ramte Ram Road', 'Shipra Sun City', 'Simbhaoli',
        'Tronica City', 'Vasundhra', 'Vijai Nagar', 'Vivekanand Nagar', 'Indirapuram Niti Khand 1',
        'Indirapuram Niti Khand 2', 'Indirapuram Niti Khand 3', 'Indirapuram Gyan Khand 1',
        'Indirapuram Gyan Khand 2', 'Indirapuram Gyan Khand 3', 'Indirapuram Gyan Khand 4',
        'Indirapuram Abhay Khand 1', 'Indirapuram Abhay Khand 2', 'Indirapuram Abhay Khand 3',
        'Indirapuram Nyay Khand 1', 'Indirapuram Nyay Khand 2', 'Indirapuram Nyay Khand 3',
        'Vaishali Sector 1', 'Vaishali Sector 2', 'Vaishali Sector 3', 'Vaishali Sector 4',
        'Vaishali Sector 5', 'Vaishali Sector 6', 'Vasundhara Sector 1', 'Vasundhara Sector 2',
        'Vasundhara Sector 3', 'Vasundhara Sector 4', 'Vasundhara Sector 5', 'Vasundhara Sector 6',
        'Vasundhara Sector 7', 'Vasundhara Sector 8', 'Vasundhara Sector 9', 'Vasundhara Sector 10',
        'Vasundhara Sector 11', 'Vasundhara Sector 12', 'Vasundhara Sector 13', 'Vasundhara Sector 14',
        'Vasundhara Sector 15',
    ],
    'Ludhiana': [
        'Sarabha Nagar', 'Model Town', 'BRS Nagar', 'Civil Lines', 'Ferozepur Road', 'Pakhowal Road', 'Dugri',
        'Ghumar Mandi', 'Focal Point', 'Haibowal', 'Rajguru Nagar', 'Kitchlu Nagar', 'Gurdev Nagar',
        'Shastri Nagar', 'Udham Singh Nagar', 'Civil City', 'Jawahar Nagar', 'South City', 'Model Gram',
        'Chandigarh Road', 'Jamalpur', 'Sahnewal', 'Mall Road', 'Kailash Nagar', 'Lodhi Club Road',
        'Aggar Nagar', 'Ayali Kalan', 'Baddowal', 'Basant Avenue', 'Bassian', 'Basti Jodhewal', 'Behlolpur',
        'Bharat Nagar', 'Cmc', 'Daba Road', 'Dakha', 'Dakha Mandi', 'Dehlon', 'Dhamote', 'Dhandari Kalan',
        'Doraha', 'Durgapuri', 'Eros Bajra Road', 'Ghawaddi', 'Ghudani Kalan', 'Ghungrana', 'Gill',
        'Gujjarwal', 'Guru Arjan Dev Nagar', 'Halwara', 'Halwara Aerodrome', 'Hambran', 'Handiaya', 'Hathur',
        'Indl Colony', 'Iqbal Ganj', 'Issru', 'Jamalpur Awana', 'Janta Nagar', 'Jarg', 'Jaspal Banger',
        'Jodhan', 'Jugiana', 'KCG Sudhar', 'Kakrala Kalan', 'Kamalpura', 'Katani Kalan', 'Kila Raipur',
        'Kohara', 'Labour Colony', 'Lalton Kalan', 'Latala', 'Lohora', 'Ludhiana Kty', 'Machhiwara',
        'Madhopuri', 'Mallah', 'Mann', 'Manuke', 'Millerganj', 'Mohie', 'Moti Nagar', 'Mundian Kalan',
        'Narangwal', 'Netaji Nagar', 'New Courts', 'New Hargobind Nagar', 'New Model Town', 'P&t Colony',
        'Pakhowal', 'Partpsinghwala', 'Passi Nagar', 'Payal', 'Raekot', 'Ramgarh', 'Rampur', 'Samrala',
        'Samrala City', 'Samrala Road', 'Sanehwal',
    ],
    'Agra': [
        'Sanjay Place', 'Kamla Nagar', 'Dayal Bagh', 'Sikandra', 'Tajganj', 'Shahganj', 'Civil Lines',
        'Fatehabad Road', 'Belanganj', 'Khandari', 'Bodla', 'Shastripuram', 'Agra Cantt', 'Raja Ki Mandi',
        'Hari Parvat', 'Lohamandi', 'Kargil Chauraha', 'Awas Vikas Colony', 'Trans Yamuna Colony', 'Rambagh',
        'Delhi Gate', 'Sadar Bazaar', 'MG Road', 'Kalindi Vihar', 'Shamshabad Road', '15 Btn PAC Agra',
        '509 Command', 'Achnera', 'Agra Barrcks', 'Agra Chauk', 'Agra City', 'Agra Fort', 'Akola',
        'Avas Vikas Colony', 'Bah', 'Balu Ganj', 'Barhan', 'Bhadrauli', 'Bhogipura', 'Civil Line',
        'Collectrate', 'Deori Road', 'Etmadpur', 'Fatehabad', 'Fatehabad Bazaar', 'Fatehapursikari',
        'Foundry Nagar', 'Gandhi Nagar', 'Gokulpura', 'Hotal Clarkshiraj', 'Idgha Colony', 'Indrapuram',
        'Industrial Estate', 'Iradat Nagar', 'Jagdish Pura', 'Jagner', 'Jaitpur', 'Johri Bazar', 'Kagrol',
        'Kalibari', 'Kamala Nagar', 'Karmyogi Enclave', 'Khandauli', 'Kheragarh', 'Kiraoli', 'Labour Colony',
        'Lajpat Kunj', 'Lawyers Colony', 'Malviya Kunj', 'Nai Ki Mandi', 'Namner', 'New Agra',
        'Phulatti Bazar', 'Pinahat', 'Prathvi Nath Fatak', 'Raja Mandi', 'Rakabganj', 'Rawatpara',
        'Sadar Bazar', 'Saiyan', 'Samsabad', 'Sarai Khawaja', 'Shahaganj', 'Shoe Market', 'Subji Mandi',
        'Taj', 'Taj Nagari', 'Vayu Vihar', 'Wazir Pura', 'Yamuna Bridge', 'Yamuna Kinara', 'Achnera Mandi',
        'Agwar', 'Aharan', 'Akhabai', 'Anwal Khera', 'Arela', 'Arhera', 'Arnota', 'Arrua Khas',
    ],
    'Nashik': [
        'College Road', 'Gangapur Road', 'Nashik Road', 'Panchavati', 'Indira Nagar', 'Satpur', 'Ambad',
        'CIDCO', 'Dwarka', 'Pathardi Phata', 'Mahatma Nagar', 'Canada Corner', 'Tidke Colony', 'Govind Nagar',
        'Ashok Stambh', 'Trimbak Road', 'Mumbai Naka', 'Upnagar', 'Jail Road', 'Deolali Camp', 'Adgaon',
        'Makhmalabad Road', 'Hirawadi', 'Old Nashik', 'Rajiv Nagar', 'Ambad A.S', 'Ashok Nagar', 'Bhagur',
        'Budhwar Peth', 'Chandori', 'Cidco Colony', 'Devlali', 'Devlali Bazar', 'Dwarka Corner',
        'Gandhi Nagar', 'Ghoti', 'Girnara', 'Gole Colony', 'Idgaon Devlali', 'Igatpuri',
        'Ind. Est. Malegaon Sinnar', 'India Security Press', 'Industrial Estate', 'Jeevan Prakash',
        'Kalaram Mandir', 'Lasalgaon', 'Meri Colony', 'Muhs', 'Nandurshingote', 'Nashik City',
        'Nashik Main Road', 'Nehru Nagar', 'Niphad', 'Ojhar', 'Ojhar A.F. Stn', 'Ojhar T.S', 'Panchvati',
        'Pimpalgaon Baswant', 'Puria Park', 'Satpur Township', 'Sawarkar Nagar', 'Saykheda', 'Sinnar',
        'Sukena', 'TP Station Eklahre', 'Trimbak Vidya Mandir', 'Trimurti Chowk', 'Ugaon', 'Vaitarna Nagar',
        'Vinchur', 'Wavi', 'Ycm Open Univesity', 'Agaskhind', 'Ahergaon', 'Alwand', 'Amba', 'Amboli', 'Amlon',
        'Anjneri', 'Ashewadi', 'Aswali Harsh', 'Aswali R.S', 'Baragaonpimpri', 'Barnes High School',
        'Belatgavhan', 'Belgaon Tarhale', 'Bharvir BK', 'Bhavali Khurd', 'Bhendali', 'Bhojapur',
        'Bhonsala Military School', "Boy's Town", 'Brahmanwade', 'Chas', 'Chatori', 'Chincholi', 'Chinchwade',
        'Dahiwadi', 'Dalpatpur', 'Dapur',
    ],
    'Faridabad': [
        'Sector 15', 'Sector 21', 'NIT', 'Old Faridabad', 'Ballabgarh', 'Greater Faridabad', 'Sector 16',
        'Neharpar', 'Surajkund', 'Sector 37', 'Sector 9', 'Sector 11', 'Sector 12', 'Sector 14', 'Sector 17',
        'Sector 28', 'Sector 29', 'Sector 31', 'Sector 46', 'Sector 81', 'Sector 86', 'Sector 88',
        'Sainik Colony', 'Ashoka Enclave', 'Charmwood Village', 'Amarnagar', 'Aurangabad',
        'Chawla Colony Ballabgarh', 'Escortsnagar Faridabad', 'Faridabad City', 'Faridabad Sector 12',
        'Faridabad Sector 15', 'Faridabad Sector 16', 'Faridabad Sector 16a', 'Faridabad Sector 18',
        'Faridabad Sector 22', 'Faridabad Sector 29', 'Faridabad Sector 3', 'Faridabad Sector 7',
        'Faridabad Sector 8', 'Faridabad Sector 9', 'Feroz Gandhi Nagar Faridabad', 'Hassanpur', 'Hathin',
        'Hodal', 'Industrial Area Faridabad', 'Jawahar Colony Faridabad', 'Jawahar Nagar Palwal',
        'Mathura Road Faridabad', 'New Township Palwal', 'Nh-2 Faridabad', 'Nh-3 Faridabad', 'Nh-4 Faridabad',
        'Nhpc Colony Faridabad', 'Palwal', 'Sector 91', 'Sector-21D', 'Surajkund Faridabad', 'Tigaon',
        'Sector 1', 'Sector 2', 'Sector 3', 'Sector 4', 'Sector 5', 'Sector 6', 'Sector 7', 'Sector 8',
        'Sector 10', 'Sector 13', 'Sector 18', 'Sector 19', 'Sector 20', 'Sector 22', 'Sector 23',
        'Sector 24', 'Sector 25', 'Sector 26', 'Sector 27', 'Sector 30', 'Sector 32', 'Sector 33',
        'Sector 34', 'Sector 35', 'Sector 36', 'Sector 38', 'Sector 39', 'Sector 40', 'Sector 41',
        'Sector 42', 'Sector 43', 'Sector 44', 'Sector 45', 'Sector 47', 'Sector 48', 'Sector 49',
        'Sector 50', 'Sector 51', 'Sector 52', 'Sector 53', 'Sector 54',
    ],
    'Gurugram': [
        'DLF Phase 1', 'DLF Phase 2', 'DLF Phase 3', 'DLF Phase 4', 'Sohna Road', 'Golf Course Road',
        'MG Road', 'Cyber City', 'Sector 14', 'Sushant Lok', 'Palam Vihar', 'South City', 'Udyog Vihar',
        'DLF Phase 5', 'Sector 29', 'Sector 43', 'Sector 45', 'Sector 46', 'Sector 49', 'Sector 50',
        'Sector 56', 'Sector 57', 'Sector 65', 'Sector 67', 'Sector 82', 'Golf Course Extension Road',
        'Sohna', 'Nirvana Country', 'Malibu Town', 'Ardee City', 'Old Gurgaon', 'Sadar Bazaar', 'New Colony',
        'Rajiv Chowk', 'Manesar', 'Dwarka Expressway', 'Huda City Centre', 'Shivaji Nagar', 'Arjun Nagar',
        'Badshahpur', 'Basai Road', 'Bhondsi', 'Bhorakalan', 'DLF Ph-II', 'DLF Ph-III', 'Dlf Qe',
        'Farrukh Nagar', 'Ferozepur Jhirka', 'Galleria DLF-IV', 'Garhi Harsaru', 'Gurgaon', 'Gurgaon Kty',
        'Gurgaon Sector 17', 'Gurgaon Sector 45', 'Gurgaon Sector 56', 'Gurgaon South City I',
        'Gurgaon South City II', 'Haillymandi', 'IMT Manesar', 'Industrial Estate', 'Kankarwali Rewari',
        'Khalilpur', 'Khandsa Road', 'Mini Sectt', 'Nagina', 'Nanukalan', 'Narsinghpur', 'Nuh', 'Palam Road',
        'Pataudi', 'Punhana', 'Railwary Road', 'Sohna Adda', 'Tauru', 'Tauru Extension Counter',
        'Urban Estate', 'Sector 1', 'Sector 2', 'Sector 3', 'Sector 4', 'Sector 5', 'Sector 6', 'Sector 7',
        'Sector 8', 'Sector 9', 'Sector 10', 'Sector 11', 'Sector 12', 'Sector 13', 'Sector 15', 'Sector 16',
        'Sector 17', 'Sector 18', 'Sector 19', 'Sector 20', 'Sector 21', 'Sector 22', 'Sector 23',
        'Sector 24', 'Sector 25',
    ],
    'Noida': [
        'Sector 18', 'Sector 62', 'Sector 50', 'Sector 15', 'Sector 63', 'Sector 76', 'Sector 137',
        'Noida Extension', 'Greater Noida', 'Sector 44', 'Sector 27', 'Sector 104', 'Sector 128', 'Sector 1',
        'Sector 2', 'Sector 4', 'Sector 10', 'Sector 11', 'Sector 12', 'Sector 16', 'Sector 19', 'Sector 22',
        'Sector 25', 'Sector 29', 'Sector 37', 'Sector 41', 'Sector 51', 'Sector 52', 'Sector 58',
        'Sector 59', 'Sector 61', 'Sector 71', 'Sector 75', 'Sector 78', 'Sector 93', 'Sector 94',
        'Sector 120', 'Sector 150', 'Alpha Greater Noida', 'Dadri', 'Jahangirpur', 'Jewar', 'Kakore',
        'Knowledge Park-I', 'Maharishi Nagar', 'Noida Sector 12', 'Noida Sector 16', 'Noida Sector 30',
        'Noida Sector 34', 'Noida Sector 37', 'Noida Sector 45', 'Noida Sector 55', 'Noida Sector 62',
        'Rabupura', 'Thora', 'Vidyut Nagar', 'Sector 3', 'Sector 5', 'Sector 6', 'Sector 7', 'Sector 8',
        'Sector 9', 'Sector 13', 'Sector 14', 'Sector 17', 'Sector 20', 'Sector 21', 'Sector 23', 'Sector 24',
        'Sector 26', 'Sector 28', 'Sector 30', 'Sector 31', 'Sector 32', 'Sector 33', 'Sector 34',
        'Sector 35', 'Sector 36', 'Sector 38', 'Sector 39', 'Sector 40', 'Sector 42', 'Sector 43',
        'Sector 45', 'Sector 46', 'Sector 47', 'Sector 48', 'Sector 49', 'Sector 53', 'Sector 54',
        'Sector 55', 'Sector 56', 'Sector 57', 'Sector 60', 'Sector 64', 'Sector 65', 'Sector 66',
        'Sector 67', 'Sector 68', 'Sector 69',
    ],
    'Coimbatore': [
        'RS Puram', 'Gandhipuram', 'Peelamedu', 'Saibaba Colony', 'Race Course', 'Singanallur',
        'Saravanampatti', 'Ramanathapuram', 'Vadavalli', 'Ukkadam', 'Avinashi Road', 'Kuniyamuthur',
        'Town Hall', 'Ganapathy', 'Kalapatti', 'Vilankurichi', 'Thudiyalur', 'Kavundampalayam',
        'Sundarapuram', 'Podanur', 'Kovaipudur', 'Selvapuram', 'Sowripalayam', 'Ramnagar', 'Tatabad', 'Sitra',
        'Hope College', 'Ondipudur', 'Neelambur', 'Thondamuthur', 'Edayarpalayam', 'Pappanaickenpalayam',
        'Alandurai', 'Amritanagar', 'CBE Mpl.Central Busstand', 'Cherannagar', 'Chettipalayam',
        'Chinnavedampatti', 'Coimbatore Aerodrome', 'Coimbatore Bazaar', 'Coimbatore Central',
        'Coimbatore Courts', 'Coimbatore Fort', 'Coimbatore Industrial Estate', 'Coimbatore Press Colony',
        'Coimbatore Racecourse', 'Coimbatore Ukkadam', 'Coimbatore West', 'Commercial Tax Office Building',
        'Gandhimaanagar', 'Gnanambika Mills', 'Jothipuram', 'Karamadai', 'Karunyanagar',
        'Kavundampalayam Colony', 'Komarapalayam Coimbatore', 'Krishnaswamy Nagar', 'Kuniamuthur',
        'Kuppakonanpudur', 'Lawley Road', 'Madukkarai', 'Mahadevapuram', 'Mettupalayam',
        'Mettupalayam Bazaar', 'Nanjundapuram', 'Narasimhanaickenpalayam', 'Neelikonampalayam',
        'Othakkalmandapam', 'Pappanaickenpalayam West', 'Pappanaickenpudur', 'Peelamedu East',
        'Periyanaickenpalayam', 'Perur', 'Podanur Newtown', 'Puliyakulam', 'Ramanathapuram Coimbatore',
        'Ramnagar Coimbatore', 'Rathinapuri', 'Rathinasabapathy Puram', 'Redfields', 'Saibaba Mission',
        'Sarkarsamakulam', 'Siddhapudur', 'Sinniampalayam', 'Sirumugai', 'Somanur',
        'Sri Ramakrishna Vidyalaya', 'Sukrawarpettai', 'Sulur', 'Tadagam', 'Telungupalayam', 'Tudiyalur',
        'Uppilipalayam', 'Vadamadurai Kurudampalayam', 'Vaiyampalayam', 'Velandipalayam', 'Vellalore',
        'Agraharasamakulam', 'Akkaraisengapalli', 'Alancombu',
    ],
    'Kochi': [
        'Edappally', 'Kakkanad', 'Kaloor', 'Palarivattom', 'Vyttila', 'MG Road', 'Fort Kochi',
        'Ernakulam North', 'Panampilly Nagar', 'Thrippunithura', 'Aluva', 'Kadavanthra', 'Marine Drive',
        'Elamakkara', 'Chittoor Road', 'Kacheripady', 'Ravipuram', 'Thevara', 'Kundannoor', 'Maradu',
        'Vazhakkala', 'Thrikkakara', 'Infopark', 'Kalamassery', 'Cheranalloor', 'Eroor', 'Mattancherry',
        'Thoppumpady', 'Willingdon Island', 'Elamkulam', 'Vennala', 'Palluruthy', 'AIMS Ponekkara', 'Alangad',
        'Aluva Bazar', 'Aluva Town Bus Stand', 'Ambalamedu', 'Ambalamugal', 'Angamally', 'Angamally South',
        'Arakunnam', 'Asamannoor', 'Athani', 'Ayyampilly', 'Binanipuram', 'Changampuzha Nagar',
        'Chendamangalam', 'Chengamanad', 'Cherai', 'Cheranallur', 'Chittoor-ekm', 'Chottanikkara', 'Chowara',
        'Cochin Special Economic Zone', 'Edakochi', 'Edapally', 'Edathala', 'Edavanakad', 'Elamkunnapuzha',
        'Ernakulam', 'Ernakulam Hindi Prachar Sabha', 'Erumathala', 'Hmt Colony', 'Infopark-Kochi',
        'Irimbanam', 'Kadavanthara', 'Kaitharam', 'Kalady', 'Kanjiramattom', 'Kanjoor', 'Kannamali',
        'Karukutty', 'Keezhillam', 'Kizhakkambalam', 'Kochi M.G.Road', 'Kolenchery', 'Koonammavu',
        'Koovappady', 'Kumarapuram', 'Kumbalangi', 'Kurumassery', 'Kuruppampady', 'Malayattoor', 'Malipuram',
        'Manjapra', 'Mannam Paravur', 'Matsyapuri', 'Mattancherry Jetty', 'Mattancherry Town', 'Mekkad',
        'Mookkannur', 'Moothakunnam', 'Mudikkal', 'Mulanthuruthy', 'Mulavukad', 'Mundamveli', 'Muppathadam',
        'Narakkal', 'Nayarambalam', 'Nettoor',
    ],
    'Chandigarh': [
        'Sector 17', 'Sector 22', 'Sector 35', 'Sector 8', 'Sector 9', 'Sector 43', 'Industrial Area Phase 1',
        'Manimajra', 'Mohali', 'Zirakpur', 'Panchkula', 'Sector 34', 'Sector 7', 'Sector 10', 'Sector 11',
        'Sector 15', 'Sector 20', 'Sector 21', 'Sector 26', 'Sector 27', 'Sector 32', 'Sector 33',
        'Sector 37', 'Sector 38', 'Sector 44', 'Sector 46', 'Industrial Area Phase 2', 'Mohali Phase 7',
        'Mohali Sector 70', 'Kharar', 'Panchkula Sector 5', 'Panchkula Sector 20', 'Aerodrome', 'Baltana',
        'Barwala', 'Chandi Mandir', 'Dadu Majra Colony', 'Dappar Ad', 'Derabassi', 'Dhakaoli',
        'Govt Press Chandigarh', 'Ind Area Chandigarh', 'Industrial Estate Panchkula', 'Kalka', 'Kalka R.S',
        'Khizrabad West', 'Kurali', 'Lalru', 'Maloya Colony', 'Mansa Devi Sector 5', 'Mauli Jagran',
        'Mhc Manimajra', 'Morni', 'Mubarakpur', 'Mullanpur', 'Naya Gaon', 'New Sectt Chandigarh',
        'Panchkula Sector 12', 'Panchkula Sector 4', 'Panchkula Sector 8', 'Pinjore', 'Raipur Rani',
        'Ram Darbar', 'Sector 12', 'Sector 14', 'Sector 15 Chandigarh', 'Sector 15 Panchkula', 'Sector 16',
        'Sector 18', 'Sector 19', 'Sector 20 Panchkula', 'Sector 23', 'Sector 27S.O', 'Sector 29',
        'Sector 30', 'Sector 31', 'Sector 36', 'Sector 40', 'Sector 47 Chandigarh', 'Sector-26 Panchkula',
        'Sialba Majri', 'Vidhansadan', 'Sector 1', 'Sector 2', 'Sector 3', 'Sector 4', 'Sector 5', 'Sector 6',
        'Sector 13', 'Sector 24', 'Sector 25', 'Sector 28', 'Sector 39', 'Sector 41', 'Sector 42',
        'Sector 45', 'Sector 47', 'Sector 48', 'Sector 49', 'Sector 50',
    ],
    'Navi Mumbai': [
        'Vashi', 'Nerul', 'Belapur', 'Kharghar', 'Airoli', 'Ghansoli', 'Kopar Khairane', 'Sanpada',
        'Seawoods', 'Panvel', 'Kamothe', 'Ulwe', 'Juinagar', 'Turbhe', 'Rabale', 'Kalamboli', 'Taloja',
        'Karanjade', 'New Panvel', 'Sector 17 Vashi', 'Palm Beach Road', 'Nerul West', 'Nerul East', 'Mahape',
        'Dronagiri', 'Uran', 'Khandeshwar', 'Darave', 'Belapur Node- III', 'Belapur Node- V', 'Jagdish Nagar',
        'Jnpt', 'Kalamboli Node', 'Khanda Colony', 'Kopar Khairne', 'Millenium Business Park', 'Mohopada',
        'Nerul Node-II', 'Nerul Node-III', 'Nerul Sector 48', 'Panvel City', 'Taloja A.V', 'Turbhe Market',
        'Vashi Sector 26', 'Vashi-VII', 'Kharghar Sector 1', 'Kharghar Sector 2', 'Kharghar Sector 3',
        'Kharghar Sector 4', 'Kharghar Sector 5', 'Kharghar Sector 6', 'Kharghar Sector 7',
        'Kharghar Sector 8', 'Kharghar Sector 9', 'Kharghar Sector 10', 'Kharghar Sector 11',
        'Kharghar Sector 12', 'Kharghar Sector 13', 'Kharghar Sector 14', 'Kharghar Sector 15',
        'Kharghar Sector 16', 'Kharghar Sector 17', 'Kharghar Sector 18', 'Kharghar Sector 19',
        'Kharghar Sector 20', 'Kharghar Sector 21', 'Kharghar Sector 22', 'Kharghar Sector 23',
        'Kharghar Sector 24', 'Kharghar Sector 25', 'Kharghar Sector 26', 'Kharghar Sector 27',
        'Kharghar Sector 28', 'Kharghar Sector 29', 'Kharghar Sector 30', 'Kharghar Sector 31',
        'Kharghar Sector 32', 'Kharghar Sector 33', 'Kharghar Sector 34', 'Kharghar Sector 35',
        'Kharghar Sector 36', 'Kharghar Sector 37', 'Kharghar Sector 38', 'Kharghar Sector 39',
        'Kharghar Sector 40', 'Nerul Sector 1', 'Nerul Sector 2', 'Nerul Sector 3', 'Nerul Sector 4',
        'Nerul Sector 5', 'Nerul Sector 6', 'Nerul Sector 7', 'Nerul Sector 8', 'Nerul Sector 9',
        'Nerul Sector 10', 'Nerul Sector 11', 'Nerul Sector 12', 'Nerul Sector 13', 'Nerul Sector 14',
        'Nerul Sector 15',
    ],
}

INDIA_3000_AREAS = [
    f"{area}, {city}"
    for city, areas in INDIA_3000_CITY_AREAS.items()
    for area in areas
]

# Active list: 3000 areas
ALL_AREAS = INDIA_3000_AREAS

# Every search = one keyword in one area -> 30,000 total.
# Grouped area by area so each city's results come in together.
JOB_SEP = " || "
ALL_JOBS = [f"{kw}{JOB_SEP}{area}" for area in ALL_AREAS for kw in SEARCH_KEYWORDS]

# ================= PARALLEL SHARDS (GitHub Actions matrix) =================
# SHARD_TOTAL=6 SHARD_INDEX=0..5 -> each runner takes its own set of cities
# and writes its own files, so 6 runners work at the same time without clashing.
SHARD_TOTAL = int(os.environ.get("SHARD_TOTAL", "1"))
SHARD_INDEX = int(os.environ.get("SHARD_INDEX", "0"))

if SHARD_TOTAL > 1:
    _all_cities = list(INDIA_3000_CITY_AREAS.keys())
    MY_CITIES = set(_all_cities[SHARD_INDEX::SHARD_TOTAL])
    ALL_JOBS = [j for j in ALL_JOBS if j.split(JOB_SEP, 1)[1].rsplit(", ", 1)[-1] in MY_CITIES]
    _sfx = f"_shard{SHARD_INDEX}"
    OUTPUT_WITH_WEBSITE = f"interior_india_30k_with_website{_sfx}.csv"
    OUTPUT_NO_WEBSITE = f"interior_india_30k_no_website{_sfx}.csv"
    OUTPUT_EXCEL = f"interior_india_30k{_sfx}.xlsx"
    DONE_AREAS_FILE = f"interior_india_30k_done_searches{_sfx}.txt"
    print(f"Shard {SHARD_INDEX + 1}/{SHARD_TOTAL} -> cities: {', '.join(sorted(MY_CITIES))}")

# ================= FUNCTIONS =================

def clean_phone(text):
    if not text:
        return ""
    cleaned = re.sub(r"[^\d+]", "", text)
    digits = re.sub(r"[^\d]", "", cleaned)
    if len(digits) >= 10:
        return cleaned
    return ""

CSV_HEADER = ["Company", "Phone", "Rating", "Reviews", "Website", "Area", "Timestamp",
              "City", "Address", "Category", "Maps URL", "Keyword"]

def create_writer(file):
    exists = os.path.exists(file)
    f = open(file, "a", newline="", encoding="utf-8")
    writer = csv.writer(f)

    if not exists or os.path.getsize(file) == 0:
        writer.writerow(CSV_HEADER)

    return f, writer

def city_of(area):
    return area.rsplit(", ", 1)[1] if ", " in area else ""

def load_done_areas():
    if not os.path.exists(DONE_AREAS_FILE):
        return set()
    with open(DONE_AREAS_FILE, encoding="utf-8") as f:
        return {line.strip() for line in f if line.strip()}

def mark_area_done(area):
    with open(DONE_AREAS_FILE, "a", encoding="utf-8") as f:
        f.write(area + "\n")

def load_seen_keys():
    # Rebuild dedupe keys from existing CSVs so a resumed run doesn't save repeats
    keys = set()
    for file in (OUTPUT_WITH_WEBSITE, OUTPUT_NO_WEBSITE):
        if not os.path.exists(file):
            continue
        with open(file, encoding="utf-8") as f:
            for row in csv.DictReader(f):
                keys.add(make_key(row.get("Company", ""), row.get("Phone", "")))
    return keys

def make_key(name, phone):
    # Name + phone, so the same brand in different cities is kept (different numbers)
    digits = re.sub(r"[^\d]", "", phone or "")[-10:]
    return f"{(name or '').strip().lower()}|{digits}"

def looks_like_interior(category, name):
    if not FILTER_INTERIOR_ONLY:
        return True
    text = f"{category} {name}".lower()
    return any(word in text for word in INTERIOR_CATEGORY_WORDS)

def safe_text(page, selector):
    try:
        el = page.locator(selector).first
        if el.count() > 0:
            return el.inner_text().strip()
    except:
        pass
    return ""

def extract_place(page):
    # Reads the open place panel on the right side of Google Maps
    name = safe_text(page, "h1.DUwDvf")

    phone = ""
    try:
        btn = page.locator('button[data-item-id*="phone"]').first
        if btn.count() > 0:
            phone = clean_phone(btn.inner_text())
    except:
        pass

    website = ""
    try:
        site = page.locator('a[data-item-id="authority"]').first
        if site.count() > 0:
            website = site.get_attribute("href") or ""
    except:
        pass

    rating = safe_text(page, 'div.F7nice span[aria-hidden="true"]')

    reviews = ""
    try:
        reviews_elem = page.locator('button[aria-label*="reviews"] span').first
        if reviews_elem.count() > 0:
            reviews = reviews_elem.inner_text()
    except:
        pass
    if not reviews:
        raw = safe_text(page, 'div.F7nice span[aria-label*="review"]')
        reviews = re.sub(r"[^\d,]", "", raw)

    address = ""
    try:
        addr = page.locator('button[data-item-id="address"]').first
        if addr.count() > 0:
            address = addr.inner_text().strip().replace("\n", " ")
    except:
        pass

    category = safe_text(page, "button.DkEaL")

    return {
        "name": name, "phone": phone, "website": website, "rating": rating,
        "reviews": reviews, "address": address, "category": category,
        "maps_url": page.url,
    }

# ================= FINAL EXCEL EXPORT =================

def build_excel():
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
    except ImportError:
        print("openpyxl not installed -> run: pip install openpyxl   (CSVs are still saved)")
        return

    def read_rows(file):
        if not os.path.exists(file):
            return []
        with open(file, encoding="utf-8") as f:
            return list(csv.reader(f))[1:]

    with_rows = read_rows(OUTPUT_WITH_WEBSITE)
    no_rows = read_rows(OUTPUT_NO_WEBSITE)

    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1F3A5F")

    def add_sheet(ws, title, rows):
        ws.title = title
        ws.append(CSV_HEADER)
        for c in ws[1]:
            c.font = head_font
            c.fill = head_fill
        for r in rows:
            ws.append(r + [""] * (len(CSV_HEADER) - len(r)))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        widths = [38, 16, 8, 10, 40, 30, 20, 16, 50, 26, 50, 30]
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w

    add_sheet(wb.active, "No Website (hot leads)", no_rows)
    add_sheet(wb.create_sheet(), "With Website", with_rows)

    # Summary per city
    ws = wb.create_sheet("Summary by City")
    ws.append(["City", "No Website", "With Website", "Total"])
    for c in ws[1]:
        c.font = head_font
        c.fill = head_fill
    counts = {}
    city_idx = CSV_HEADER.index("City")
    for rows, col in ((no_rows, 0), (with_rows, 1)):
        for r in rows:
            city = r[city_idx] if len(r) > city_idx and r[city_idx] else "Unknown"
            counts.setdefault(city, [0, 0])[col] += 1
    for city, (n, w) in sorted(counts.items(), key=lambda x: -(x[1][0] + x[1][1])):
        ws.append([city, n, w, n + w])
    ws.append(["TOTAL", len(no_rows), len(with_rows), len(no_rows) + len(with_rows)])
    ws[ws.max_row][0].font = Font(bold=True)
    for col, w in zip("ABCD", (20, 14, 14, 10)):
        ws.column_dimensions[col].width = w

    wb.save(OUTPUT_EXCEL)
    print(f"Excel report saved: {OUTPUT_EXCEL}")

# ================= SERVER HELPERS =================

def handle_consent(page):
    # Servers outside India often get Google's cookie consent page first
    try:
        if "consent.google" in page.url:
            for label in ("Accept all", "Reject all", "I agree"):
                btn = page.locator(f'button:has-text("{label}")').first
                if btn.count() > 0:
                    btn.click(timeout=5000)
                    page.wait_for_load_state("domcontentloaded")
                    time.sleep(2)
                    return
    except:
        pass

def is_blocked(page):
    # Google's "unusual traffic" captcha page
    try:
        if "/sorry/" in page.url:
            return True
        if page.locator('iframe[src*="recaptcha"]').count() > 0:
            return True
    except:
        pass
    return False

# ================= FILES =================

with_file, with_writer = create_writer(OUTPUT_WITH_WEBSITE)
no_file, no_writer = create_writer(OUTPUT_NO_WEBSITE)

saved_count = 0
seen = load_seen_keys()
done_areas = load_done_areas()

remaining = [j for j in ALL_JOBS if j not in done_areas]
print(f"Keywords: {len(SEARCH_KEYWORDS)} | Areas: {len(ALL_AREAS)} | Cities: {len(INDIA_3000_CITY_AREAS)}")
print(f"Searches total: {len(ALL_JOBS)} | already done: {len(ALL_JOBS) - len(remaining)} | remaining: {len(remaining)}")
print(f"Businesses already saved earlier: {len(seen)}")

run_start = time.time()

# ================= SCRAPER =================

try:
    with sync_playwright() as p:

        launch_kwargs = dict(
            user_data_dir=USER_DATA_DIR,
            headless=HEADLESS,
            args=[
                "--start-maximized",
                "--no-sandbox",
                "--disable-dev-shm-usage",
                "--disable-blink-features=AutomationControlled",
            ],
            viewport={"width": 1920, "height": 1080},
            locale="en-US",                 # keeps "reviews" labels in English
            timezone_id="Asia/Kolkata",
            user_agent=USER_AGENT,
            extra_http_headers={"Accept-Language": "en-US,en;q=0.9"},
        )
        if CHROME_PATH and os.path.exists(CHROME_PATH):
            launch_kwargs["executable_path"] = CHROME_PATH

        context = p.chromium.launch_persistent_context(**launch_kwargs)

        page = context.new_page()

        for idx, job in enumerate(ALL_JOBS):

            if job in done_areas:
                continue

            keyword, area = job.split(JOB_SEP, 1)

            if MAX_RUNTIME_MINUTES and (time.time() - run_start) / 60 >= MAX_RUNTIME_MINUTES:
                print(f"\nReached MAX_RUNTIME_MINUTES={MAX_RUNTIME_MINUTES} - stopping cleanly.")
                break

            done_now = len(done_areas)
            elapsed = time.time() - run_start
            finished_this_run = done_now - (len(ALL_JOBS) - len(remaining))
            eta = ""
            if finished_this_run > 0:
                per_area = elapsed / finished_this_run
                left = len(ALL_JOBS) - done_now
                eta = f" | ETA ~{per_area * left / 3600:.1f} hrs"

            print(f"\n[{idx+1}/{len(ALL_JOBS)}] {keyword} -> {area}{eta}")

            query = f"{keyword} {area}"
            url = "https://www.google.com/maps/search/" + urllib.parse.quote_plus(query)

            try:
                page.goto(url)
            except:
                continue

            page.wait_for_load_state("domcontentloaded")
            time.sleep(4)

            handle_consent(page)

            if is_blocked(page):
                print(f"⚠️ Google captcha / unusual traffic - sleeping {CAPTCHA_COOLDOWN_MIN} min, will retry this search on next run/loop")
                time.sleep(CAPTCHA_COOLDOWN_MIN * 60)
                continue

            city = city_of(area)
            area_saved = 0

            def save(info):
                global saved_count
                name = info["name"]
                if not name:
                    return 0
                key = make_key(name, info["phone"])
                if key in seen:
                    return 0
                if not looks_like_interior(info["category"], name):
                    return 0
                # Skip if no phone and no website
                if not info["phone"] and not info["website"]:
                    return 0
                seen.add(key)

                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                row = [name, info["phone"], info["rating"], info["reviews"], info["website"], area, timestamp,
                       city, info["address"], info["category"], info["maps_url"], keyword]

                if info["website"]:
                    with_writer.writerow(row)
                    with_file.flush()
                    print(f"🌐 {name[:40]} - {area}")
                else:
                    no_writer.writerow(row)
                    no_file.flush()
                    print(f"📵 {name[:40]} - {area}")

                saved_count += 1
                return 1

            # ================= WAIT FOR FEED =================

            try:
                page.wait_for_selector('div[role="feed"]', timeout=15000)
            except:
                # Maps sometimes opens a single business directly instead of a list
                try:
                    if page.locator("h1.DUwDvf").count() > 0:
                        area_saved += save(extract_place(page))
                        mark_area_done(job)
                        done_areas.add(job)
                        continue
                except:
                    pass
                print("Feed not loaded")
                continue

            # ================= SCROLL =================

            last_count = 0
            same_count_rounds = 0

            for _ in range(MAX_SCROLLS):

                try:
                    page.evaluate("""
                    () => {
                        const feed = document.querySelector('div[role="feed"]');
                        if(feed) {
                            feed.scrollBy(0, feed.scrollHeight);
                        }
                    }
                    """)
                except:
                    break

                time.sleep(0.7)

                # Stop early when Maps shows "You've reached the end of the list"
                # or when no new cards load for several rounds
                try:
                    if page.locator("span.HlvSq").count() > 0:
                        break
                    current = page.locator("div.Nv2PK").count()
                    if current == last_count:
                        same_count_rounds += 1
                        if same_count_rounds >= 5:
                            break
                    else:
                        same_count_rounds = 0
                        last_count = current
                except:
                    pass

            # ================= BUSINESS CARDS =================

            cards = page.locator("div.Nv2PK")
            count = cards.count()

            print("Businesses found:", count)

            for i in range(min(count, CLICK_LIMIT)):

                try:

                    card = cards.nth(i)
                    card.scroll_into_view_if_needed()

                    try:
                        card.click(timeout=2000)
                    except:
                        page.evaluate("(el) => el.click()", card)

                    time.sleep(1)

                    area_saved += save(extract_place(page))

                except Exception as e:
                    continue

            print(f"✅ {keyword} -> {area}: {area_saved} new | total saved this run: {saved_count}")
            mark_area_done(job)
            done_areas.add(job)

            # Fresh Excel every EXCEL_EVERY searches (download it anytime from the server)
            if EXCEL_EVERY and len(done_areas) % EXCEL_EVERY == 0:
                try:
                    with_file.flush(); no_file.flush()
                    build_excel()
                except Exception as e:
                    print("Excel build skipped:", e)

            # Small random pause so traffic looks less robotic from a datacenter IP
            time.sleep(random.uniform(2, 5))

        context.close()

except KeyboardInterrupt:
    print("\nStopped by user - progress saved. Run again to resume.")

with_file.close()
no_file.close()

build_excel()

print("\n" + "="*50)
print("SCRAPING COMPLETE" if len(done_areas) >= len(ALL_JOBS) else "SCRAPING PAUSED")
print("="*50)
print(f"Searches done: {len(done_areas)}/{len(ALL_JOBS)}")
print(f"Businesses saved this run: {saved_count}")
print(f"With websites: Check {OUTPUT_WITH_WEBSITE}")
print(f"Without websites: Check {OUTPUT_NO_WEBSITE}")
print(f"Excel report: {OUTPUT_EXCEL}")
print("="*50)