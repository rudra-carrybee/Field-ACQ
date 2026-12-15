# -*- coding: utf-8 -*-
"""
CarryBee Express Ltd — CREATE INSIDE DHAKA MASTER TERRITORY MAPPING — 2027
Source data module.

Hierarchy: Division -> Zonal Manager -> Zone -> Hub -> Area -> Commercial Market -> Field Officer

Verification codes
  V = Verified – Public Source  (name confirmed in public listings / news / directory sources, Dec 2026)
  T = To Be Verified            (name taken from CarryBee ISD legacy mapping or local usage; extent unconfirmed)
  P = Pending Field Survey      (desk indication only)

Market tuple helper: m(name, kind, priority, verification_code, extra_remark)
"""

VERIFIED = "Verified – Public Source"
TO_BE_VERIFIED = "To Be Verified"
PENDING_SURVEY = "Pending Field Survey"

VER_MAP = {"V": VERIFIED, "T": TO_BE_VERIFIED, "P": PENDING_SURVEY}
VER_REMARK = {
    "V": "Public-source verified; confirm shop count & exact boundary in field survey.",
    "T": "Taken from CarryBee ISD legacy mapping / local usage; verify name & boundary in field survey.",
    "P": "Desk indication only; pending field survey.",
}


def m(name, kind, priority, ver, extra=""):
    return dict(name=name, kind=kind, priority=priority, ver=ver, extra=extra)


# ---------------------------------------------------------------------------
# DIVISION 01 — North & North-East
# ---------------------------------------------------------------------------
DIV01 = dict(
    id="DIV-01",
    name="North & North-East",
    zm="Zonal Manager 01",
    zones=[
        dict(id="ZN-01-01", name="Uttara – Diabari Corridor", hubs=[
            dict(id="HUB-01", name="Uttara", areas=[
                dict(name="Uttara Sector 1–4 (Model Town)", share=False, markets=[
                    m("Centrepoint", "Shopping mall", "High", "V", "Dhaka–Mymensingh Highway beside the airport (Sector 1 side); opened 2024 – one of the largest malls in the country."),
                    m("Rajlokkhi Complex", "Shopping complex", "High", "V", "81 Service Road, Sector 3 – major neighbourhood mall cluster."),
                    m("Kushol Centre", "Shopping complex", "Medium", "V", "Sector 3, Uttara commercial area."),
                    m("Uttara Sector 1 Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Uttara Sector 5–9 (Commercial Area)", share=False, markets=[
                    m("Mascot Plaza", "Shopping mall", "High", "V", "Sonargaon Janapath Road – Uttara commercial core."),
                    m("North Tower", "Shopping mall", "High", "V", "Sonargaon Janapath Road – adjoining Mascot Plaza."),
                    m("Zam Zam Tower", "Shopping mall", "Medium", "V"),
                    m("Polwel Carnation Shopping Centre", "Shopping complex", "Medium", "V"),
                    m("Amir Complex", "Shopping mall", "Medium", "V"),
                    m("BNS Center", "Shopping complex", "Low", "V"),
                    m("Bonggo Bazar", "Shopping complex", "Low", "V"),
                ]),
                dict(name="Ashkona", share=False, markets=[
                    m("Ashkona Boro Masjid Bazar", "Local bazar", "Medium", "T", "Legacy name 'Ashkona Boro Mosjid'."),
                    m("Ashkona Noddapara Bazar", "Local bazar", "Low", "T", "Legacy name 'Askona Noddapara Club Mor / Mosjid Road'."),
                    m("Ashkona City Complex Market", "Mixed retail strip", "Low", "T", "Legacy name 'Ashkona City Complex Road'."),
                ]),
                dict(name="Dakshinkhan", share=False, markets=[
                    m("LK Plaza Dakshinkhan", "Shopping complex", "Medium", "T"),
                    m("Dakshinkhan Bazar", "Local bazar", "Medium", "T", "Legacy name 'Dhakinkhan Bazar'."),
                    m("Dokkhinkhan Kosai Bazar", "Wholesale (meat & cattle)", "Medium", "T"),
                    m("Dakshinkhan Azompur Bazar", "Local bazar", "Low", "T", "Legacy name 'Dakkhinkhan Azompur Brac Market'."),
                ]),
                dict(name="Uttarkhan – Faidabad", share=False, markets=[
                    m("Uttarkhan Atipara Bazar", "Local bazar", "Medium", "T"),
                    m("Uttarkhan Master Para Bazar", "Local bazar", "Medium", "T"),
                    m("Uttarkhan Faidabad Mor Bazar", "Local bazar", "Medium", "T"),
                    m("Adam Ali Market (Faidabad)", "Local bazar", "Low", "T", "Legacy name 'Faidabad – Adam Ali Market'."),
                ]),
                dict(name="Kawla – Abdullahpur", share=False, markets=[
                    m("Kawla Bazar", "Local bazar", "Medium", "T"),
                    m("Kawla Hazi Camp Bazar", "Local bazar", "Low", "T"),
                    m("Abdullahpur Bazar", "Local bazar", "Medium", "T"),
                    m("APS Garments Market (Atipara)", "Wholesale market", "Low", "T", "Legacy name 'APS Garments (Ati Para)'."),
                ]),
            ]),
            dict(id="HUB-02", name="Diabari", areas=[
                dict(name="Diabari", share=False, markets=[
                    m("Diabari Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Turag – Baunia", share=True, markets=[
                    m("Turag Bazar", "Local bazar", "Medium", "T"),
                    m("Ramjan Market (Turag)", "Local bazar", "Low", "T"),
                    m("Kamar Para Bazar", "Local bazar", "Low", "T"),
                    m("Nishat Nagar Bazar", "Local bazar", "Low", "T"),
                    m("Baunia Bazar", "Local bazar", "Low", "T", "Legacy name 'Bawnia'."),
                ]),
                dict(name="Uttara Sector 10–12", share=False, markets=[
                    m("Uttara Sector 10 Bazar", "Local bazar", "Medium", "T"),
                    m("Rana Vola Market (Sector 12)", "Local bazar", "Low", "T"),
                ]),
                dict(name="Uttara Sector 13–18", share=False, markets=[
                    m("Uttara Square Shopping Mall", "Shopping mall", "High", "V", "Sector 13 – 14-storey shopping-cum-commercial complex."),
                ]),
            ]),
        ]),
        dict(id="ZN-01-02", name="Airport – Pallabi Corridor", hubs=[
            dict(id="HUB-03", name="Khilkhet", areas=[
                dict(name="Kuril – Jamuna Gate", share=False, markets=[
                    m("Jamuna Future Park", "Shopping mall", "High", "V", "Kuril – largest shopping mall in Bangladesh; anchor retail cluster."),
                    m("Kuril Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Bashundhara R/A", share=False, markets=[
                    m("Rupayan Shopping Square", "Shopping complex", "High", "V", "Bashundhara R/A."),
                    m("Rajuk Trade Center", "Shopping complex", "High", "V", "Bashundhara R/A."),
                    m("Wholesale Club", "Supermarket / wholesale club", "Medium", "V", "Bashundhara R/A."),
                    m("Bashundhara R/A Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Khilkhet – Nikunja", share=False, markets=[
                    m("Khilkhet Bazar", "Local bazar", "Medium", "T"),
                    m("Nikunja 2 Bazar", "Local bazar", "Medium", "T"),
                    m("Khilkhet Nama Para Bazar", "Local bazar", "Low", "T", "Legacy name 'Nama Para'."),
                ]),
            ]),
            dict(id="HUB-04", name="Pallabi", areas=[
                dict(name="Pallabi", share=False, markets=[
                    m("Pallabi Shopping Centre", "Shopping mall", "High", "V", "Pallabi, Mirpur."),
                    m("Pallabi Metro Plaza", "Shopping complex", "Medium", "V"),
                    m("Pallabi Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Mirpur Section 11–12 (Benaroshi Polli)", share=False, markets=[
                    m("Mirpur Benaroshi Polli", "Fashion wholesale", "High", "V", "Traditional saree market (Section 10–11, approx. 110 shops) – online saree-seller sourcing hub."),
                    m("Rongdhonu Shopping Complex", "Shopping complex", "Medium", "V", "Mirpur 11–12."),
                    m("Nishi Plaza", "Shopping complex", "Medium", "V"),
                    m("Baghdad Shopping Complex", "Shopping complex", "Medium", "V"),
                ]),
                dict(name="Mirpur DOHS (Section 13–14)", share=False, markets=[
                    m("Mirpur DOHS Shopping Complex", "Shopping complex", "Medium", "V"),
                    m("Mirpur DOHS Cultural Center", "Shopping complex", "Medium", "V"),
                ]),
                dict(name="Manikdi – Balughat – ECB", share=False, markets=[
                    m("Manikdi Bazar", "Local bazar", "Low", "T"),
                    m("Balughat Bazar", "Local bazar", "Low", "T"),
                    m("Matikata Bazar (ECB)", "Local bazar", "Low", "T", "Legacy name 'ECB – Matikata'."),
                    m("Barontek Bazar", "Local bazar", "Low", "T", "Legacy name 'Manikdi – Barontek'."),
                    m("Vashantek Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Rupnagar", share=False, markets=[
                    m("Rupnagar Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
        ]),
    ],
)

# ---------------------------------------------------------------------------
# DIVISION 02 — Central & East
# ---------------------------------------------------------------------------
DIV02 = dict(
    id="DIV-02",
    name="Central & East",
    zm="Zonal Manager 02",
    zones=[
        dict(id="ZN-02-01", name="Mohakhali – Tejgaon", hubs=[
            dict(id="HUB-05", name="Mohakhali", areas=[
                dict(name="Mohakhali – Mohakhali DOHS", share=False, markets=[
                    m("SKS Shopping Mall", "Shopping mall", "High", "V", "SKS Tower, Mohakhali."),
                    m("Police Plaza Concord Shopping Mall", "Shopping mall", "High", "V", "Gulshan Avenue / Hatirjheel edge – Mohakhali gateway."),
                    m("Colombia Super Market", "Supermarket cluster", "Medium", "V", "Mohakhali commercial area."),
                    m("Mohakhali Kachabazar", "Kitchen / retail bazar", "Medium", "T"),
                    m("Arjatpara Market", "Local bazar", "Low", "T", "Cited in city market reporting, May 2026."),
                    m("Mohakhali DOHS Market", "Local bazar", "Low", "T"),
                ]),
                dict(name="Tejgaon – Tejkunipara – Nakhalpara", share=False, markets=[
                    m("Tejgaon Truck Stand Market", "Wholesale + retail cluster", "High", "T", "Major inter-city truck-stand wholesale cluster."),
                    m("Tejgaon Industrial Area Market", "Local bazar", "Medium", "T"),
                    m("Nakhalpara Bazar", "Local bazar", "Medium", "T"),
                    m("West Nakhalpara Bazar", "Local bazar", "Low", "T"),
                    m("Tejkunipara Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Gulshan 1 & 2", share=False, markets=[
                    m("Gulshan Shopping Centre", "Shopping complex", "Medium", "V", "Gulshan 1."),
                    m("Pink City Shopping Mall", "Shopping mall", "Medium", "V", "Gulshan Avenue, Gulshan 2."),
                    m("Rob Super Market", "Supermarket cluster", "Medium", "V", "Gulshan."),
                    m("Gulshan 1 DCC Market", "Kitchen / retail bazar", "Medium", "T", "Listed in DCC/DNCC market lists."),
                    m("Gulshan 2 DCC Market", "Kitchen / retail bazar", "Medium", "T", "Listed in DCC/DNCC market lists."),
                ]),
                dict(name="Banani – Banani DOHS", share=False, markets=[
                    m("Banani Super Market", "Kitchen / retail bazar", "Medium", "T"),
                    m("Anannya Shopping Complex", "Shopping complex", "Low", "T"),
                    m("Hakim Shopping Complex", "Shopping complex", "Low", "T"),
                    m("Banani DOHS Market", "Local bazar", "Low", "T"),
                ]),
                dict(name="Begunbari", share=True, markets=[
                    m("Begunbari Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
        ]),
        dict(id="ZN-02-02", name="Nadda – Badda", hubs=[
            dict(id="HUB-06", name="Nadda", areas=[
                dict(name="Baridhara DOHS – Baridhara", share=False, markets=[
                    m("CSD Baridhara Super Shop", "Supermarket cluster", "Medium", "V", "CSD outlet, Baridhara DOHS."),
                    m("Baridhara DOHS Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Nadda – Solmaid", share=True, markets=[
                    m("Nadda Bazar", "Local bazar", "Medium", "T"),
                    m("Solmaid Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Notun Bazar – Vatara", share=False, markets=[
                    m("Notun Bazar (Vatara)", "Local bazar", "Medium", "T"),
                    m("Vatara Mor Market", "Mixed retail strip", "Low", "T"),
                    m("Joar Sahara Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Beraid – Merul", share=False, markets=[
                    m("Beraid Bazar", "Local bazar", "Low", "T"),
                    m("Merul Bazar", "Local bazar", "Medium", "T"),
                ]),
            ]),
            dict(id="HUB-07", name="Badda", areas=[
                dict(name="Badda – Uttar & Middle Badda", share=False, markets=[
                    m("Badda General Market", "Kitchen / retail bazar", "High", "T", "Principal Badda kitchen market."),
                    m("Badda Hossain Market", "Local bazar", "Medium", "T"),
                    m("Bawlia Para Bazar", "Local bazar", "Low", "T"),
                    m("Gulshan–Badda Link Road Market", "Mixed retail strip", "Low", "T"),
                ]),
                dict(name="South Badda – Merul Badda", share=False, markets=[
                    m("South Badda Bazar", "Local bazar", "Medium", "T"),
                    m("East Merul Badda Bazar", "Local bazar", "Low", "T"),
                    m("Jahurul Haque City Market", "Local bazar", "Low", "T"),
                ]),
                dict(name="Shahjadpur", share=False, markets=[
                    m("Confidence Shopping Mall", "Shopping mall", "Medium", "T"),
                    m("Shahjadpur Bazar", "Local bazar", "Medium", "T"),
                    m("Shahjadpur Bus Stand Market", "Mixed retail strip", "Low", "T"),
                ]),
                dict(name="Aftab Nagar", share=False, markets=[
                    m("Aftab Nagar Bazar", "Local bazar", "Medium", "T"),
                    m("Ananda Nagar Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
        ]),
    ],
)

# ---------------------------------------------------------------------------
# DIVISION 03 — West & Central-West
# ---------------------------------------------------------------------------
DIV03 = dict(
    id="DIV-03",
    name="West & Central-West",
    zm="Zonal Manager 03",
    zones=[
        dict(id="ZN-03-01", name="Mohammadpur – 60 Feet", hubs=[
            dict(id="HUB-08", name="Mohammadpur", areas=[
                dict(name="Mohammadpur (Ring Road – Town Hall)", share=False, markets=[
                    m("Tokyo Square", "Shopping mall", "High", "V", "Ring Road, Mohammadpur – principal mall."),
                    m("Krishi Market (Mohammadpur)", "Wholesale + retail cluster", "High", "V", "Wholesale + retail fresh-produce market."),
                    m("Mohammadpur Town Hall Market", "Kitchen / retail bazar", "Medium", "T", "Mohammadpur Town Hall market complex."),
                    m("Shahabuddin Plaza", "Shopping complex", "Medium", "V"),
                    m("Ring Tower", "Shopping complex", "Low", "V"),
                ]),
                dict(name="Mohammadpur (Sat Masjid Road – Housing)", share=False, markets=[
                    m("Sat Masjid Super Market", "Supermarket cluster", "Medium", "V"),
                    m("Allah Karim Jame Masjid Super Market", "Supermarket cluster", "Medium", "V"),
                    m("Probal Tower", "Shopping complex", "Low", "V"),
                ]),
                dict(name="Shyamoli – Adabor", share=False, markets=[
                    m("Shyamoli Square", "Shopping mall", "High", "V", "Mirpur Road, Shyamoli."),
                    m("Shyamoli Hall Market", "Kitchen / retail bazar", "Medium", "T"),
                    m("Adabor Bazar", "Local bazar", "Medium", "T"),
                    m("Online Seller Hub – Adabor / Shyamoli", "Online-seller hub", "Medium", "T", "Online-seller (Daraz / vendor) pickup & packing cluster – confirm exact hub location."),
                ]),
                dict(name="Lalmatia", share=True, markets=[
                    m("Lalmatia Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
            dict(id="HUB-09", name="60 Feet", areas=[
                dict(name="Mirpur 1 & 2 (Mirpur Road – 60 Feet Road)", share=False, markets=[
                    m("Hazrat Shah Ali Shopping Complex", "Shopping complex", "High", "V", "Mirpur 1."),
                    m("Mirpur Stadium Market", "Kitchen / retail bazar", "Medium", "V", "Beside Sher-e-Bangla National Cricket Stadium."),
                    m("Mirpur 1 Bazar", "Local bazar", "Medium", "T"),
                    m("Mirpur 60 Feet Road Market", "Mixed retail strip", "Medium", "T", "Linear retail strip along Mirpur 60 Feet Road."),
                    m("Mirpur 2 Borobagh Market", "Local bazar", "Low", "T", "Legacy name 'Mirpur 2 – Borobagh'."),
                ]),
                dict(name="Mirpur 10", share=True, markets=[
                    m("Mirpur 10 Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Kazipara – Shewrapara", share=False, markets=[
                    m("Kazipara Bazar", "Local bazar", "Medium", "T"),
                    m("Shewrapara Bazar", "Local bazar", "Medium", "T"),
                    m("Mirpur Govt Housing Estate Market", "Local bazar", "Low", "T"),
                    m("Mirpur Taltola Market", "Local bazar", "Low", "T", "Legacy name 'Mirpur Taltola'."),
                ]),
                dict(name="Agargaon – Taltola – Sher-e-Bangla Nagar", share=False, markets=[
                    m("Agargaon Bazar", "Local bazar", "Medium", "T"),
                    m("Sher-e-Bangla Nagar Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Darussalam – Ibrahimpur – Kafrul", share=True, markets=[
                    m("Ibrahimpur Bazar", "Local bazar", "Medium", "T"),
                    m("Darussalam Bazar", "Local bazar", "Medium", "T"),
                    m("Kafrul Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Kallyanpur – Gabtoli", share=False, markets=[
                    m("Kallyanpur Bazar", "Local bazar", "Medium", "T"),
                    m("Gabtoli Bus Terminal Market", "Wholesale + retail cluster", "Medium", "T", "Inter-city bus terminal & wholesale market cluster."),
                ]),
                dict(name="Monipur – Paikpara – Pirerbagh – Lalkuthi", share=False, markets=[
                    m("Monipur Bazar", "Local bazar", "Low", "T"),
                    m("Paikpara Bazar", "Local bazar", "Medium", "T"),
                    m("Pirerbagh Bazar", "Local bazar", "Low", "T"),
                    m("Lalkuthi Bazar", "Local bazar", "Low", "T"),
                    m("Golartek Bazar", "Local bazar", "Low", "T", "Legacy name 'Lalkuthi – Golartek'."),
                ]),
            ]),
        ]),
        dict(id="ZN-03-02", name="Kolabagan – Lalbagh", hubs=[
            dict(id="HUB-10", name="Kolabagan", areas=[
                dict(name="Dhanmondi (Road 1–15) – Jigatola", share=False, markets=[
                    m("Shimanto Square", "Shopping mall", "High", "V", "Road 2, Dhanmondi (former Rifles Square)."),
                    m("Shimanto Shambhar", "Shopping mall", "High", "V", "Dhanmondi 2."),
                    m("Metro Shopping Mall", "Shopping complex", "Medium", "V", "12/A Mirpur Road, Dhanmondi."),
                    m("Eastern Mollika Shopping Complex", "Shopping complex", "Medium", "V", "Dhanmondi."),
                    m("Globe Shopping Center", "Shopping complex", "Low", "V", "Dhanmondi."),
                ]),
                dict(name="Dhanmondi (Road 16–32) – Sat Masjid Road", share=False, markets=[
                    m("Rapa Plaza", "Shopping complex", "Medium", "V", "Road 16 (old 27), Dhanmondi."),
                    m("Anam Rangs Plaza", "Shopping complex", "Medium", "T", "Dhanmondi."),
                    m("ARA Shopping Centre", "Shopping complex", "Low", "T", "Dhanmondi (Road 27/32) neighbourhood market."),
                    m("Chandrima Market", "Local bazar", "Low", "T", "Dhanmondi neighbourhood market."),
                ]),
                dict(name="New Market – Gausia", share=False, markets=[
                    m("Dhaka New Market", "Wholesale + retail cluster", "High", "V", "Mirpur Road (Azimpur side) – one of the oldest & largest retail clusters."),
                    m("Gausia Market", "Wholesale + retail cluster", "High", "V", "New Market area – wholesale fashion / three-piece cluster."),
                    m("Chandni Chawk Shopping Complex", "Shopping complex", "Medium", "V", "Adjacent to New Market."),
                    m("Noorjahan Super Market", "Wholesale + retail cluster", "Medium", "V", "Mirpur Road, College New Market."),
                    m("New Super Market", "Wholesale + retail cluster", "Medium", "T", "New Market area."),
                    m("Priangon Shopping Center", "Shopping complex", "Medium", "V", "New Market area."),
                ]),
                dict(name="Elephant Road – New Elephant Road", share=False, markets=[
                    m("ECS Computer City (Multiplan)", "Electronics & IT cluster", "High", "V", "69–71 Elephant Road – IT/electronics wholesale & retail."),
                    m("Eastern Plaza Shopping Complex", "Shopping complex", "High", "V", "Hatirpool."),
                    m("Motalib Plaza Shopping Complex", "Shopping complex", "Medium", "V", "Paribagh."),
                    m("Suvastu Aroma Center", "Shopping complex", "Low", "V", "New Elephant Road."),
                    m("Noor Mansion Shopping Center", "Shopping complex", "Low", "V", "New Elephant Road."),
                ]),
                dict(name="Kawran Bazar – Farmgate – Kathalbagan", share=False, markets=[
                    m("Kawran Bazar Wholesale & Kitchen Market", "Wholesale + retail cluster", "High", "V", "Largest wholesale fresh-produce market in Dhaka; night wholesale."),
                    m("Kawran Bazar DIT Market", "Electronics & IT cluster", "High", "T", "Electronics / IT shops at Karwan Bazar."),
                    m("Farmgate Bazar", "Local bazar", "Medium", "T"),
                    m("Kathalbagan Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Kalabagan – Shukrabad – Panthapath", share=True, markets=[
                    m("Bashundhara City Shopping Mall", "Shopping mall", "High", "V", "Panthapath – major mall (electronics, fashion, food court); online-reseller sourcing cluster."),
                    m("Kalabagan Super Market", "Local bazar", "Low", "T"),
                    m("Shukrabad Bazar", "Local bazar", "Medium", "T"),
                    m("Green Road Bazar", "Local bazar", "Low", "T", "Green Road commercial strip."),
                ]),
            ]),
            dict(id="HUB-11", name="Lalbagh", areas=[
                dict(name="Chawkbazar – Islampur", share=False, markets=[
                    m("Chawk Bazar (Wholesale)", "Wholesale + retail cluster", "High", "V", "3,000+ shops – cosmetics, plastics, toys & garments wholesale."),
                    m("Islampur Cloth Market", "Fashion wholesale", "High", "V", "1,200+ wholesale shops; largest cloth market; boutique / online sourcing hub."),
                    m("Chalkbazar Plastic & Raw Material Market", "Plastic raw-material cluster", "High", "V", "Plastic raw-material cluster (Lalbagh–Kamrangirchar–Chalkbazar)."),
                    m("Babubazar Market", "Wholesale + retail cluster", "Medium", "T"),
                    m("Shahi Masjid New Market (Chawkbazar)", "Retail cluster", "Low", "T"),
                ]),
                dict(name="Lalbagh – Posta – Islambagh", share=False, markets=[
                    m("Islambagh Plastic & Recycling Cluster", "Plastic raw-material cluster", "High", "V", "323 recycling units – over half of Old Dhaka's plastic cluster."),
                    m("Lalbagh Bazar", "Local bazar", "Medium", "T"),
                    m("Posta Bazar", "Wholesale + retail cluster", "Medium", "T"),
                    m("Naya Bazar", "Wholesale + retail cluster", "Medium", "T"),
                ]),
                dict(name="Bangshal – Armanitola", share=False, markets=[
                    m("Nawabpur Road Electrical & Electronics Market", "Electronics & IT cluster", "High", "V", "Traditional electrical, electronics & hardware wholesale strip."),
                    m("Bangshal Bazar", "Local bazar", "Medium", "T"),
                    m("Armanitola Bazar", "Local bazar", "Low", "T"),
                    m("Siddique Bazar", "Wholesale + retail cluster", "Medium", "T"),
                ]),
                dict(name="Kotwali – Bakshi Bazar – Nazira Bazar", share=True, markets=[
                    m("Bakshi Bazar", "Wholesale + retail cluster", "Medium", "T"),
                    m("Kotwali Bazar", "Local bazar", "Low", "T"),
                    m("Nazira Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Hazaribagh – Jhauchor", share=False, markets=[
                    m("Hazaribagh Bazar", "Local bazar", "Medium", "T"),
                    m("Jhauchor Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Dhaka University – BUET – Nilkhet – Palashi (University Belt)", share=False, markets=[
                    m("Nilkhet Book Market (Babupara)", "Books & education market", "High", "V", "Textbook & academic book wholesale/retail cluster; online book-seller sourcing hub."),
                ]),
                dict(name="Azimpur", share=True, markets=[
                    m("Azimpur Bazar", "Local bazar", "Medium", "T"),
                ]),
            ]),
        ]),
        dict(id="ZN-03-03", name="Kamrangirchar", hubs=[
            dict(id="HUB-12", name="Kamrangirchar", areas=[
                dict(name="Kamrangirchar – Sultanganj", share=False, markets=[
                    m("Kamrangirchar Bazar", "Local bazar", "Medium", "T"),
                    m("Sultanganj Bazar", "Local bazar", "Medium", "T"),
                    m("Section Bridge Weekly Haat", "Weekly haat", "Low", "V", "Weekly haat – Tuesday; 300+ stalls (The Business Standard)."),
                    m("Rony Market", "Local bazar", "Low", "T", "Local market (Kamrangirchar Thana list)."),
                ]),
                dict(name="Madbor Bazar – Rasulpur – Jawla Hati", share=True, markets=[
                    m("Madbor Bazar", "Local bazar", "Medium", "V", "Sultanganj (Kamrangirchar), Ward 55 – OpenStreetMap marketplace."),
                    m("Rasulpur Bazar", "Local bazar", "Low", "T"),
                    m("Jawla Hati Bazar", "Local bazar", "Low", "T"),
                    m("Munshi Hati Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
        ]),
    ],
)

# ---------------------------------------------------------------------------
# DIVISION 04 — South & South-East
# ---------------------------------------------------------------------------
DIV04 = dict(
    id="DIV-04",
    name="South & South-East",
    zm="Zonal Manager 04",
    zones=[
        dict(id="ZN-04-01", name="Jatrabari – Demra", hubs=[
            dict(id="HUB-13", name="Jatrabari", areas=[
                dict(name="Jatrabari – Bibir Bagicha", share=False, markets=[
                    m("Jatrabari Wholesale Kitchen Market", "Wholesale + retail cluster", "High", "V", "4-storey DCC market relocating Karwan Bazar wholesalers; 895 shops."),
                    m("Jatrabari Arat (Wholesale)", "Wholesale + retail cluster", "High", "T", "Wholesale arat cluster around the kitchen market."),
                    m("Bibir Bagicha Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Dholpur – Kamalapur", share=False, markets=[
                    m("Kamalapur Stadium Market", "Retail cluster", "Medium", "V", "Listed in Dhaka weekly-off day market listings."),
                    m("Dholpur Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Mugda – Manik Nagar", share=True, markets=[
                    m("Mugda Bazar", "Local bazar", "Medium", "T"),
                    m("Manik Nagar Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Motijheel – Dilkusha (CBD)", share=False, markets=[
                    m("Motijheel Hawkers Market", "Retail / hawker market", "Medium", "T", "Hawker market in the Motijheel commercial business district."),
                ]),
                dict(name="Paltan – Gulistan", share=False, markets=[
                    m("Baitul Mukarram Shopping Complex", "Shopping complex", "High", "V", "GPO Road / Gulistan – large multi-floor retail complex."),
                    m("Gulistan Shopping Complex", "Shopping complex", "Medium", "V"),
                    m("Gulistan Underground Market", "Retail cluster", "Medium", "V"),
                    m("Pir Yamini Market", "Retail cluster", "Medium", "V"),
                    m("Paltan Super Market", "Retail cluster", "Low", "T", "Paltan commercial area market."),
                    m("Gulistan Hawkers Market", "Retail / hawker market", "Medium", "T", "Gulistan hawker cluster."),
                ]),
                dict(name="Wari", share=False, markets=[
                    m("Rose Valley Shopping Mall", "Shopping mall", "Medium", "V", "Rankin Street, Wari."),
                    m("Greatwall Shopping Centre", "Shopping complex", "Medium", "V", "Chittaranjan Avenue, Wari."),
                    m("Rajdhani Super Market", "Retail cluster", "Medium", "V", "Wari."),
                    m("Wari Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Narinda – Gopibagh", share=True, markets=[
                    m("Narinda Bazar", "Local bazar", "Medium", "T"),
                    m("Gopibagh Bazar", "Local bazar", "Medium", "T"),
                ]),
            ]),
            dict(id="HUB-14", name="Demra", areas=[
                dict(name="Demra – Dogair", share=False, markets=[
                    m("Demra Bazar", "Local bazar", "Medium", "T"),
                    m("Dogair Bazar", "Local bazar", "Low", "T", "Hub address locality (Dogair, Demra)."),
                ]),
                dict(name="Konapara – Matuail", share=False, markets=[
                    m("Konapara Bazar", "Local bazar", "Medium", "T"),
                    m("Matuail Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Sheikhdi – West Jatrabari", share=True, markets=[
                    m("Sheikhdi Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Shanir Akhra – Sarulia", share=False, markets=[
                    m("Shanir Akhra Bazar", "Local bazar", "Medium", "T"),
                    m("Sarulia Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
        ]),
        dict(id="ZN-04-02", name="Khilgaon – Bashabo – Dhonia", hubs=[
            dict(id="HUB-15", name="Khilgaon", areas=[
                dict(name="Khilgaon – Taltola", share=False, markets=[
                    m("Khilgaon Bazar", "Local bazar", "Medium", "T"),
                    m("Khilgaon Taltola City Corporation Market", "Retail cluster", "Medium", "V", "Khilgaon Taltola market complex (weekly-off day market listings)."),
                ]),
                dict(name="Goran – Meradia", share=True, markets=[
                    m("Goran Bazar", "Local bazar", "Medium", "T"),
                    m("Meradia Bazar", "Local bazar", "Medium", "V"),
                    m("Meradia Haat (Weekly)", "Weekly haat", "Low", "V", "Wednesday haat (The Business Standard)."),
                ]),
                dict(name="Banasree – South Banasree", share=False, markets=[
                    m("Configure Bepari Shopping Complex", "Shopping complex", "Medium", "V", "Banasree."),
                    m("Molla Tower Shopping Complex", "Shopping complex", "Medium", "V", "Banasree."),
                    m("Banasree Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Rampura – DIT Road", share=False, markets=[
                    m("Rampura Bazar", "Local bazar", "Medium", "T"),
                    m("Rampura Super Market", "Retail cluster", "Low", "T", "Rampura area market."),
                    m("Al-Amin Super Market", "Retail cluster", "Low", "T", "Rampura / DIT Road side market."),
                ]),
                dict(name="Malibagh – Shonalibagh – Modhubag", share=False, markets=[
                    m("Mouchak Market", "Shopping complex", "High", "V", "West Malibagh – major fashion & household retail complex."),
                    m("Malibagh Super Market", "Retail cluster", "Medium", "T"),
                    m("Shonalibagh Market", "Local bazar", "Low", "T"),
                    m("Modhubag Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Moghbazar – Boro Moghbazar", share=False, markets=[
                    m("Ayesha Shopping Complex", "Shopping complex", "Medium", "V", "Moghbazar."),
                    m("Twin Tower Concord Shopping Complex", "Shopping complex", "Medium", "V"),
                    m("Fortune Shopping Mall", "Shopping mall", "Medium", "V"),
                    m("Moghbazar Bazar", "Local bazar", "Medium", "T"),
                    m("Gulbagh Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Shantinagar – Bailey Road – Shegunbagicha", share=False, markets=[
                    m("Aziz Super Market", "Shopping complex", "High", "V", "Shahbagh / Bailey Road cultural & retail market."),
                    m("Eastern Plus Shopping Complex", "Shopping complex", "Medium", "V", "Shantinagar."),
                    m("Shantinagar Bazar", "Local bazar", "Medium", "T"),
                    m("Shegunbagicha Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
            dict(id="HUB-16", name="Dhonia", areas=[
                dict(name="Sadarghat", share=False, markets=[
                    m("Sadarghat Wholesale Market", "Wholesale + retail cluster", "High", "T", "Wholesale trading hub around Sadarghat launch terminal."),
                    m("Shyambazar Wholesale Market", "Wholesale + retail cluster", "High", "V", "Approx. 375 shops; open 7 days (The Daily Star)."),
                ]),
                dict(name="Sutrapur – Lakshmibazar – Gandaria", share=False, markets=[
                    m("Kaptan Bazar Textile Wholesale Market", "Fashion wholesale", "High", "V", "Major textile/fabric wholesale market – online-seller sourcing cluster."),
                    m("Sutrapur Bazar", "Local bazar", "Medium", "T"),
                    m("Lakshmibazar Bazar", "Local bazar", "Medium", "T"),
                    m("Gandaria Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Dholaipar – Jurain", share=True, markets=[
                    m("Dholaipar Bazar", "Local bazar", "Medium", "T"),
                    m("Jurain Bazar", "Local bazar", "Medium", "T"),
                ]),
                dict(name="Dhonia – Shampur – Rayerbag – Kutubkhali", share=False, markets=[
                    m("Dhonia Bazar", "Local bazar", "Medium", "T"),
                    m("Dholaikhal Hardware & Pipe Market", "Wholesale market", "Medium", "V", "Hardware, sanitary & pipe wholesale cluster (Dholaikhal)."),
                    m("Dania Tejarat Super Market", "Retail cluster", "Low", "T", "Dhonia (Dania) area market."),
                    m("Rayerbagh Bazar", "Local bazar", "Low", "T"),
                    m("Shampur Bazar", "Local bazar", "Low", "T"),
                    m("Saddam Market", "Local bazar", "Low", "T"),
                    m("Kutubkhali Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Mirhazirbag – Fulbaria", share=False, markets=[
                    m("Bangabazar Wholesale Market", "Fashion wholesale", "High", "V", "Largest readymade-garment wholesale cluster; rebuilt after the 2023 fire."),
                    m("Mirhazirbag Bazar", "Local bazar", "Low", "T"),
                    m("Fulbaria Market", "Local bazar", "Low", "T"),
                ]),
            ]),
            dict(id="HUB-17", name="Bashabo", areas=[
                dict(name="Bashabo (North & Middle)", share=False, markets=[
                    m("Bashabo Market", "Local bazar", "Medium", "V", "Listed in Basabo (1214) business directory."),
                ]),
                dict(name="Bashabo (South & East)", share=False, markets=[
                    m("South Bashabo Bazar", "Local bazar", "Medium", "T"),
                    m("East Bashabo Bazar", "Local bazar", "Low", "T"),
                ]),
                dict(name="Madartek", share=True, markets=[
                    m("Madartek Bazar", "Local bazar", "Medium", "V", "Basabo–Madartek Road; listed in Basabo (1214) business directory."),
                ]),
                dict(name="Nandipara", share=False, markets=[
                    m("Nandipara Bazar", "Local bazar", "Medium", "V", "Listed in Basabo (1214) business directory."),
                    m("Shekher Jayga Bazar", "Local bazar", "Low", "V", "Listed in Basabo (1214) business directory."),
                ]),
                dict(name="Sabujbagh – Khilgaon Bagicha", share=True, markets=[
                    m("Sabujbagh Bazar", "Local bazar", "Low", "T"),
                    m("Khilgaon Bagicha Bazar", "Local bazar", "Low", "T"),
                ]),
            ]),
        ]),
    ],
)

DIVISIONS = [DIV01, DIV02, DIV03, DIV04]

# ---------------------------------------------------------------------------
# Normalisation (authoritative order)
#  * Division 04 hubs follow the mandated sequence:
#    Jatrabari, Khilgaon, Dhonia, Demra, Bashabo
#  * Hub IDs are re-sequenced HUB-01 … HUB-17 in division order
# ---------------------------------------------------------------------------
def _normalise():
    hubs = {}
    for z in DIV04["zones"]:
        for h in z["hubs"]:
            hubs[h["name"]] = h
    DIV04["zones"] = [
        dict(id="ZN-04-01", name="Jatrabari – Khilgaon",
             hubs=[hubs["Jatrabari"], hubs["Khilgaon"]]),
        dict(id="ZN-04-02", name="Dhonia – Demra – Bashabo",
             hubs=[hubs["Dhonia"], hubs["Demra"], hubs["Bashabo"]]),
    ]
    n = 0
    for d in DIVISIONS:
        for z in d["zones"]:
            for h in z["hubs"]:
                n += 1
                h["id"] = f"HUB-{n:02d}"

_normalise()

# ---------------------------------------------------------------------------
# Reference lists (drop-down sources + KPI references)
# ---------------------------------------------------------------------------
PRIORITIES = ["High", "Medium", "Low"]
MARKET_STATUSES = [
    "Not Surveyed",
    "Survey Planned",
    "Survey In Progress",
    "Surveyed – Active",
    "Surveyed – Partially Active",
    "Surveyed – Inactive",
    "Surveyed – Dormant",
]
VERIFICATION_STATUSES = [VERIFIED, TO_BE_VERIFIED, PENDING_SURVEY]
COMPETITOR_LEVELS = ["High", "Medium", "Low", "Not Assessed"]

METHOD_SOURCES = [
    "1) CarryBee Express ISD mapping file 'Channel Development Mapping For ISD' – existing hub, zone & area reference (read Dec 2026).",
    "2) Public market directories (BDPlaces, postal-code / business directories) – checked Oct–Dec 2026.",
    "3) Dhaka city-corporation & weekly-off day market listings (alormela.org, truebangla.com, bdtradeinfo.com).",
    "4) The Daily Star, Prothom Alo, The Business Standard, BSS, Daily Sun – market reports 2022–2026.",
    "5) OpenStreetMap / Mapcarta – Madbor Bazar, Mirpur Stadium Market, Mirpur DOHS, Senpara Parbata.",
]


# ---------------------------------------------------------------------------
# TRACKER VIEW (sheet v2 format)
#   Region | Zone | Market | Category | Map Link | Status | % | Chart
# ---------------------------------------------------------------------------
CATEGORY_MAP = {
    "Shopping mall": "Shopping Mall",
    "Shopping complex": "Shopping Complex",
    "Wholesale + retail cluster": "Wholesale Market",
    "Wholesale market": "Wholesale Market",
    "Fashion wholesale": "Wholesale Market",
    "Wholesale (meat & cattle)": "Wholesale Market",
    "Plastic raw-material cluster": "Wholesale Market",
    "Electronics & IT cluster": "Wholesale Market",
    "Books & education market": "Speciality Market",
    "Online-seller hub": "Speciality Market",
    "Retail cluster": "Retail & Supermarket",
    "Supermarket cluster": "Retail & Supermarket",
    "Supermarket / wholesale club": "Retail & Supermarket",
    "Mixed retail strip": "Retail & Supermarket",
    "Retail / hawker market": "Retail & Supermarket",
    "Kitchen / retail bazar": "Kitchen Market",
    "Local bazar": "Local Bazar",
    "Weekly haat": "Weekly Haat",
}
CATEGORY_ORDER = ["Local Bazar", "Shopping Complex", "Wholesale Market", "Retail & Supermarket",
                  "Shopping Mall", "Kitchen Market", "Weekly Haat", "Speciality Market"]
MAPPING_STATUSES = ["Not Started", "In Progress", "Completed"]
