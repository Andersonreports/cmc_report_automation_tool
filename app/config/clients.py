"""Hospital / clinic dropdown choices shared by the web and desktop UIs."""

from app.core.names import hospital_case

# Clients with more than 20 samples in Reference/Client_Names_01-12-2026.xlsx.
CLIENTS_OVER_20 = [
    'CMC Vellore',
    'CMCHIS',
    'EGMORE CHILDREN HOSPITAL',
    'Hegde Healthcare',
    'ICH EGMORE - CHENNAI',
    'Dr. Sudha Rathna Prabhu',
    'A4 Fertility Centre',
    'BANGALORE - PROCESSING LAB - KARNATAKA',
    'CMC',
    'Aikya Fertility',
    'KIMS HOSPITAL - KURNOOL',
    'KASTURBA HOSPITAL - MANIPAL',
    'ANDERSON DIAGNOSTICS BANGALORE',
    'DR. D PANKAR BANERJI – JABALPUR',
    'Meitra Hospital',
    'Ankura / 9M Fertility',
    'HUBLI - PROCESSING LAB - KARNATAKA',
    'MUMBAI - CC - MAHARASHTRA',
    'ADSL',
    'LAVANYA FERTILITY AND WOMEN HEALTH CENTRE - TIRUPATHI',
    'CMC - HAEMOTOLOGY',
    'ESIC - EMPLOYEES STATE INSURANCE CORPORATION',
    'PRASHANTH HOSPITAL & RESEARCH CENTRE - CHETPET',
    'Doppler Scan Madurai',
    'Guru Scan Centre',
    'CMC- NEPHROLOGY',
    'NATIONAL INSTITUTE OF MENTAL HEALTH & NEURO SCIENCES (NIMHANS) - BANGALORE',
    'GERDI GUTPERLE AGASTHIYARMUNI CHILD CARE CENTRE (GGAMCCC) - NAGERCOIL',
    'AROKYA WOMENS CENTER - SALEM',
    'ANDERSON DELHI NCR - CC - DELHI',
    'SABINE HOSPITAL & RESEARCH CENTRE PRIVATE LTD - KERALA',
]

# Shown as the report prints them: FULL CAPS names with each word capitalised.
HOSPITAL_CHOICES = [hospital_case(h) for h in [
    "Christian Medical College - Molecular Endocrinology",
    "Christian Medical College - Nephrology",
    "Rajiv Gandhi Government General Hospital, MMC - Chennai",
] + CLIENTS_OVER_20]

CLINICIAN_CHOICES = [
    "Dr. Aaron Chapla",
    "Dr. Suceena Alexander, MD., DM., FRCP(Lon), FASN, PhD.",
    "Dr. N. Sheik Sulthan Alavudeen MD., DM.,",
    "Dr. M.S. Kalpana, MD., DCH.,",
    "Dr. N. Ananthi Nagajothi, DCH., DNB (Paed)",
    "Dr. S. Shiny, M.D (Paediatrics)",
]
