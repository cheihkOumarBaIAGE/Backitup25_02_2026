import streamlit as st
import pandas as pd
from pathlib import Path
from datetime import datetime
from io import BytesIO
import zipfile
import csv

# -----------------------
# Page configuration
# -----------------------
st.set_page_config(page_title="Minatholy - ISM Manager", layout="wide", initial_sidebar_state="expanded")

SCHOOLS = ["INGENIEUR", "GRADUATE", "MANAGEMENT", "DROIT", "MADIBA"]
DATA_DIR = Path("data")

# -----------------------
# Default School Mappings
# -----------------------
SCHOOL_MAPPINGS = {
    "DROIT": {
        "L1-JURISTED'ENTREPRISE": "lda1c-2026-2027@ism.edu.sn",
        "L1-ADM.PUBLIQUE": "lda1c-2026-2027@ism.edu.sn",
        "L1DroitPrivéFondamental": "lda1c-2026-2027@ism.edu.sn",
        "LDA1-A": "lda1a-2026-2027@ism.edu.sn",
        "LDA1-BILINGUE": "lda1bilingue-2026-2027@ism.edu.sn",
        "LDA1-B": "lda1b-2026-2027@ism.edu.sn",
        "LDA1-C": "lda1c-2026-2027@ism.edu.sn",
        "LDA1-D": "lda1d-2026-2027@ism.edu.sn",
        "LDA1-E": "lda1e-2026-2027@ism.edu.sn",
        "LDA1-2R": "lda1-2r-2026-2027@ism.edu.sn",
        "L2-DROITPRIVÉFONDAMENTAL": "l2droitprive-fondamental-2627@ism.edu.sn",
        "L2ALBI-DROITGESTION": "l2albi-droitgestion-2627@ism.edu.sn",
        "L2-JURISTED'ENTREPRISE": "l2juriste-dentreprise-2627@ism.edu.sn",
        "LDA2-A": "lda2a-2026-2027@ism.edu.sn",
        "LDA2-B": "lda2b-2026-2027@ism.edu.sn",
        "LDA2-C": "lda2c-2026-2027@ism.edu.sn",
        "LDA2-D": "lda2d-2026-2027@ism.edu.sn",
        "LDA3-A": "lda3a-2026-2027@ism.edu.sn",
        "LDA3-B": "lda3b-2026-2027@ism.edu.sn",
        "LDA3-C": "lda3c-2026-2027@ism.edu.sn",
        "LDA3-D": "lda3d-2026-2027@ism.edu.sn",
        "LDA3-COURSDUSOIR": "lda3coursdusoir-2026-2027@ism.edu.sn",
        "LICENCE3ALBIEXTERNE": "lda3ae-2026-2027@ism.edu.sn",
        "MBA1-ESGJURISTED'ENTREPRISE": "mba1jusristedentreprise-2627@ism.edu.sn",
        "M1-JURISTED'AFFAIRES,ASSURANCE&COMPLIANCE": "mba1jaac-2627@ism.edu.sn",
        "MASTER1-PASSATIONDESMARCHÉS": "mba1passationdesmarches-2627@ism.edu.sn",
        "MASTER1-PASSATIONDESMARCHÉSSOIR": "mba1passationdesmarchessoir-2627@ism.edu.sn",
        "MASTER1-DROITDESAFFAIRES": "mba1droitdesaffaires-2627@ism.edu.sn",
        "MASTER1-DROITDESAFFAIRESSOIR": "mba1droitdesaffairessoir-2627@ism.edu.sn",
        "MASTER1DROITDESAFFAIRESETBUSINESSPARTNERDEELIJE": "mba1droitdesaffaires.business-2627@ism.edu.sn",
        "MBA1-DROITINTERNATIONALDESAFFAIRES": "mba1dia-2627@ism.edu.sn",
        "MASTER1-FISCALITÉ": "mba1fiscalite-2627@ism.edu.sn",
        "MASTER1-FISCALITESOIR": "mba1fiscalitesoir-2627@ism.edu.sn",
        "MASTER1-FISCALITECOURSDUSOIR": "mba1fiscalitesoir-2627@ism.edu.sn",
        "MBA1-DGEM": "mba1dgem-2627@ism.edu.sn",
        "MBA1-DROITDEL'ENTREPRISE": "mba1delentreprise-2627@ism.edu.sn",
        "MBA1-DROITMARITIMEETACTIVITÉSPORTUAIRES": "mba1droitmaritime.activiteportuaires-2627@ism.edu.sn",
        "MASTER1-DROITNOTARIALETGESTIONDUPATRIMOINE": "mba1droitnotarial.gestionpatrimoine-2627@ism.edu.sn",
        "MBA2-DROITDEL'ENTREPRISE": "mba2delentreprise-2627@ism.edu.sn",
        "MBA1-DROITSINTERNATIONALESDESAFFAIRES": "mba1dia-2627@ism.edu.sn",
        "M1-JURISTEDEBANQUEASSURANCE&COMPLIANCE": "mba1jbac-2627@ism.edu.sn",
        "M1-SOIRJURISTEDEBANQUEASSURANCE&COMPLIANCE": "mba1jbacsoir-2627@ism.edu.sn",
        "MBA2-ESGJURISTED'ENTREPRISE": "mba2jusristedentreprise-2627@ism.edu.sn",
        "MASTER2-PASSATIONDESMARCHÉS": "mba2passationdesmarches-2627@ism.edu.sn",
        "MASTER2-PASSATIONDESMARCHÉSSOIR": "mba2passationdesmarchessoir-2627@ism.edu.sn",
        "MASTER2-DROITDESAFFAIRES": "mba2droitdesaffaires-2627@ism.edu.sn",
        "MASTER2-DROITDESAFFAIRESCOURSDUSOIR": "mba2droitdesaffairessoir-2627@ism.edu.sn",
        "MASTER2-FISCALITÉ": "mba2fiscalite-2627@ism.edu.sn",
        "MASTER2-FISCALITECOURSDUSOIR": "mba2fiscalitesoir-2627@ism.edu.sn",
        "MBA2-DGEM": "mba2dgem-2627@ism.edu.sn",
        "MBA2-DROITMARITIMEETACTIVITÉSPORTUAIRES": "mba2droitmaritime.activiteportuaires-2627@ism.edu.sn",
        "MBA2-DROITNOTARIALETGESTIONDUPATRIMOINE": "mba2droitnotarial.gestionpatrimoine-2627@ism.edu.sn",
        "MBA2-DROITINTERNATIONALDESAFFAIRES": "mba2dia-2627@ism.edu.sn",
        "M2-JURISTEDEBANQUEASSURANCE&COMPLIANCE": "mba2jbac-2627@ism.edu.sn",
    },
    "MANAGEMENT": {
        "LG1-ADMINISTRATIONDESAFFAIRES": "lg1-adm-affaires2026-2027@ism.edu.sn",
        "LG1-ADMINISTRATIONDESAFFAIRESB": "lg1-adm-affairesb2026-2027@ism.edu.sn",
        "LG1-AGRO": "lg1-agro2026-2027@ism.edu.sn",
        "LG1-AGRO-R2": "lg1-agro2026-2027@ism.edu.sn",
        "LG1-ADMINISTRATIONDESAFFAIRES-R2": "lg1-adm-affaires-2r2026-2027@ism.edu.sn",
        "LG1-MI-R2": "lg1-mi-2r2026-2027@ism.edu.sn",
        "LG1-ORGA-GRH-R2": "lg1j-orga-grh-2r2026-2027@ism.edu.sn",
        "LG1-CIM": "lg1-cim2026-2027@ism.edu.sn",
        "LG1-CIMB": "lg1b-cim2026-2027@ism.edu.sn",
        "LG1D-MI": "lg1d-mi2026-2027@ism.edu.sn",
        "LG1E-MI": "lg1e-mi2026-2027@ism.edu.sn",
        "LG1-CF-R2": "lg1-2r2026-2027@ism.edu.sn",
        "LG1-CF-R2B": "lg1-2r2026-2027@ism.edu.sn",
        "LG1-CIM-R2": "lg1-2r2026-2027@ism.edu.sn",
        "LG1-MARKETINGETCOMMUNICATION-R2": "lg1-2r2026-2027@ism.edu.sn",
        "LG1-QHSE-R2": "lg1-2r2026-2027@ism.edu.sn",
        "LG1G-CF": "lg1g-cf2026-2027@ism.edu.sn",
        "LG1H-CF": "lg1h-cf2026-2027@ism.edu.sn",
        "LG1I-CF": "lg1i-cf2026-2027@ism.edu.sn",
        "LG1J-ORGA-GRH": "lg1j-orga-grh2026-2027@ism.edu.sn",
        "LG1J-ORGA-GRHB": "lg1j-orga-grh-b2026-2027@ism.edu.sn",
        "LG1K-CF": "lg1k-cf2026-2027@ism.edu.sn",
        "LG1L-CF": "lg1l-cf2026-2027@ism.edu.sn",
        "LG1-MARKETINGETCOMMUNICATION": "lg1-marketing-communication2026-2027@ism.edu.sn",
        "LG1-MIFULLENGLISH": "lg1-mi-full-english2026-2027@ism.edu.sn",
        "LG1-MIFULLENGLISH-R2": "lg1-mi-full-english-2r2026-2027@ism.edu.sn",
        "LG1-QHSE": "lg1-qhse2026-2027@ism.edu.sn",
        "LG1-R2": "lg1-2r2026-2027@ism.edu.sn",
        "LG2-CIMB": "lg2b-cim2026-2027@ism.edu.sn",
        "LG2-AGRO": "lg2-agro2026-2027@ism.edu.sn",
        "LG2B-ORGA-GRH": "lg2b-orga-grh2026-2027@ism.edu.sn",
        "LG2-CIM": "lg2-cim2026-2027@ism.edu.sn",
        "LG2D-MI": "lg2d-mi2026-2027@ism.edu.sn",
        "LG2E-MI": "lg2e-mi2026-2027@ism.edu.sn",
        "LG2G-CF": "lg2g-cf2026-2027@ism.edu.sn",
        "LG2H-CF": "lg2h-cf2026-2027@ism.edu.sn",
        "LG2I-CF": "lg2i-cf2026-2027@ism.edu.sn",
        "LG2J-ORGA-GRH": "lg2j-orga-grh2026-2027@ism.edu.sn",
        "LG2K-CF": "lg2k-cf2026-2027@ism.edu.sn",
        "LG2L-CF": "lg2l-cf2026-2027@ism.edu.sn",
        "LG2-MARKETINGETCOMMUNICATION": "lg2-marketing-communication2026-2027@ism.edu.sn",
        "LG2-MIFULLENGLISH": "lg2-mi-full-english2026-2027@ism.edu.sn",
        "LG2-QHSE": "lg2-qhse2026-2027@ism.edu.sn",
        "LG2-ADMINISTRATIONDESAFFAIRES": "lg2-adm-affaires2026-2027@ism.edu.sn",
        "LG2-ADMINISTRATIONDESAFFAIRESB": "lg2-adm-affairesb2026-2027@ism.edu.sn",
        "LG3-AGRO": "lg3-agro2026-2027@ism.edu.sn",
        "LG3-MCI": "lg3-cim2026-2027@ism.edu.sn",
        "LG3-MCIB": "lg3-cimb2026-2027@ism.edu.sn",
        "LG3D-MI": "lg3d-mi2026-2027@ism.edu.sn",
        "LG3E-MI": "lg3e-mi2026-2027@ism.edu.sn",
        "LG3G-CF": "lg3g-cf2026-2027@ism.edu.sn",
        "LG3H-CF": "lg3h-cf2026-2027@ism.edu.sn",
        "LG3I-CF": "lg3i-cf2026-2027@ism.edu.sn",
        "LG3K-CF": "lg3k-cf2026-2027@ism.edu.sn",
        "LG3L-CF": "lg3l-cf2026-2027@ism.edu.sn",
        "LG3-MARKETINGETCOMMUNICATION": "lg3-marketing-communication2026-2027@ism.edu.sn",
        "LG3-MIFULLENGLISH": "lg3-mi-full-english2026-2027@ism.edu.sn",
        "LG3-ORGA-GRH": "lg3-orga-grh2026-2027@ism.edu.sn",
        "LG3-ORGA-GRHB": "lg3b-orga-grh2026-2027@ism.edu.sn",
    },
    "GRADUATE": {
        "EMBA": "emba-2627@ism.edu.sn",
        "MASTER1-BUSINESSADMINISTRATION": "mba1business.administration-2627@ism.edu.sn",
        "MASTER1-BUSINESSADMINISTRATIONSOIR": "mba1business.administrationsoir-2627@ism.edu.sn",
        "LG3-ADMINISTRATIONDESAFFAIRESSOIR": "lg3-adm-affairessoir-2627@ism.edu.sn",
        "MASTER1-QHSE": "mba1qhse-2627@ism.edu.sn",
        "MASTER1-ACG": "mba1acg-2627@ism.edu.sn",
        "MASTER1-BANQUE-ASSURANCE": "mba1banque.assurance-2627@ism.edu.sn",
        "MASTER1-CCE": "mba1cce-2627@ism.edu.sn",
        "MASTER1-FINANCEDIGITALE(FINTECH)": "mba1finance-digitale-2627@ism.edu.sn",
        "MASTER1-FINANCEDEMARCHEETTRADING": "mba1finance-de-marche-2627@ism.edu.sn",
        "MASTER1-GCL": "mba1gcl-2627@ism.edu.sn",
        "MASTER1-IF": "mba1if-2627@ism.edu.sn",
        "MASTER1-INTERNATIONALMANAGEMENT": "mba1international.management-2627@ism.edu.sn",
        "MASTER1-MAA": "mba1maa-2627@ism.edu.sn",
        "MASTER1-MANAGEMENTAGROBUSINESS": "mba1management.agrobusiness-2627@ism.edu.sn",
        "MASTER1-MANAGEMENTAGROBUSINESSSOIR": "mba1management.agrobusinesssoir-2627@ism.edu.sn",
        "MASTER1-MANAGEMENT,VENTEETRELATIONCLIENT": "mba1mvente.rc-2627@ism.edu.sn",
        "MASTER1-MRH": "mba1mrh-2627@ism.edu.sn",
        "MASTER1-MARCHEFINANCIERETTRADING": "mba1mft-2627@ism.edu.sn",
        "MASTER1-RSEETDEVELOPPEMENTDURABLE": "mba1rse.dd-2627@ism.edu.sn",
        "MASTER1-QHSESOIR": "mba1qhsesoir-2627@ism.edu.sn",
        "MASTER1-ACGSOIR": "mba1acgsoir-2627@ism.edu.sn",
        "MASTER1-BANQUE-ASSURANCESOIR": "mba1banque.assurancesoir-2627@ism.edu.sn",
        "MASTER1-CCESOIR": "mba1ccesoir-2627@ism.edu.sn",
        "MASTER1-GCLSOIR": "mba1gclsoir-2627@ism.edu.sn",
        "MASTER1-IFSOIR": "mba1ifsoir-2627@ism.edu.sn",
        "MASTER1-MAASOIR": "mba1maasoir-2627@ism.edu.sn",
        "MASTER1-MANAGEMENT,VENTEETRELATIONCLIENTSOIR": "mba1mvente.rcsoir-2627@ism.edu.sn",
        "MASTER1-MRHSOIR": "mba1mrhsoir-2627@ism.edu.sn",
        "BP3-PRO": "bp3-2627@ism.edu.sn",
        "MASTER1-MANAGEMENTDESENERGIESPÉTROLIÈRESETGAZIÈRES": "mba1management.pet.gaz-2627@ism.edu.sn",
        "MASTER2-QHSE": "mba2qhse-2627@ism.edu.sn",
        "MASTER2-ACG": "mba2acg-2627@ism.edu.sn",
        "MASTER2-ACGSOIR": "mba2acgsoir-2627@ism.edu.sn",
        "MASTER2-BANQUE-ASSURANCE": "mba2banque.assurance-2627@ism.edu.sn",
        "MASTER2-BANQUE-ASSURANCESOIR": "mba2banque.assurancesoir-2627@ism.edu.sn",
        "MASTER2-CCE": "mba2cce-2627@ism.edu.sn",
        "MASTER2-CCESOIR": "mba2ccesoir-2627@ism.edu.sn", 
        "MASTER2-GCLSOIR": "mba2gclsoir-2627@ism.edu.sn",
        "MASTER2-GCL": "mba2gcl-2627@ism.edu.sn",
        "MASTER2-IF": "mba2if-2627@ism.edu.sn",
        "MASTER2-INTERNATIONALMANAGEMENT": "mba2international.management-2627@ism.edu.sn",
        "MASTER2-MAA": "mba2maa-2627@ism.edu.sn",
        "MASTER2-MANAGEMENTAGROBUSINESS": "mba2management.agrobusiness-2627@ism.edu.sn",
        "MASTER2-MANAGEMENT,VENTEETRELATIONCLIENT": "mba2mvente.rc-2627@ism.edu.sn",
        "MASTER2-MANAGEMENT,VENTEETRELATIONCLIENTSOIR": "mba2mvente.rc-2627@ism.edu.sn",
        "MASTER2-MRH": "mba2mrh-2627@ism.edu.sn",
        "MASTER2-BUSINESSADMINISTRATION": "mba2business.administration-2627@ism.edu.sn",
        "MASTER2-BUSINESSADMINISTRATIONSOIR": "mba2business.administrationsoir-2627@ism.edu.sn",
        "MASTER2-QHSESOIR": "mba2qhsesoir-2627@ism.edu.sn",
        "MBA2-ACGSoir": "mba2acgsoir-2627@ism.edu.sn",
        "MASTER2-IFSOIR": "mba2ifsoir-2627@ism.edu.sn",
        "MASTER2-MRHSOIR": "mba2mrhsoir-2627@ism.edu.sn",
        "MASTER2-FINANCEDIGITALE(FINTECH)": "mba2finance-digitale-2627@ism.edu.sn",
        "MASTER2-MANAGEMENTDESENERGIESPÉTROLIÈRESETGAZIÈRES": "mba2management.pet.gaz-2627@ism.edu.sn",
    },
    "MADIBA": {
        "JMI1": "jmi1-2627@ism.edu.sn",
        "LCM-1": "lcm1-2627@ism.edu.sn",
        "LCMFULLENGLISH-1": "lcm1bilingue-2627@ism.edu.sn",
        "SPRI1-A": "spri1a-2627@ism.edu.sn",
        "SPRI1-BILINGUE": "spri1bilingue-2627@ism.edu.sn",
        "SPRI1-B": "spri1b-2627@ism.edu.sn",
        "MLI-R2": "mlir2-2627@ism.edu.sn",
        "JMI-2": "jmi2-2627@ism.edu.sn",
        "LCM-2": "lcm2-2627@ism.edu.sn",
        "SPRI2-A": "spri2a-2627@ism.edu.sn",
        "SPRI2-B": "spri2b-2627@ism.edu.sn",
        "JMI-3": "jmi3-2627@ism.edu.sn",
        "LCM-3": "lcm3-2627@ism.edu.sn",
        "SPRI3-A": "spri3a-2627@ism.edu.sn",
        "SPRI3-B": "spri3b-2627@ism.edu.sn",
        "SPRI3-C": "spri3c-2627@ism.edu.sn",
        "MASTER1SCIENCEPOLITIQUEETRELATIONSINTERNATIONALES": "mba1spri-2627@ism.edu.sn",
        "M1-SPRISOIR": "mba1sprisoir-2627@ism.edu.sn",
        "MBA1-DIPLOMATIEETGÉOSTRATÉGIE": "mba1dg-2627@ism.edu.sn",
        "MBA1-DIPLOMATIEETGÉOSTRATÉGIESOIR": "mba1dgsoir-2627@ism.edu.sn",
        "MBA1-Gestiondeprojetsculturels": "mba1gpc-2627@ism.edu.sn",
        "MBA1-CLRP": "mba1clrp-2627@ism.edu.sn",
        "MBA1-CLRPSOIR": "mba1clrpsoir-2627@ism.edu.sn",
        "MBA1-DGT": "mba1dgt-2627@ism.edu.sn",
        "MBA1-EnvironnementetDéveloppementDurable": "mba1edd-2627@ism.edu.sn",
        "MBA1-SPRIPAIXETSÉCURITÉ": "mba1sps-2627@ism.edu.sn",
        "MASTER2SCIENCEPOLITIQUEETRELATIONSINTERNATIONALES": "mba2spri-2627@ism.edu.sn",
        "MBA2-DGT": "mba2dgt-2627@ism.edu.sn",
        "MBA2-CLRP": "mba2clrp-2627@ism.edu.sn",
        "MBA2-CLRPSOIR": "mba2clrp-2627@ism.edu.sn",
        "MBA2DIPLOMATIEETGÉOSTRATÉGIE": "mba2dg-2627@ism.edu.sn",
        "MBA2-SPRIPAIXETSECURITE": "mba2sps-2627@ism.edu.sn",
        "MBA2-GOUVERNANCEETMANAGEMENTPUBLIC": "mba2gouvernance.management.public-2627@ism.edu.sn",
    },
    "INGENIEUR": {
        "L1INGENIEURS-R2A": "l1r2.ingenieura@ism.edu.sn",
        "L1INGENIEURS-R2B": "l1r2.ingenieurb@ism.edu.sn",
        "L1-CPD": "l1cpd-2627@ism.edu.sn",
        "L1A-IA(IAGE&TTL)": "l1aia-2627@ism.edu.sn",
        "L1B-IA(IAGE&TTL)": "l1bia-2627@ism.edu.sn",
        "L1C-IA(GLRS&ETSE)": "l1cia-2627@ism.edu.sn",
        "L1-CDSD": "l1cdsd-2627@ism.edu.sn",
        "L1-CYBERSÉCURITÉ": "l1ia-cyber-2627@ism.edu.sn",
        "L1D-IA(MAIE&MOSIEF)": "l1dia-2627@ism.edu.sn",
        "L1E-IA(GLRS&ETSE)": "l1eia-2627@ism.edu.sn",
        "L1F-IA(IAGE&TTLC)": "l1fia-2627@ism.edu.sn",
        "L1G-IA(IAGE&TTL)": "l1gia-2627@ism.edu.sn",
        "L1H-IA(IAGE&TTL)": "l1hia-2627@ism.edu.sn",
        "L1-INTELLIGENCEARTIFICIELLE": "l1ia-cyber-2627@ism.edu.sn",
        "L2-INTELLIGENCEARTIFICIELLE": "licence2ia2026-2027@ism.edu.sn",
        "L2-CYBERSÉCURITÉ": "licence2cyber2026-2027@ism.edu.sn",
        "L2-CDSD": "licence2cdsd2026-2027@ism.edu.sn",
        "L2-CPD": "licence2cpd2026-2027@ism.edu.sn",
        "L2-ETSE": "licence2etse2026-2027@ism.edu.sn",
        "L2-GLRSB": "licence2glrsb2026-2027@ism.edu.sn",
        "L2-GLRSA": "licence2glrsa2026-2027@ism.edu.sn",
        "L2-IAGEA": "licence2iagea2026-2027@ism.edu.sn",
        "L2-IAGEB": "licence2iageb2026-2027@ism.edu.sn",
        "L2-MAIE": "licence2maie2026-2027@ism.edu.sn",
        "L2-MOSIEF": "licence2mosief2026-2027@ism.edu.sn",
        "L2-TTLB": "licence2ttlb2026-2027@ism.edu.sn",
        "L2-TTLA": "licence2ttla2026-2027@ism.edu.sn",
        "L3-CDSD": "licence3cdsd2026-2027@ism.edu.sn",
        "L3-CPD": "licence3cpd2026-2027@ism.edu.sn",
        "L3-ETSE": "licence3etse2026-2027@ism.edu.sn",
        "L3-GLRSA": "licence3glrs2026-2027@ism.edu.sn",
        "L3-GLRSB": "licence3glrs2026-2027@ism.edu.sn",
        "L3-IAGEA": "licence3iage2026-2027@ism.edu.sn",
        "L3-IAGEB": "licence3iage2026-2027@ism.edu.sn",
        "L3-MAIE": "licence3maie2026-2027@ism.edu.sn",
        "L3-MOSIEF": "licence3mosief2026-2027@ism.edu.sn",
        "L3-TTLA": "licence3ttl2026-2027@ism.edu.sn",
        "L3-TTLB": "licence3ttl2026-2027@ism.edu.sn",
        "M1IDC-BIGDATA&DATASTRATÉGIE": "mba1bigdata-2627@ism.edu.sn",
        "M1IDC-MARKETINGDIGITAL&BRANDCONTENT": "mba1marketingdigital-2627@ism.edu.sn",
        "M1IDC-UXDESIGN": "mba1ux-2627@ism.edu.sn",
        "M1IRSD": "mba1info-2627@ism.edu.sn",
        "M1PROJETS": "mba1projet-2627@ism.edu.sn",
        "M2PROJETSSOIR": "mba2projetsoir-2627@ism.edu.sn",
        "M1PROJETSSOIR": "mba1projetsoir-2627@ism.edu.sn",
        "M1-MSSI": "mba1info-2627@ism.edu.sn",
        "MBA1-FINTECH": "mba1fintech-2627@ism.edu.sn",
        "MBA1-DATA-INTELLIGENCEARTIFICIELLE": "mba1ia-2627@ism.edu.sn",
        "MBA1-ActuariatBigDataetAssuranceQuantitative": "mba1actuariat-2627@ism.edu.sn",
        "MBA1-CDSD": "mba1cdsd-2627@ism.edu.sn",
        "MBA2DATA-INTELLIGENCEARTIFICIELLE": "mba2data_ia-2627@ism.edu.sn",
        "M2BIGDATA&DATASTRATÉGIE": "mba2bigdata-2627@ism.edu.sn",
        "M2MARKETINGDIGITAL&BRANDCONTENT": "mba2marketingdigital-2627@ism.edu.sn",
        "M2MSSI": "mba2mssi-2627@ism.edu.sn",
        "M2UXDESIGN": "mba2uxdesign-2627@ism.edu.sn",
        "MASTER2-MANAGEMENTDEPROJETS": "mba2projetga-2627@ism.edu.sn",
        "MBA2IRSD": "mba2irsd-2627@ism.edu.sn",
        "MBA2-ACTUARIATBIGDATAETASSURANCEQUANTITATIVE": "mba2actuariat-2627@ism.edu.sn",
        "MBA2-CDSD": "mba2cdsd-2627@ism.edu.sn",
        "MBA2-MANAGEMENTDEPROJETSINTERNATIONAUX": "mba2projetinternationaux-2627@ism.edu.sn",
    }
}

# -----------------------
# Helper Functions
# -----------------------
def sanitize_csv_output(df: pd.DataFrame, is_profile=False, header=True):
    b = BytesIO()
    df.to_csv(b, index=False, header=header, encoding="utf-8-sig")
    csv_text = b.getvalue().decode("utf-8-sig")

    if is_profile:
        csv_text = csv_text.replace('"""', '"')
        bad_pw = '"ismapps2000,,,,,,,,,,,,,,,,,1382"'
        good_pw = 'ismapps2000,,,,,,,,,,,,,,,,,1382'
        csv_text = csv_text.replace(bad_pw, good_pw)

    final_buffer = BytesIO(csv_text.encode("utf-8-sig"))
    final_buffer.seek(0)
    return final_buffer

def remove_accents_and_cleanup(s: str):
    if not isinstance(s, str): return s
    accent_map = str.maketrans({
        "à": "a", "â": "a", "ä": "a", "é": "e", "è": "e", "ê": "e", "ë": "e",
        "î": "i", "ï": "i", "ô": "o", "ö": "o", "û": "u", "ü": "u", "ÿ": "y"
    })
    return s.translate(accent_map)

def read_emails_txt(path: Path):
    if not path.exists(): return []
    with path.open("r", encoding="utf-8") as f:
        return [line.strip() for line in f if line.strip()]

def read_cours_mapping(cours_dir: Path):
    mapping = {}
    if not cours_dir.exists(): return mapping
    for txt_file in sorted(cours_dir.glob("*.txt")):
        if not txt_file.name.endswith("_ARCHIVED.txt"):
            mapping[txt_file.stem.upper()] = [l.strip() for l in txt_file.open("r", encoding="utf-8") if l.strip()]
    return mapping

def save_cours_mapping(cours_dir: Path, class_name: str, raw_text: str):
    cours_dir.mkdir(parents=True, exist_ok=True)
    file_path = cours_dir / f"{class_name}.txt"
    lines = [line.strip() for line in raw_text.replace(",", "\n").split("\n") if line.strip()]
    
    # AJOUT : Crée le sous-dossier parent si class_name contient un chemin (ex: "INGENIEUR/ClasseA")
    file_path.parent.mkdir(parents=True, exist_ok=True)
    
    with file_path.open("w", encoding="utf-8") as f:
        f.write("\n".join(lines))
def archive_obsolete_class_files(cours_dir: Path, active_classes: set):
    """
    Renomme tous les fichiers .txt existants dont la classe ne fait PAS partie 
    des classes actives dans l'Excel en ajoutant le suffixe _ARCHIVED.txt
    """
    if not cours_dir.exists(): return []
    archived_files = []
    for txt_file in cours_dir.glob("*.txt"):
        if txt_file.name.endswith("_ARCHIVED.txt"):
            continue
        class_stem = txt_file.stem.upper()
        if class_stem not in active_classes:
            new_path = cours_dir / f"{txt_file.stem}_ARCHIVED.txt"
            txt_file.rename(new_path)
            archived_files.append(txt_file.name)
    return archived_files

def normalize_and_clean_df(df: pd.DataFrame):
    df.columns = [col.strip().capitalize() for col in df.columns]
    df = df[["Classe", "E-mail", "Nom", "Prénom"]].copy()
    df.columns = ["Classroom Name", "Member Email", "Nom", "Prénom"]
    
    df["Classroom Name"] = df["Classroom Name"].fillna("").astype(str).str.replace(r"\s+","",regex=True).str.upper()
    df["Member Email"] = df["Member Email"].fillna("").astype(str).str.strip().str.replace(r"\s+","",regex=True)
    df["Nom"] = df["Nom"].fillna("").astype(str).str.strip().apply(remove_accents_and_cleanup)
    df["Prénom"] = df["Prénom"].fillna("").astype(str).str.strip().apply(remove_accents_and_cleanup)
    return df

# -----------------------
# Sidebar & Header
# -----------------------
with st.sidebar:
    st.image("https://upload.wikimedia.org/wikipedia/commons/b/b3/Apollo-kop%2C_objectnr_A_12979.jpg", width=80)
    st.title("Urgence IT Settings")
    selected_school = st.selectbox("Sélectionner l'école", SCHOOLS)
    zip_opt = st.checkbox("Générer Archive ZIP (Automatique)", value=True)
    st.divider()
    st.caption("v2.9 - Archivage automatique des cours obsolètes")

st.title("Urgence IT BASH")

# --- NAVIGATION TABS ---
main_tab, cours_mgr_tab, manual_tab = st.tabs(["BASH", "📚 Gestion des Codes Cours", "MAJ de cours"])

# -----------------------
# TAB 1: AUTOMATIC TREATMENT
# -----------------------
with main_tab:
    with st.container(border=True):
        col_up1, col_up2 = st.columns([3, 1])
        with col_up1:
            uploaded_excel = st.file_uploader("Importer le fichier Excel des inscriptions", type=["xls", "xlsx"], key="main_excel_uploader")
        with col_up2:
            st.write("##")
            run = st.button("🚀 Lancer le traitement", type="primary", use_container_width=True)

    if run:
        if not uploaded_excel:
            st.error("❌ Aucun fichier détecté.")
        else:
            with st.status("Traitement en cours...", expanded=True) as status:
                school_dir = DATA_DIR / selected_school
                cours_dir = school_dir / "CoursParClasse"
                admins = read_emails_txt(school_dir / "emails.txt")
                
                mapping_csv = school_dir / "mapping.csv"
                if mapping_csv.exists():
                    dfm = pd.read_csv(mapping_csv).fillna("")
                    mapping = dict(zip(dfm.iloc[:,0].str.upper().str.replace(" ",""), dfm.iloc[:,1].str.strip()))
                else:
                    mapping = {k.upper().replace(" ", ""): v for k, v in SCHOOL_MAPPINGS.get(selected_school, {}).items()}

                try:
                    raw_df = pd.read_excel(uploaded_excel, dtype=str)
                    df = normalize_and_clean_df(raw_df)
                    
                    # 🔍 ARCHIVAGE AUTOMATIQUE DES COURS INEXISTANTS DANS L'EXCEL
                    active_excel_classes = set(df["Classroom Name"].unique())
                    archived = archive_obsolete_class_files(cours_dir, active_excel_classes)
                    if archived:
                        st.warning(f"📦 {len(archived)} fichier(s) de classe obsolète(s) ont été archivé(s) : {', '.join(archived)}")

                    # Relecture du cours mapping mis à jour après l'archivage
                    cours_mapping = read_cours_mapping(cours_dir)
                    
                    valid_emails_mask = df["Member Email"].str.endswith("@ism.edu.sn", na=False) | df["Member Email"].str.endswith("@groupeism.sn", na=False)
                    invalid_emails_list = df[~valid_emails_mask]["Member Email"].unique().tolist()
                    valid_df = df[valid_emails_mask].copy()
                    
                    valid_df["Group Email"] = valid_df["Classroom Name"].map(mapping)
                    mapped_df = valid_df.dropna(subset=["Group Email"]).copy()
                    unmapped_students_df = valid_df[valid_df["Group Email"].isna()].copy()
                    
                    # 1. Google Export
                    google_list = mapped_df[["Group Email", "Member Email"]].copy()
                    google_list.columns = ["Group Email [Required]", "Member Email"]
                    google_list["Member Type"] = "USER"
                    google_list["Member Role"] = "MEMBER"

                    # 2. Admins
                    admin_rows = [{"Group Email [Required]": g, "Member Email": a, "Member Type": "USER", "Member Role": "MANAGER"} 
                                  for g in set(mapping.values()) for a in admins]
                    admin_df = pd.DataFrame(admin_rows)
                    combined_google = pd.concat([google_list, admin_df], ignore_index=True)

                    # 3. Profiles
                    profiles = valid_df.copy()
                    profiles["Prénom"] = "\"" + profiles["Prénom"] + "\""
                    profiles["Nouveau mot de passe"] = "ismapps2000,,,,,,,,,,,,,,,,,1382"
                    profile_export = profiles[["Member Email", "Nom", "Prénom", "Member Email", "Nouveau mot de passe"]]
                    profile_export.columns = ["Nom d'utilisateur", "Nom", "Prénom", "Adresse e-mail", "Nouveau mot de passe"]

                    # 4. Courses
                    course_rows = []
                    classes_sans_codes = set()
                    for classe in mapped_df["Classroom Name"].unique():
                        if classe not in cours_mapping or not cours_mapping[classe]:
                            classes_sans_codes.add(classe)
                        students_in_class = mapped_df[mapped_df["Classroom Name"] == classe]["Member Email"].unique()
                        codes = cours_mapping.get(classe, [])
                        for email in students_in_class:
                            for code in codes:
                                course_rows.append([code, email, "", ""])
                    course_df = pd.DataFrame(course_rows)

                    # --- REPORT ---
                    now_str = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
                    report = f"Report — {selected_school} — {now_str}\n\n"
                    distinct_mapped = mapped_df[["Classroom Name", "Group Email"]].drop_duplicates().sort_values("Classroom Name")
                    report += f"Mapped classes: {len(distinct_mapped)}\n"
                    for _, row in distinct_mapped.iterrows():
                        report += f"- {row['Classroom Name']} -> {row['Group Email']}\n"
                    
                    unmapped_classes = unmapped_students_df["Classroom Name"].unique().tolist()
                    report += f"\nUnmapped classes ({len(unmapped_classes)}):\n"
                    for c in unmapped_classes: report += f"- {c}\n"
                    
                    report += f"\nInvalid emails ({len(invalid_emails_list)}):\n"
                    for m in invalid_emails_list: report += f"- {m if m else '(Vide)'}\n"
                    
                    if archived:
                        report += f"\nFichiers cours archivés ({len(archived)}):\n"
                        for a_f in archived: report += f"- {a_f}\n"

                    report += f"\nSummary counts:\n"
                    report += f"- Utilisateurs mappés: {len(mapped_df)}\n- Utilisateurs non mappés: {len(unmapped_students_df)}\n- Emails ignorés: {len(df) - len(valid_df)}\n- Classes sans codes: {len(classes_sans_codes)}\n"

                    bytes_mise = sanitize_csv_output(combined_google)
                    bytes_admin = sanitize_csv_output(admin_df)
                    bytes_profils = sanitize_csv_output(profile_export, is_profile=True)
                    bytes_courses = sanitize_csv_output(course_df, header=False)
                    b_report = BytesIO(report.encode("utf-8"))

                    status.update(label="✅ Traitement réussi !", state="complete", expanded=False)
                except Exception as e:
                    st.error(f"Erreur fatale : {e}")
                    st.stop()

            # --- DOWNLOADS ---
            res_tab1, res_tab2 = st.tabs(["📥 Téléchargements", "📊 Rapport"])
            with res_tab1:
                m1, m2, m3 = st.columns(3)
                m1.download_button("📧 Listes Google", bytes_mise, file_name=f"diffusion_{selected_school}.csv", use_container_width=True)
                m2.download_button("🔑 Admins Google", bytes_admin, file_name=f"admins_{selected_school}.csv", use_container_width=True)
                m3.download_button("👤 Profils Blackboard", bytes_profils, file_name=f"profils_blu_{selected_school}.csv", use_container_width=True)
                
                c1, c2 = st.columns(2)
                c1.download_button("📚 Inscriptions Cours", bytes_courses, file_name=f"cours_{selected_school}.csv", use_container_width=True)
                c2.download_button("📝 Rapport Complet", b_report, file_name=f"rapport_{selected_school}.txt", use_container_width=True)

                if zip_opt:
                    z_buf = BytesIO()
                    with zipfile.ZipFile(z_buf, "w") as zf:
                        zf.writestr("liste_diffusion.csv", bytes_mise.getvalue())
                        zf.writestr("admins.csv", bytes_admin.getvalue())
                        zf.writestr("profils_blackboard.csv", bytes_profils.getvalue())
                        zf.writestr("inscriptions_cours.csv", bytes_courses.getvalue())
                        zf.writestr("rapport.txt", report)
                    z_buf.seek(0)
                    st.download_button("📦 Télécharger ZIP", z_buf, file_name=f"export_{selected_school}.zip", type="primary", use_container_width=True)
            with res_tab2:
                st.text_area("Audit Log", report, height=300)

# -----------------------
# TAB 2: COURSE MAPPING MANAGEMENT
# -----------------------
with cours_mgr_tab:
    st.subheader(f"📝 Gestion centralisée des codes cours — {selected_school}")
    st.info("Chargez un fichier Excel pour n'afficher et mettre à jour QUE les classes réellement présentes.")

    excel_for_classes = st.file_uploader("📥 Importer l'Excel pour filtrer les classes exactes", type=["xls", "xlsx"], key="excel_cours_sync")

    cours_dir = DATA_DIR / selected_school / "CoursParClasse"
    current_cours = read_cours_mapping(cours_dir)
    
    if excel_for_classes:
        try:
            df_sync = pd.read_excel(excel_for_classes, dtype=str)
            df_cleaned = normalize_and_clean_df(df_sync)
            known_classes = sorted(list(df_cleaned["Classroom Name"].dropna().unique()))
            st.success(f"✅ {len(known_classes)} classes actives trouvées dans votre fichier Excel !")
        except Exception as e:
            st.error(f"Erreur lors de la lecture du fichier Excel : {e}")
            known_classes = sorted(list(current_cours.keys()))
    else:
        # Si aucun Excel chargé, affiche les classes non-archivées du dossier
        known_classes = sorted(list(current_cours.keys()))

    # Recherche rapide
    search_class = st.text_input("🔍 Filtrer les classes...", placeholder="Ex: L1, LDA, MBA...")
    if search_class:
        filtered_classes = [c for c in known_classes if search_class.upper() in c.upper()]
    else:
        filtered_classes = known_classes

    if not filtered_classes:
        st.warning("Aucune classe active à afficher. Chargez un fichier Excel ou vérifiez vos fichiers.")
    else:
        with st.form(key=f"form_cours_{selected_school}"):
            updated_data = {}
            cols = st.columns(2)
            for idx, classe in enumerate(filtered_classes):
                col = cols[idx % 2]
                with col:
                    existing_codes = "\n".join(current_cours.get(classe, []))
                    updated_data[classe] = st.text_area(
                        label=f"🏫 Classe : **{classe}**",
                        value=existing_codes,
                        placeholder="Ex: MLI41251\nINFO101",
                        height=120,
                        key=f"txt_{selected_school}_{classe}"
                    )
            
            st.divider()
            save_btn = st.form_submit_button("💾 Enregistrer tous les codes cours", type="primary", use_container_width=True)
            
            if save_btn:
                for cls_name, raw_content in updated_data.items():
                    save_cours_mapping(cours_dir, cls_name, raw_content)
                st.success(f"✅ Les codes cours pour {len(updated_data)} classes de **{selected_school}** ont été enregistrés avec succès !")
                st.rerun()

# -----------------------
# TAB 3: MANUAL INSCRIPTION
# -----------------------
with manual_tab:
    st.subheader("🛠️ Générateur d'inscriptions rapide")
    st.info("Utilisez cet outil pour lier un ou plusieurs codes de cours à une liste d'emails sans passer par l'Excel principal.")
    
    col_man1, col_man2 = st.columns(2)
    with col_man1:
        manual_codes = st.text_area("Codes de cours (un par ligne)", placeholder="Ex: MLI41251\nINFO101", height=200)
    with col_man2:
        manual_emails = st.text_area("Emails étudiants (un par ligne)", placeholder="Ex: jean.dieme@groupeism.sn\npauline.diatta@groupeism.sn", height=200)
    
    if st.button("🛠️ Générer Inscriptions Manuelles", use_container_width=True):
        codes_list = [c.strip() for c in manual_codes.split("\n") if c.strip()]
        emails_list = [e.strip() for e in manual_emails.split("\n") if e.strip()]
        
        if not codes_list or not emails_list:
            st.warning("⚠️ Veuillez remplir les codes et les emails.")
        else:
            manual_rows = []
            for email in emails_list:
                for code in codes_list:
                    manual_rows.append([code, email, "", ""])
            
            manual_df = pd.DataFrame(manual_rows)
            bytes_manual = sanitize_csv_output(manual_df, header=False)
            
            st.success(f"✅ Généré : {len(manual_rows)} inscriptions.")
            st.dataframe(manual_df.rename(columns={0: "Code", 1: "Email"}), use_container_width=True)
            st.download_button("📥 Télécharger inscriptions_manuelles.csv", bytes_manual, file_name="inscriptions_cours_manuel.csv", type="primary")
