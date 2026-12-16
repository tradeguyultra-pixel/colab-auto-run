# -*- coding: utf-8 -*-
"""
Complete Self-Contained Live ORB Scanner with Buy/Sell Levels, PA Score,
Excel Export & Telegram/Email Alerts (alerts_config.json + Env Var Ready)
"""

import datetime
from email.message import EmailMessage
import io
import json
import logging
import os
import smtplib
import urllib.parse
import urllib.request
import warnings
from zoneinfo import ZoneInfo

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import yfinance as yf

# Suppress noise
warnings.filterwarnings("ignore")
logging.getLogger("yfinance").setLevel(logging.CRITICAL)

# ==============================================================================
# CONFIGURATION
# ==============================================================================
IST = ZoneInfo("Asia/Kolkata")
QUICK_SAMPLE_MODE = False  # Set to True for a fast 50-stock evaluation
SAMPLE_SIZE = 50
BATCH_SIZE = 40
CONFIG_FILE = "alerts_config.json"


# ==============================================================================
# 1. TELEGRAM & GMAIL ALERT HELPER (READS alerts_config.json + ENV FALLBACK)
# ==============================================================================
def load_alert_config() -> dict:
    config_path = os.environ.get("ALERT_CONFIG_PATH", CONFIG_FILE)
    if os.path.exists(config_path):
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"[!] Failed to parse {config_path}: {e}")
    return {}


def send_alerts(subject: str, message: str, attachment_path: str | None = None) -> None:
    cfg = load_alert_config()
    tg_cfg = cfg.get("telegram_alerts", {})
    email_cfg = cfg.get("email_alerts", {})

    # 1. Send Telegram Alert
    tg_enabled = tg_cfg.get("enabled", True)
    bot_token = tg_cfg.get("bot_token") or os.environ.get("TELEGRAM_BOT_TOKEN")
    chat_id = str(tg_cfg.get("chat_id") or os.environ.get("TELEGRAM_CHAT_ID") or "").strip()

    if tg_enabled and bot_token and chat_id:
        try:
            url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
            data = urllib.parse.urlencode({
                "chat_id": chat_id,
                "text": f"{subject}\n\n{message}",
            }).encode("utf-8")
            req = urllib.request.Request(url, data=data, method="POST")
            with urllib.request.urlopen(req, timeout=15) as resp:
                if resp.status == 200:
                    print("[+] Telegram text alert sent!")

            if attachment_path and os.path.exists(attachment_path):
                doc_url = f"https://api.telegram.org/bot{bot_token}/sendDocument"
                boundary = "----WebKitFormBoundary7MA4YWxkTrZu0gW"
                filename = os.path.basename(attachment_path)
                with open(attachment_path, "rb") as f:
                    file_bytes = f.read()

                body = (
                    f"--{boundary}\r\n"
                    f'Content-Disposition: form-data; name="chat_id"\r\n\r\n'
                    f"{chat_id}\r\n"
                    f"--{boundary}\r\n"
                    f'Content-Disposition: form-data; name="caption"\r\n\r\n'
                    f"{subject}\r\n"
                    f"--{boundary}\r\n"
                    f'Content-Disposition: form-data; name="document"; filename="{filename}"\r\n'
                    f"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n"
                ).encode("utf-8") + file_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")

                doc_req = urllib.request.Request(
                    doc_url,
                    data=body,
                    headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
                    method="POST",
                )
                with urllib.request.urlopen(doc_req, timeout=30) as doc_resp:
                    if doc_resp.status == 200:
                        print("[+] Telegram Excel document sent!")
        except Exception as e:
            print(f"[!] Telegram alert error: {e}")

    # 2. Send Gmail Alert (with Excel attachment)
    email_enabled = email_cfg.get("enabled", True)
    gmail_user = email_cfg.get("smtp_email") or os.environ.get("GMAIL_USER")
    gmail_pass = email_cfg.get("smtp_app_password") or os.environ.get("GMAIL_APP_PASSWORD")

    cfg_recipients = email_cfg.get("recipients")
    if isinstance(cfg_recipients, list) and cfg_recipients:
        recipients = [str(r).strip() for r in cfg_recipients if str(r).strip()]
    else:
        recipients_raw = os.environ.get("EMAIL_RECIPIENTS", gmail_user or "")
        recipients = [r.strip() for r in recipients_raw.split(",") if r.strip()]

    if email_enabled and gmail_user and gmail_pass and recipients:
        try:
            msg = EmailMessage()
            msg["Subject"] = subject
            msg["From"] = gmail_user
            msg["To"] = ", ".join(recipients)
            msg.set_content(message)

            if attachment_path and os.path.exists(attachment_path):
                with open(attachment_path, "rb") as f:
                    file_data = f.read()
                msg.add_attachment(
                    file_data,
                    maintype="application",
                    subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=os.path.basename(attachment_path),
                )

            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=20) as server:
                server.login(gmail_user, gmail_pass)
                server.send_message(msg)
            print("[+] Email alert sent!")
        except Exception as e:
            print(f"[!] Email alert error: {e}")


# ==============================================================================
# 2. TECHNICAL INDICATORS
# ==============================================================================
def calculate_rsi(series: pd.Series, period: int = 14) -> pd.Series:
    delta = series.diff()
    gain = delta.clip(lower=0)
    loss = -delta.clip(upper=0)
    avg_gain = gain.ewm(alpha=1 / period, min_periods=period, adjust=False).mean()
    avg_loss = loss.ewm(alpha=1 / period, min_periods=period, adjust=False).mean()
    rs = avg_gain / avg_loss.replace(0, np.nan)
    return 100 - (100 / (1 + rs))


def calculate_adx(
    high: pd.Series, low: pd.Series, close: pd.Series, period: int = 14
) -> pd.Series:
    tr1 = high - low
    tr2 = (high - close.shift()).abs()
    tr3 = (low - close.shift()).abs()
    tr = pd.concat([tr1, tr2, tr3], axis=1).max(axis=1)
    atr = tr.ewm(alpha=1 / period, min_periods=period, adjust=False).mean()

    up_move = high - high.shift()
    down_move = low.shift() - low

    pos_dm = np.where((up_move > down_move) & (up_move > 0), up_move, 0.0)
    neg_dm = np.where((down_move > up_move) & (down_move > 0), down_move, 0.0)

    pos_di = (
        100
        * pd.Series(pos_dm, index=high.index)
        .ewm(alpha=1 / period, min_periods=period, adjust=False)
        .mean()
        / atr
    )
    neg_di = (
        100
        * pd.Series(neg_dm, index=high.index)
        .ewm(alpha=1 / period, min_periods=period, adjust=False)
        .mean()
        / atr
    )

    dx = 100 * (pos_di - neg_di).abs() / (pos_di + neg_di).replace(0, np.nan)
    return dx.ewm(alpha=1 / period, min_periods=period, adjust=False).mean()


# ==============================================================================
# 3. SECTOR DATA & UNIVERSE
# ==============================================================================
RAW_SECT_DATA = """SYMBOL	SECTOR
20MICRONS	Chemicals
360ONE	Investment Banking & Investment Services
3IINFOLTD	Software & IT Services
3MINDIA	Consumer Goods Conglomerates
5PAISA	Investment Banking & Investment Services
63MOONS	Software & IT Services
A2ZINFRA	Construction & Engineering
AAATECH	Software & IT Services
AADHARHFC	Banking Services
AAKASH	Oil & Gas Related Equipment and Services
AAREYDRUGS	Pharmaceuticals
AARNAV	Textiles & Apparel
AARON	Machinery, Equipment & Components
AARTECH	Machinery, Equipment & Components
AARTIDRUGS	Pharmaceuticals
AARTIIND	Chemicals
AARTIPHARM	Pharmaceuticals
AARTISURF	Chemicals
AARVI	Professional & Commercial Services
AASTHA	Textiles & Apparel
AAVAS	Banking Services
ABANSENT	Investment Banking & Investment Services
ABB	Machinery, Equipment & Components
ABBOTINDIA	Pharmaceuticals
ABCAPITAL	Insurance
ABCOTS	Textiles & Apparel
ABDL	Beverages
ABFRL	Specialty Retailers
ABINFRA	Construction & Engineering
ABLBL	Specialty Retailers
ABMINTLLTD	Chemicals
ABMKNO	Software & IT Services
ABREL	Paper & Forest Products
ABSLAMC	Investment Banking & Investment Services
ACC	Construction Materials
ACCELYA	Software & IT Services
ACCURACY	Freight & Logistics Services
ACE	Machinery, Equipment & Components
ACEINTEG	Professional & Commercial Services
ACGL	Automobiles & Auto Parts
ACI	Chemicals
ACL	Construction Materials
ACMESOLAR	Electrical Utilities & IPPs
ACSTECH	Software & IT Services
ACUTAAS	Chemicals
ADANIENSOL	Electrical Utilities & IPPs
ADANIENT	Diversified Industrial Goods Wholesale
ADANIGREEN	Electrical Utilities & IPPs
ADANIPORTS	Transport Infrastructure
ADANIPOWER	Electrical Utilities & IPPs
ADDIND	Textiles & Apparel
ADFFOODS	Food & Tobacco
ADL	Paper & Forest Products
ADOR	Machinery, Equipment & Components
ADROITINFO	Software & IT Services
ADSL	Software & IT Services
ADVAIT	Machinery, Equipment & Components
ADVANCE	Chemicals
ADVANIHOTR	Hotels & Entertainment Services
ADVENTHTL	Hotels & Entertainment Services
ADVENZYMES	Chemicals
ADVIKCA	Banking Services
AEGISLOG	Oil & Gas Related Equipment and Services
AEGISVOPAK	Freight & Logistics Services
AEPL	Machinery, Equipment & Components
AEQUS	Aerospace & Defense
AEROENTER	Metals & Mining
AEROFLEX	Metals & Mining
AERONEU	Chemicals
AEROPLANE	Food & Tobacco
AETHER	Chemicals
AFCONS	Construction & Engineering
AFFLE	Media & Publishing
AFFORDABLE	Machinery, Equipment & Components
AFIL	Banking Services
AFSL	Investment Banking & Investment Services
AGARIND	Chemicals
AGARWALEYE	Healthcare Providers & Services
AGI	Containers & Packaging
AGIIL	Real Estate Operations
AGL	Freight & Logistics Services
AGRITECH	Food & Tobacco
AGROPHOS	Chemicals
AHCL	Pharmaceuticals
AHLADA	Homebuilding & Construction Supplies
AHLEAST	Hotels & Entertainment Services
AHLUCONT	Construction & Engineering
AHLWEST	Hotels & Entertainment Services
AIAENG	Machinery, Equipment & Components
AIIL	Investment Banking & Investment Services
AIRAN	Software & IT Services
AIROLAM	Paper & Forest Products
AJANTPHARM	Pharmaceuticals
AJAXENGG	Machinery, Equipment & Components
AJMERA	Real Estate Operations
AJOONI	Food & Tobacco
AKASH	Construction & Engineering
AKCAPIT	Investment Banking & Investment Services
AKG	Food & Drug Retailing
AKI	Textiles & Apparel
AKSHAR	Textiles & Apparel
AKSHARCHEM	Chemicals
AKSHOPTFBR	Communications & Networking
AKUMS	Pharmaceuticals
ALANKIT	Software & IT Services
ALBERTDAVD	Pharmaceuticals
ALEMBICLTD	Real Estate Operations
ALFREDHE	Machinery, Equipment & Components
ALGOQUANT	Financial Technology (Fintech) & Infrastructure
ALICON	Metals & Mining
ALIVUS	Pharmaceuticals
ALKALI	Chemicals
ALKEM	Pharmaceuticals
ALKYLAMINE	Chemicals
ALLCARGO	Freight & Logistics Services
ALLDIGI	Software & IT Services
ALLTIME	Chemicals
ALMONDZ	Investment Banking & Investment Services
ALOKINDS	Textiles & Apparel
ALPA	Pharmaceuticals
ALPHAGEO	Metals & Mining
ALPINETEX	Textiles & Apparel
ALUFLUOR	Chemicals
AMAGI	Software & IT Services
AMAL	Chemicals
AMANTA	Pharmaceuticals
AMARJOTHI	Textiles & Apparel
AMBALALSA	Pharmaceuticals
AMBER	Machinery, Equipment & Components
AMBICAAGAR	Personal & Household Products & Services
AMBIKCO	Textiles & Apparel
AMBUJACEM	Construction Materials
AMDIND	Containers & Packaging
AMIRCHAND	Food & Tobacco
AMJLAND	Real Estate Operations
AMNPLST	Chemicals
AMRUTANJAN	Pharmaceuticals
ANANDRATHI	Investment Banking & Investment Services
ANANTRAJ	Real Estate Operations
ANDHRAPAP	Paper & Forest Products
ANDHRSUGAR	Chemicals
ANDREWYU	Food & Tobacco
ANGELONE	Investment Banking & Investment Services
ANIKINDS	Food & Tobacco
ANKITMETAL	Metals & Mining
ANMOL	Coal
ANNAPURNA	Food & Tobacco
ANSALAPI	Real Estate Operations
ANSALBU	Real Estate Operations
ANTELOPUS	Oil & Gas
ANTGRAPHIC	Containers & Packaging
ANTHEM	Pharmaceuticals
ANUHPHR	Pharmaceuticals
ANUP	Machinery, Equipment & Components
ANURAS	Chemicals
APARINDS	Machinery, Equipment & Components
APCL	Construction Materials
APCOTEXIND	Chemicals
APEX	Food & Tobacco
APLAPOLLO	Metals & Mining
APLLTD	Pharmaceuticals
APOLLO	Aerospace & Defense
APOLLOHOSP	Healthcare Providers & Services
APOLLOPIPE	Homebuilding & Construction Supplies
APOLLOTYRE	Automobiles & Auto Parts
APOLSINHOT	Hotels & Entertainment Services
APOORVA	Investment Banking & Investment Services
APTECHT	Professional & Business Education
APTUS	Banking Services
AQYLON	Media & Publishing
ARCHIDPLY	Paper & Forest Products
ARCHIES	Specialty Retailers
ARCL	Chemicals
ARDEE	Metals & Mining
ARE&M	Machinery, Equipment & Components
ARENTERP	Professional & Commercial Services
ARFIN	Metals & Mining
ARIES	Chemicals
ARIHANT	Real Estate Operations
ARIHANTCAP	Investment Banking & Investment Services
ARIHANTSUP	Real Estate Operations
ARIS	Software & IT Services
ARKADE	Real Estate Operations
ARMANFIN	Banking Services
AROGRANITE	Construction Materials
ARROWGREEN	Containers & Packaging
ARSHIYA	Freight & Logistics Services
ARSSBL	Investment Banking & Investment Services
ARTEMISMED	Healthcare Providers & Services
ARTNIRMAN	Real Estate Operations
ARVEE	Chemicals
ARVIND	Textiles & Apparel
ARVINDFASN	Specialty Retailers
ARVSMART	Real Estate Operations
ARYAMAN	Investment Banking & Investment Services
ASAHIINDIA	Automobiles & Auto Parts
ASAHISONG	Chemicals
ASAL	Automobiles & Auto Parts
ASALCBR	Beverages
ASHAPURMIN	Metals & Mining
ASHIANA	Real Estate Operations
ASHIKA	Banking Services
ASHIMASYN	Real Estate Operations
ASHOKA	Construction & Engineering
ASHOKAMET	Metals & Mining
ASHOKLEY	Machinery, Equipment & Components
ASIANENE	Oil & Gas Related Equipment and Services
ASIANHOTNR	Hotels & Entertainment Services
ASIANPAINT	Chemicals
ASIANTILES	Homebuilding & Construction Supplies
ASIANTNE	Food & Drug Retailing
ASKAUTOLTD	Automobiles & Auto Parts
ASMS	Software & IT Services
ASPINWALL	Freight & Logistics Services
ASSAMENT	Banking Services
ASTAR	Textiles & Apparel
ASTEC	Chemicals
ASTERDM	Healthcare Providers & Services
ASTRAL	Homebuilding & Construction Supplies
ASTRAMICRO	Electronic Equipment & Parts
ASTRAZEN	Pharmaceuticals
ASTRON	Paper & Forest Products
ATALREAL	Construction & Engineering
ATAM	Machinery, Equipment & Components
ATGL	Natural Gas Utilities
ATHERENERG	Leisure Products
ATL	Transport Infrastructure
ATLANTAA	Construction & Engineering
ATLANTAELE	Machinery, Equipment & Components
ATLASCYCLE	Leisure Products
ATUL	Chemicals
ATULAUTO	Automobiles & Auto Parts
AUBANK	Banking Services
AURIGROW	Machinery, Equipment & Components
AURIONPRO	Software & IT Services
AUROPHARMA	Pharmaceuticals
AURUM	Real Estate Operations
AURUS	Textiles & Apparel
AUSOMENT	Investment Banking & Investment Services
AUSTENG	Machinery, Equipment & Components
AUTOAXLES	Automobiles & Auto Parts
AUTOIND	Automobiles & Auto Parts
AVADHSUGAR	Food & Tobacco
AVALON	Electronic Equipment & Parts
AVANCE	Software & IT Services
AVANTEL	Communications & Networking
AVANTIFEED	Food & Tobacco
AVG	Freight & Logistics Services
AVL	Specialty Retailers
AVONMORE	Investment Banking & Investment Services
AVROIND	Household Goods
AVTNPL	Food & Tobacco
AWFIS	Real Estate Operations
AWHCL	Professional & Commercial Services
AWL	Food & Tobacco
AXISBANK	Banking Services
AXISCADES	Professional & Commercial Services
AXITA	Textiles & Apparel
AXTEL	Machinery, Equipment & Components
AYE	Banking Services
AYMSYNTEX	Textiles & Apparel
AZAD	Machinery, Equipment & Components
AZADIND	Automobiles & Auto Parts
BAFNAPH	Pharmaceuticals
BAGFILMS	Media & Publishing
BAIDFIN	Banking Services
BAJAJ-AUTO	Automobiles & Auto Parts
BAJAJCON	Personal & Household Products & Services
BAJAJELEC	Household Goods
BAJAJFINSV	Banking Services
BAJAJHCARE	Pharmaceuticals
BAJAJHFL	Banking Services
BAJAJHIND	Food & Tobacco
BAJAJHLDNG	Holding Companies
BAJAJINDEF	Machinery, Equipment & Components
BAJAJST	Machinery, Equipment & Components
BAJEL	Electrical Utilities & IPPs
BAJFINANCE	Banking Services
BALAJEE	Containers & Packaging
BALAJITELE	Media & Publishing
BALAMINES	Chemicals
BALAXI	Pharmaceuticals
BALKRISHNA	Paper & Forest Products
BALKRISIND	Automobiles & Auto Parts
BALMLAWRIE	Consumer Goods Conglomerates
BALPHARMA	Pharmaceuticals
BALRAMCHIN	Food & Tobacco
BALUFORGE	Machinery, Equipment & Components
BANARBEADS	Textiles & Apparel
BANARISUG	Food & Tobacco
BANCOINDIA	Automobiles & Auto Parts
BANDHANBNK	Banking Services
BANG	Textiles & Apparel
BANKA	Professional & Commercial Services
BANKBARODA	Banking Services
BANKINDIA	Banking Services
BANSALWIRE	Metals & Mining
BANSWRAS	Textiles & Apparel
BASF	Chemicals
BASML	Textiles & Apparel
BATAINDIA	Textiles & Apparel
BATLIBOI	Machinery, Equipment & Components
BAYERCROP	Chemicals
BBL	Machinery, Equipment & Components
BBOX	Software & IT Services
BBTC	Food & Tobacco
BBTCL	Containers & Packaging
BCG	Media & Publishing
BCLIND	Food & Tobacco
BCONCEPTS	Textiles & Apparel
BCPL	Transport Infrastructure
BDL	Aerospace & Defense
BEARDSELL	Homebuilding & Construction Supplies
BECTORFOOD	Food & Tobacco
BEDMUTHA	Metals & Mining
BEEKAY	Metals & Mining
BEL	Aerospace & Defense
BELLACASA	Household Goods
BELRISE	Automobiles & Auto Parts
BEML	Machinery, Equipment & Components
BENARAS	Hotels & Entertainment Services
BENGALASM	Holding Companies
BEPL	Chemicals
BERGEPAINT	Chemicals
BESTAGRO	Chemicals
BETA	Pharmaceuticals
BFINVEST	Investment Banking & Investment Services
BFUTILITIE	Construction & Engineering
BGRENERGY	Construction & Engineering
BHAGCHEM	Chemicals
BHAGERIA	Chemicals
BHAGYANGR	Machinery, Equipment & Components
BHANDARI	Textiles & Apparel
BHARATCOAL	Metals & Mining
BHARATFORG	Metals & Mining
BHARATGEAR	Automobiles & Auto Parts
BHARATRAS	Chemicals
BHARATSE	Automobiles & Auto Parts
BHARATWIRE	Metals & Mining
BHARTIARTL	Telecommunications Services
BHARTIHEXA	Telecommunications Services
BHEL	Machinery, Equipment & Components
BI	Containers & Packaging
BIGBLOC	Construction Materials
BIKAJI	Food & Tobacco
BIL	Textiles & Apparel
BILVYAPAR	Holding Companies
BIMETAL	Automobiles & Auto Parts
BIOCON	Biotechnology & Medical Research
BIOFILCHEM	Pharmaceuticals
BIRLACABLE	Machinery, Equipment & Components
BIRLACORPN	Construction Materials
BIRLAMONEY	Investment Banking & Investment Services
BIRLANU	Homebuilding & Construction Supplies
BIRLAPREC	Machinery, Equipment & Components
BLACKBUCK	Software & IT Services
BLACKROSE	Chemicals
BLAL	Holding Companies
BLBLIMITED	Investment Banking & Investment Services
BLEL	Metals & Mining
BLIL	Holding Companies
BLISSGVS	Pharmaceuticals
BLKASHYAP	Construction & Engineering
BLS	Professional & Commercial Services
BLSE	Software & IT Services
BLUECHIP	Investment Banking & Investment Services
BLUECLOUDS	Software & IT Services
BLUECOAST	Hotels & Entertainment Services
BLUEDART	Freight & Logistics Services
BLUEJET	Pharmaceuticals
BLUESTARCO	Machinery, Equipment & Components
BLUESTONE	Textiles & Apparel
BLUSPRING	Professional & Commercial Services
BMWVENTLTD	Metals & Mining
BNAGROCHEM	Food & Tobacco
BNALTD	Food & Tobacco
BODALCHEM	Chemicals
BOHRAIND	Chemicals
BOMDYEING	Textiles & Apparel
BONLON	Metals & Mining
BORANA	Textiles & Apparel
BOROLTD	Household Goods
BORORENEW	Renewable Energy
BOROSCI	Healthcare Equipment & Supplies
BOSCH-HCIL	Household Goods
BOSCHLTD	Automobiles & Auto Parts
BPCL	Oil & Gas
BPL	Computers, Phones & Household Electronics
BPLPHARMA	Pharmaceuticals
BRAHMINFRA	Construction & Engineering
BRIGADE	Real Estate Operations
BRIGHOTEL	Hotels & Entertainment Services
BRIGHTBR	Chemicals
BRITANNIA	Food & Tobacco
BRNL	Construction & Engineering
BROOKS	Pharmaceuticals
BSE	Investment Banking & Investment Services
BSHSL	Food & Tobacco
BSL	Textiles & Apparel
BSOFT	Software & IT Services
BTML	Media & Publishing
BTTL	Textiles & Apparel
BUILDPRO	Homebuilding & Construction Supplies
BURNPUR	Construction Materials
BUTTERFLY	Household Goods
BVCL	Construction Materials
BYKE	Hotels & Entertainment Services
CALSOFT	Software & IT Services
CAMLINFINE	Chemicals
CAMPUS	Textiles & Apparel
CAMS	Professional & Commercial Services
CANBK	Banking Services
CANFINHOME	Banking Services
CANHLIFE	Insurance
CANTABIL	Textiles & Apparel
CAPACITE	Construction & Engineering
CAPILLARY	Software & IT Services
CAPITALSFB	Banking Services
CAPLIPOINT	Pharmaceuticals
CAPTRUST	Banking Services
CARBORUNIV	Construction Materials
CARERATING	Professional & Commercial Services
CARRARO	Automobiles & Auto Parts
CARTRADE	Software & IT Services
CARYSIL	Homebuilding & Construction Supplies
CASTROLIND	Oil & Gas
CCAVENUE	Financial Technology (Fintech) & Infrastructure
CCCL	Construction & Engineering
CCHHL	Hotels & Entertainment Services
CCL	Food & Tobacco
CDSL	Investment Banking & Investment Services
CEATLTD	Automobiles & Auto Parts
CEIGALL	Construction & Engineering
CEINSYS	Software & IT Services
CELEBRITY	Textiles & Apparel
CELLO	Household Goods
CEMPRO	Construction & Engineering
CENTENKA	Textiles & Apparel
CENTEXT	Metals & Mining
CENTRALBK	Banking Services
CENTRUM	Banking Services
CENTUM	Machinery, Equipment & Components
CENTURYPLY	Paper & Forest Products
CERA	Homebuilding & Construction Supplies
CEREBRAINT	Computers, Phones & Household Electronics
CESC	Electrical Utilities & IPPs
CEWATER	Water Utilities
CFEL	Oil & Gas
CGCL	Banking Services
CGPOWER	Machinery, Equipment & Components
CGVAK	Software & IT Services
CHALET	Hotels & Entertainment Services
CHAMBLFERT	Chemicals
CHEMBOND	Chemicals
CHEMBONDCH	Chemicals
CHEMCON	Chemicals
CHEMCRUX	Pharmaceuticals
CHEMFAB	Chemicals
CHEMPLASTS	Chemicals
CHENNPETRO	Oil & Gas
CHEVIOT	Textiles & Apparel
CHOICEIN	Investment Banking & Investment Services
CHOLAFIN	Banking Services
CHOLAHLDNG	Banking Services
CIEINDIA	Automobiles & Auto Parts
CIFL	Banking Services
CINELINE	Hotels & Entertainment Services
CINEVISTA	Media & Publishing
CIPLA	Pharmaceuticals
CLEAN	Chemicals
CLEANMAX	Electrical Utilities & IPPs
CLEDUCATE	Personal & Household Products & Services
CLSEL	Food & Tobacco
CMLL	Coal
CMPDI	Professional & Business Education
CMRGREEN	Metals & Mining
CMSINFO	Professional & Commercial Services
CNL	Professional & Commercial Services
COALINDIA	Coal
COASTCORP	Food & Tobacco
COCHINSHIP	Machinery, Equipment & Components
COCKERILL	Machinery, Equipment & Components
COFFEEDAY	Hotels & Entertainment Services
COFORGE	Software & IT Services
COHANCE	Pharmaceuticals
COLPAL	Personal & Household Products & Services
COMFINTE	Diversified Industrial Goods Wholesale
COMPEAU	Specialty Retailers
COMPINFO	Integrated Hardware & Software
COMPUSOFT	Software & IT Services
COMSYN	Containers & Packaging
CONCOR	Freight & Logistics Services
CONCORDBIO	Pharmaceuticals
CONFIPET	Oil & Gas
CONSOFINVT	Banking Services
CONTROLPR	Machinery, Equipment & Components
CORALFINAC	Construction & Engineering
CORDELIA	Passenger Transportation Services
CORDSCABLE	Machinery, Equipment & Components
COROMANDEL	Chemicals
CORONA	Pharmaceuticals
COSMOFIRST	Containers & Packaging
COUNCODOS	Construction & Engineering
CPCAP	Miscellaneous Educational Service Providers
CPEDU	Miscellaneous Educational Service Providers
CPL	Machinery, Equipment & Components
CPPLUS	Professional & Commercial Services
CRAFTSMAN	Machinery, Equipment & Components
CRAMC	Investment Banking & Investment Services
CRAVATEX	Textiles & Apparel
CREATIVEYE	Media & Publishing
CREDITACC	Banking Services
CREST	Investment Banking & Investment Services
CRISIL	Professional & Commercial Services
CRIZAC	Miscellaneous Educational Service Providers
CROMPTON	Household Goods
CROWN	Professional & Commercial Services
CRSL	Software & IT Services
CSBBANK	Banking Services
CSLFINANCE	Banking Services
CSM	Software & IT Services
CTE	Software & IT Services
CUB	Banking Services
CUBEXTUB	Metals & Mining
CUMMINSIND	Automobiles & Auto Parts
CUPID	Personal & Household Products & Services
CURAA	Software & IT Services
CYBERMEDIA	Media & Publishing
CYBERTECH	Software & IT Services
CYIENT	Software & IT Services
CYIENTDLM	Machinery, Equipment & Components
DABUR	Personal & Household Products & Services
DAICHI	Chemicals
DALBHARAT	Construction Materials
DALMIASUG	Food & Tobacco
DAMCAPITAL	Investment Banking & Investment Services
DAMODARIND	Textiles & Apparel
DANGEE	Food & Tobacco
DATAMATICS	Software & IT Services
DATAPATTNS	Aerospace & Defense
DAVANGERE	Food & Tobacco
DBCORP	Media & Publishing
DBEIL	Construction & Engineering
DBL	Construction & Engineering
DBOL	Food & Tobacco
DBREALTY	Real Estate Operations
DBSTOCKBRO	Investment Banking & Investment Services
DCAL	Pharmaceuticals
DCBBANK	Banking Services
DCI	Communications & Networking
DCM	Metals & Mining
DCMFINSERV	Banking Services
DCMNVL	Textiles & Apparel
DCMSHRIRAM	Chemicals
DCMSIL	Textiles & Apparel
DCMSRIND	Food & Tobacco
DCW	Chemicals
DCXINDIA	Aerospace & Defense
DDEVPLSTIK	Chemicals
DECCANCE	Construction Materials
DECNGOLD	Metals & Mining
DEEDEV	Homebuilding & Construction Supplies
DEEP	Chemicals
DEEPAKFERT	Chemicals
DEEPAKNTR	Chemicals
DEEPINDS	Oil & Gas Related Equipment and Services
DELHIVERY	Freight & Logistics Services
DELPHIFX	Investment Banking & Investment Services
DELTACORP	Hotels & Entertainment Services
DELTAMAGNT	Machinery, Equipment & Components
DEN	Media & Publishing
DENORA	Machinery, Equipment & Components
DENTA	Construction & Engineering
DEVIT	Software & IT Services
DEVX	Professional & Commercial Services
DEVYANI	Hotels & Entertainment Services
DGCONTENT	Media & Publishing
DHAMPURSUG	Food & Tobacco
DHANBANK	Banking Services
DHANUKA	Chemicals
DHARAN	Real Estate Operations
DHARMAJ	Chemicals
DHATRE	Metals & Mining
DHOOTTRANS	Machinery, Equipment & Components
DHRUV	Construction & Engineering
DHUNINV	Chemicals
DIACABS	Machinery, Equipment & Components
DIAMINESQ	Chemicals
DIAMONDYD	Food & Tobacco
DICIND	Chemicals
DIFFNKG	Machinery, Equipment & Components
DIGIDRIVE	Software & IT Services
DIGISPICE	Professional & Commercial Services
DIGITIDE	Software & IT Services
DIGJAMLMTD	Textiles & Apparel
DISAQ	Machinery, Equipment & Components
DISHTV	Media & Publishing
DIVGIITTS	Automobiles & Auto Parts
DIVISLAB	Pharmaceuticals
DIXON	Computers, Phones & Household Electronics
DJML	Professional & Commercial Services
DLF	Real Estate Operations
DLINKINDIA	Communications & Networking
DMART	Food & Drug Retailing
DMCC	Chemicals
DNAMEDIA	Media & Publishing
DODLA	Food & Tobacco
DOLATALGO	Investment Banking & Investment Services
DOLLAR	Textiles & Apparel
DOLPHIN	Oil & Gas Related Equipment and Services
DOMS	Professional & Commercial Services
DONEAR	Textiles & Apparel
DPABHUSHAN	Specialty Retailers
DPWIRES	Metals & Mining
DRAGARWQ	Healthcare Providers & Services
DRCSYSTEMS	Software & IT Services
DREAMFOLKS	Transport Infrastructure
DREDGECORP	Transport Infrastructure
DRREDDY	Pharmaceuticals
DSFCL	Chemicals
DSSL	Software & IT Services
DTIL	Food & Tobacco
DUCON	Software & IT Services
DVL	Chemicals
DWARKESH	Food & Tobacco
DYCL	Machinery, Equipment & Components
DYNAMATECH	Automobiles & Auto Parts
DYNPRO	Chemicals
E2E	Software & IT Services
EASEMYTRIP	Hotels & Entertainment Services
EASTSILK	Textiles & Apparel
EASTWEST	Freight & Logistics Services
EBGNG	Computers, Phones & Household Electronics
EBIX	Leisure Products
ECLERX	Professional & Commercial Services
ECORECO	Professional & Commercial Services
ECOSMOBLTY	Passenger Transportation Services
EDELWEISS	Investment Banking & Investment Services
EFCIL	Real Estate Operations
EICHERMOT	Automobiles & Auto Parts
EIDPARRY	Chemicals
EIEL	Water Utilities
EIFFL	Food & Tobacco
EIHAHOTELS	Hotels & Entertainment Services
EIHOTEL	Hotels & Entertainment Services
EIMCOELECO	Metals & Mining
EKC	Machinery, Equipment & Components
EKI	Professional & Commercial Services
ELANTAS	Chemicals
ELCIDIN	Investment Banking & Investment Services
ELDEHSG	Real Estate Operations
ELECON	Machinery, Equipment & Components
ELECTCAST	Metals & Mining
ELECTHERM	Metals & Mining
ELGIEQUIP	Machinery, Equipment & Components
ELGIRUBCO	Automobiles & Auto Parts
ELIN	Machinery, Equipment & Components
ELITECON	Food & Tobacco
ELLEN	Renewable Energy
ELPROINTL	Real Estate Operations
EMAMILTD	Real Estate Operations
EMAMIPAP	Paper & Forest Products
EMAMIREAL	Real Estate Operations
EMBDL	Real Estate Operations
EMCURE	Pharmaceuticals
EMIL	Specialty Retailers
EMKAY	Investment Banking & Investment Services
EMMBI	Containers & Packaging
EMMVEE	Renewable Energy
EMPIND	Food & Tobacco
EMPOWER	Computers, Phones & Household Electronics
EMSLIMITED	Construction & Engineering
EMUDHRA	Software & IT Services
ENDURANCE	Automobiles & Auto Parts
ENERGYDEV	Electrical Utilities & IPPs
ENGINERSIN	Construction & Engineering
ENIL	Media & Publishing
ENKEIWHEL	Metals & Mining
ENRIN	Electrical Utilities & IPPs
ENTERO	Healthcare Equipment & Supplies
EPACK	Household Goods
EPACKPEB	Construction & Engineering
EPIGRAL	Chemicals
EPL	Containers & Packaging
EQUIPPP	Software & IT Services
EQUITASBNK	Banking Services
ERIS	Pharmaceuticals
ESABINDIA	Machinery, Equipment & Components
ESAFSFB	Banking Services
ESCORTS	Machinery, Equipment & Components
ESSARSHPNG	Freight & Logistics Services
ESSENTIA	Textiles & Apparel
ESTER	Chemicals
ETERNAL	Software & IT Services
ETHOSLTD	Specialty Retailers
EUREKAFORB	Professional & Commercial Services
EUROBOND	Metals & Mining
EUROPRATIK	Specialty Retailers
EUROTEXIND	Textiles & Apparel
EVEREADY	Machinery, Equipment & Components
EVERESTIND	Homebuilding & Construction Supplies
EXCELINDUS	Chemicals
EXCELSOFT	Software & IT Services
EXICOM	Machinery, Equipment & Components
EXIDEIND	Automobiles & Auto Parts
EXPLEOSOL	Software & IT Services
EXXARO	Homebuilding & Construction Supplies
FABTECH	Pharmaceuticals
FACT	Chemicals
FAIRCHEMOR	Chemicals
FAZE3Q	Household Goods
FCL	Chemicals
FCSSOFT	Software & IT Services
FDC	Pharmaceuticals
FEDDERSHOL	Banking Services
FEDERALBNK	Banking Services
FEDFINA	Banking Services
FEL	Diversified Retail
FELDVR	Diversified Retail
FERMENTA	Pharmaceuticals
FIBERWEB	Textiles & Apparel
FIEMIND	Automobiles & Auto Parts
FILATEX	Textiles & Apparel
FILATFASH	Textiles & Apparel
FINCABLES	Machinery, Equipment & Components
FINEORG	Chemicals
FINKURVE	Banking Services
FINOPB	Banking Services
FINPIPE	Homebuilding & Construction Supplies
FIRSTCRY	Specialty Retailers
FISCHER	Healthcare Equipment & Supplies
FIVESTAR	Banking Services
FLAIR	Professional & Commercial Services
FLEXITUFF	Containers & Packaging
FLFL	Specialty Retailers
FLUOROCHEM	Chemicals
FMGOETZE	Automobiles & Auto Parts
FMNL	Real Estate Operations
FOCUS	Homebuilding & Construction Supplies
FOODSIN	Food & Tobacco
FORCEMOT	Automobiles & Auto Parts
FORTIS	Healthcare Providers & Services
FOSECOIND	Chemicals
FRACTAL	Software & IT Services
FREDUN	Pharmaceuticals
FRONTSP	Machinery, Equipment & Components
FSL	Professional & Commercial Services
FUSION	Banking Services
GABRIEL	Automobiles & Auto Parts
GAEL	Food & Tobacco
GAIL	Natural Gas Utilities
GALAPREC	Machinery, Equipment & Components
GALAXYSURF	Chemicals
GALLANTT	Metals & Mining
GANDHAR	Oil & Gas
GANDHITUBE	Metals & Mining
GANECOS	Textiles & Apparel
GANESHBE	Chemicals
GANESHCP	Food & Tobacco
GANESHHOU	Real Estate Operations
GANGAFORGE	Metals & Mining
GANGESSECU	Investment Banking & Investment Services
GARFIBRES	Textiles & Apparel
GARUDA	Construction & Engineering
GATECH	Professional & Commercial Services
GATECHDVR	Professional & Commercial Services
GATEWAY	Freight & Logistics Services
GAUDIUMIVF	Healthcare Providers & Services
GAYAHWS	Construction & Engineering
GAYAPROJ	Construction & Engineering
GCSL	Investment Banking & Investment Services
GEECEE	Real Estate Operations
GEEKAYWIRE	Machinery, Equipment & Components
GEMAROMA	Chemicals
GENCON	Construction & Engineering
GENESYS	Software & IT Services
GENUSPAPER	Paper & Forest Products
GENUSPOWER	Machinery, Equipment & Components
GEOJITFSL	Investment Banking & Investment Services
GESHIP	Oil & Gas Related Equipment and Services
GFLLIMITED	Hotels & Entertainment Services
GHCL	Chemicals
GHCLTEXTIL	Textiles & Apparel
GICHSGFIN	Banking Services
GICL	Freight & Logistics Services
GICRE	Insurance
GILLANDERS	Textiles & Apparel
GILLETTE	Personal & Household Products & Services
GINNIFILA	Textiles & Apparel
GIPCL	Electrical Utilities & IPPs
GKB	Healthcare Equipment & Supplies
GKENERGY	Construction & Engineering
GKSL	Healthcare Providers & Services
GKWLIMITED	Real Estate Operations
GLAND	Pharmaceuticals
GLAXO	Pharmaceuticals
GLENMARK	Pharmaceuticals
GLFL	Holding Companies
GLOBAL	Professional & Business Education
GLOBALE	Textiles & Apparel
GLOBALVECT	Oil & Gas Related Equipment and Services
GLOBE	Textiles & Apparel
GLOBECIVIL	Construction & Engineering
GLOBUSSPR	Beverages
GLOSTERLTD	Textiles & Apparel
GLOTTIS	Freight & Logistics Services
GMBREW	Beverages
GMDCLTD	Coal
GMMPFAUDLR	Machinery, Equipment & Components
GMRAIRPORT	Transport Infrastructure
GMRP&UI	Electrical Utilities & IPPs
GNA	Automobiles & Auto Parts
GNFC	Chemicals
GNRL	Oil & Gas
GOACARBON	Oil & Gas
GOCLCORP	Chemicals
GOCOLORS	Specialty Retailers
GODAVARIB	Chemicals
GODFRYPHLP	Food & Tobacco
GODIGIT	Insurance
GODREJAGRO	Food & Tobacco
GODREJCP	Personal & Household Products & Services
GODREJIND	Consumer Goods Conglomerates
GODREJPROP	Real Estate Operations
GOKEX	Textiles & Apparel
GOKUL	Food & Tobacco
GOKULAGRO	Food & Tobacco
GOLDENTOBC	Food & Tobacco
GOLDIAM	Textiles & Apparel
GOLDTECH	Software & IT Services
GOODLUCK	Metals & Mining
GOODYEAR	Automobiles & Auto Parts
GOPAL	Food & Tobacco
GOYALALUM	Metals & Mining
GPIL	Metals & Mining
GPPL	Transport Infrastructure
GPTHEALTH	Healthcare Providers & Services
GPTINFRA	Construction & Engineering
GRADIENTE	Media & Publishing
GRANDOAK	Professional & Commercial Services
GRANULES	Pharmaceuticals
GRAPHITE	Machinery, Equipment & Components
GRASIM	Construction Materials
GRAUWEIL	Chemicals
GRAVISSHO	Hotels & Entertainment Services
GRAVITA	Metals & Mining
GREAVESCOT	Machinery, Equipment & Components
GREENLAM	Paper & Forest Products
GREENPANEL	Paper & Forest Products
GREENPLY	Paper & Forest Products
GREENPOWER	Electrical Utilities & IPPs
GRINDWELL	Machinery, Equipment & Components
GRINFRA	Construction & Engineering
GRMOVER	Food & Tobacco
GROBTEA	Food & Tobacco
GROWW	Financial Technology (Fintech) & Infrastructure
GRPLTD	Automobiles & Auto Parts
GRSE	Aerospace & Defense
GRWRHITECH	Chemicals
GSFC	Chemicals
GSLSU	Homebuilding & Construction Supplies
GSPCROP	Chemicals
GSS	Software & IT Services
GTECJAINX	Software & IT Services
GTL	Telecommunications Services
GTLINFRA	Telecommunications Services
GTPL	Media & Publishing
GUFICBIO	Pharmaceuticals
GUJALKALI	Chemicals
GUJAPOLLO	Metals & Mining
GUJENERGY	Natural Gas Utilities
GUJGASLTD	Natural Gas Utilities
GUJRAFFIA	Chemicals
GUJTHEM	Pharmaceuticals
GULFOILLUB	Oil & Gas
GULFPETRO	Oil & Gas
GULPOLY	Chemicals
GVKPIL	Electrical Utilities & IPPs
GVPIL	Construction & Engineering
GVPTECH	Software & IT Services
GVT&D	Machinery, Equipment & Components
GYFTR	Banking Services
HAL	Aerospace & Defense
HALDER	Food & Tobacco
HALDYNGL	Containers & Packaging
HALEOSLABS	Pharmaceuticals
HAMPTON	Real Estate Operations
HAPPSTMNDS	Software & IT Services
HAPPYFORGE	Automobiles & Auto Parts
HARDWYN	Metals & Mining
HARIOMPIPE	Metals & Mining
HARRMALAYA	Food & Tobacco
HARSHA	Machinery, Equipment & Components
HATHWAY	Media & Publishing
HATSUN	Food & Tobacco
HAVELLS	Machinery, Equipment & Components
HAVISHA	Hotels & Entertainment Services
HAWKINCOOK	Household Goods
HAZOOR	Construction & Engineering
HBESD	Hotels & Entertainment Services
HBLENGINE	Machinery, Equipment & Components
HBPOR	Investment Banking & Investment Services
HBSL	Investment Banking & Investment Services
HCC	Construction & Engineering
HCG	Healthcare Providers & Services
HCL-INSYS	Communications & Networking
HCLTECH	Software & IT Services
HDBFS	Banking Services
HDFCAMC	Investment Banking & Investment Services
HDFCBANK	Banking Services
HDFCLIFE	Insurance
HDIL	Real Estate Operations
HEADSUP	Specialty Retailers
HEALTHX	Software & IT Services
HECPROJECT	Construction & Engineering
HEG	Machinery, Equipment & Components
HEIDELBERG	Construction Materials
HEMIPROP	Real Estate Operations
HERANBA	Chemicals
HERITGFOOD	Food & Tobacco
HEROMOTOCO	Automobiles & Auto Parts
HESTERBIO	Pharmaceuticals
HEXAGON	Electronic Equipment & Parts
HEXATRADEX	Diversified Industrial Goods Wholesale
HEXT	Software & IT Services
HFCL	Communications & Networking
HGINFRA	Construction & Engineering
HGM	Software & IT Services
HGS	Software & IT Services
HIKAL	Pharmaceuticals
HILINFRA	Construction & Engineering
HILTON	Metals & Mining
HIMATSEIDE	Textiles & Apparel
HINDADH	Containers & Packaging
HINDALCO	Metals & Mining
HINDALUMI	Electrical Utilities & IPPs
HINDCOMPOS	Automobiles & Auto Parts
HINDCON	Chemicals
HINDCOPPER	Metals & Mining
HINDOILEXP	Oil & Gas
HINDPETRO	Oil & Gas
HINDUNILVR	Personal & Household Products & Services
HINDWAREAP	Homebuilding & Construction Supplies
HINDZINC	Metals & Mining
HIRECT	Machinery, Equipment & Components
HISARMETAL	Metals & Mining
HITECH	Metals & Mining
HITECHCORP	Containers & Packaging
HITECHGEAR	Automobiles & Auto Parts
HLEGLAS	Machinery, Equipment & Components
HLVLTD	Hotels & Entertainment Services
HMAAGRO	Food & Drug Retailing
HMT	Machinery, Equipment & Components
HMVL	Media & Publishing
HNDFDS	Food & Tobacco
HOMEFIRST	Banking Services
HONASA	Specialty Retailers
HONAUT	Electronic Equipment & Parts
HONDAPOWER	Machinery, Equipment & Components
HPAL	Chemicals
HPIL	Chemicals
HPL	Machinery, Equipment & Components
HRYNSHP	Professional & Commercial Services
HSCL	Chemicals
HTMEDIA	Media & Publishing
HUBTOWN	Real Estate Operations
HUDCO	Banking Services
HUHTAMAKI	Containers & Packaging
HYBRIDFIN	Professional & Commercial Services
HYUNDAI	Automobiles & Auto Parts
IBULLSLTD	Software & IT Services
ICDSLTD	Real Estate Operations
ICEMAKE	Machinery, Equipment & Components
ICICIAMC	Investment Banking & Investment Services
ICICIBANK	Banking Services
ICICIGI	Insurance
ICICIPRULI	Insurance
ICIL	Textiles & Apparel
ICRA	Professional & Commercial Services
IDBI	Banking Services
IDEA	Telecommunications Services
IDEAFORGE	Aerospace & Defense
IDFCFIRSTB	Banking Services
IEX	Investment Banking & Investment Services
IFBAGRO	Beverages
IFBIND	Household Goods
IFCI	Banking Services
IFGLEXPOR	Construction Materials
IGARASHI	Automobiles & Auto Parts
IGCL	Chemicals
IGIL	Professional & Commercial Services
IGL	Natural Gas Utilities
IGPL	Chemicals
IIFL	Banking Services
IIFLCAPS	Investment Banking & Investment Services
IITL	Investment Banking & Investment Services
IKIO	Machinery, Equipment & Components
IKS	Software & IT Services
IL&FSENGG	Construction & Engineering
IL&FSTRANS	Construction & Engineering
IMAGICAA	Hotels & Entertainment Services
IMFA	Metals & Mining
IMPAL	Automobiles & Auto Parts
INA	Renewable Energy
INCREDIBLE	Metals & Mining
INDBANK	Investment Banking & Investment Services
INDGN	Professional & Commercial Services
INDHOTEL	Hotels & Entertainment Services
INDIACEM	Construction Materials
INDIAGLYCO	Chemicals
INDIAMART	Software & IT Services
INDIANB	Banking Services
INDIANCARD	Machinery, Equipment & Components
INDIANHUME	Construction & Engineering
INDIASHLTR	Banking Services
INDIGO	Passenger Transportation Services
INDIGOPNTS	Chemicals
INDIQUBE	Real Estate Operations
INDNIPPON	Automobiles & Auto Parts
INDOAMIN	Chemicals
INDOBORAX	Chemicals
INDOCO	Pharmaceuticals
INDOFARM	Machinery, Equipment & Components
INDOKEM	Chemicals
INDOMIM	Machinery, Equipment & Components
INDORAMA	Textiles & Apparel
INDOSTAR	Banking Services
INDOTECH	Machinery, Equipment & Components
INDOTHAI	Investment Banking & Investment Services
INDOUS	Biotechnology & Medical Research
INDOWIND	Electrical Utilities & IPPs
INDPRUD	Chemicals
INDRAMEDCO	Healthcare Providers & Services
INDSWFTLAB	Pharmaceuticals
INDTERRAIN	Textiles & Apparel
INDUSINDBK	Banking Services
INDUSTOWER	Telecommunications Services
INFOBEAN	Software & IT Services
INFOMEDIA	Holding Companies
INFY	Software & IT Services
INGERRAND	Machinery, Equipment & Components
INNOVACAP	Pharmaceuticals
INNOVANA	Software & IT Services
INNOVISION	Professional & Commercial Services
INOXGREEN	Construction & Engineering
INOXINDIA	Machinery, Equipment & Components
INOXWIND	Renewable Energy
INSECTICID	Chemicals
INSPIRISYS	Software & IT Services
INTELLECT	Financial Technology (Fintech) & Infrastructure
INTENTECH	Software & IT Services
INTERARCH	Construction & Engineering
INTLCONV	Machinery, Equipment & Components
INVENTURE	Investment Banking & Investment Services
INVPRECQ	Metals & Mining
IOB	Banking Services
IOC	Oil & Gas
IOLCP	Pharmaceuticals
IONEXCHANG	Professional & Commercial Services
IPCALAB	Pharmaceuticals
IPL	Chemicals
IPRINGLTD	Automobiles & Auto Parts
IRB	Construction & Engineering
IRCON	Construction & Engineering
IRCTC	Passenger Transportation Services
IREDA	Banking Services
IRFC	Banking Services
IRIS	Software & IT Services
IRISDOREME	Textiles & Apparel
IRMENERGY	Natural Gas Utilities
ISFT	Software & IT Services
ISGEC	Machinery, Equipment & Components
ISHANCH	Chemicals
ISTLTD	Automobiles & Auto Parts
ITC	Hotels & Entertainment Services
ITCHOTELS	Hotels & Entertainment Services
ITDC	Hotels & Entertainment Services
ITI	Communications & Networking
ITL	Machinery, Equipment & Components
IVALUE	Software & IT Services
IVC	Investment Banking & Investment Services
IVP	Chemicals
IWP	Banking Services
IXIGO	Hotels & Entertainment Services
IZMO	Software & IT Services
J&KBANK	Banking Services
JAGRAN	Media & Publishing
JAGSNPHARM	Pharmaceuticals
JAIBALAJI	Metals & Mining
JAICORPLTD	Containers & Packaging
JAINREC	Metals & Mining
JAIPURKURT	Textiles & Apparel
JAMNAAUTO	Automobiles & Auto Parts
JARO	School, College & University
JASH	Machinery, Equipment & Components
JAYAGROGN	Food & Tobacco
JAYBARMARU	Automobiles & Auto Parts
JAYKAY	Machinery, Equipment & Components
JAYNECOIND	Metals & Mining
JAYSREETEA	Food & Tobacco
JBCHEPHARM	Pharmaceuticals
JBMA	Automobiles & Auto Parts
JENBURPH	Pharmaceuticals
JETFREIGHT	Freight & Logistics Services
JGCHEM	Chemicals
JHS	Personal & Household Products & Services
JINDALPHOT	Investment Banking & Investment Services
JINDALPOLY	Containers & Packaging
JINDALSAW	Metals & Mining
JINDALSTEL	Metals & Mining
JINDRILL	Oil & Gas Related Equipment and Services
JINDWORLD	Textiles & Apparel
JIOFIN	Banking Services
JISLDVREQS	Machinery, Equipment & Components
JISLJALEQS	Machinery, Equipment & Components
JITFINFRA	Consumer Goods Conglomerates
JKCEMENT	Construction Materials
JKIL	Construction & Engineering
JKIPL	Metals & Mining
JKLAKSHMI	Construction Materials
JKPAPER	Paper & Forest Products
JKTYRE	Automobiles & Auto Parts
JLHL	Healthcare Providers & Services
JMA	Automobiles & Auto Parts
JMFINANCIL	Investment Banking & Investment Services
JNKINDIA	Machinery, Equipment & Components
JNPR	Electrical Utilities & IPPs
JOCIL	Chemicals
JPOLYINVST	Investment Banking & Investment Services
JPPOWER	Electrical Utilities & IPPs
JSFB	Banking Services
JSL	Metals & Mining
JSLL	Pharmaceuticals
JSWCEMENT	Construction Materials
JSWDULUX	Chemicals
JSWENERGY	Electrical Utilities & IPPs
JSWHL	Investment Banking & Investment Services
JSWINFRA	Transport Infrastructure
JSWSTEEL	Metals & Mining
JTEKTINDIA	Automobiles & Auto Parts
JTLIND	Metals & Mining
JUBLCPL	Chemicals
JUBLFOOD	Hotels & Entertainment Services
JUBLINGREA	Chemicals
JUBLPHARMA	Pharmaceuticals
JUNIPER	Hotels & Entertainment Services
JUSTDIAL	Software & IT Services
JWL	Machinery, Equipment & Components
JYOTHYLAB	Personal & Household Products & Services
JYOTICNC	Machinery, Equipment & Components
JYOTIRES	Chemicals
JYOTISTRUC	Construction & Engineering
KABRAEXTRU	Machinery, Equipment & Components
KAJARIACER	Homebuilding & Construction Supplies
KAKATCEM	Construction Materials
KALAMANDIR	Specialty Retailers
KALPATARU	Homebuilding & Construction Supplies
KALYANIFRG	Metals & Mining
KALYANKJIL	Specialty Retailers
KAMAHOLD	Chemicals
KAMANWALA	Real Estate Operations
KAMATHOTEL	Hotels & Entertainment Services
KAMDHENU	Metals & Mining
KAMOPAINTS	Chemicals
KANANIIND	Textiles & Apparel
KANCHI	Chemicals
KANCOTEA	Food & Tobacco
KANORICHEM	Chemicals
KANPRPLA	Containers & Packaging
KANSAINER	Chemicals
KAPSTON	Professional & Commercial Services
KARMAENG	Electrical Utilities & IPPs
KARURVYSYA	Banking Services
KAUSHALYA	Construction & Engineering
KAVDEFENCE	Communications & Networking
KAYA	Personal & Household Products & Services
KAYNES	Electronic Equipment & Parts
KCP	Construction Materials
KCPSUGIND	Food & Tobacco
KDDL	Textiles & Apparel
KEC	Construction & Engineering
KECL	Machinery, Equipment & Components
KEEPLEARN	Software & IT Services
KEI	Machinery, Equipment & Components
KELLTONTEC	Software & IT Services
KENNAMET	Machinery, Equipment & Components
KERNEX	Electronic Equipment & Parts
KESORAMIND	Chemicals
KEYFINSERV	Investment Banking & Investment Services
KFINTECH	Financial Technology (Fintech) & Infrastructure
KHADIM	Specialty Retailers
KHAICHEM	Household Goods
KHAITANLTD	Household Goods
KHANDSE	Investment Banking & Investment Services
KICL	Investment Banking & Investment Services
KILITCH	Pharmaceuticals
KIMS	Healthcare Providers & Services
KINGFA	Chemicals
KIOCL	Metals & Mining
KIRANVYPAR	Banking Services
KIRIINDUS	Chemicals
KIRLFER	Metals & Mining
KIRLOSBROS	Machinery, Equipment & Components
KIRLOSENG	Machinery, Equipment & Components
KIRLOSIND	Metals & Mining
KIRLPNU	Machinery, Equipment & Components
KISSHT	Banking Services
KITEX	Textiles & Apparel
KJMCFIN	Banking Services
KKCL	Textiles & Apparel
KLBRENG-B	Machinery, Equipment & Components
KMCSHIL	Healthcare Providers & Services
KMEW	Machinery, Equipment & Components
KMSUGAR	Food & Tobacco
KNACK	Containers & Packaging
KNAGRI	Food & Tobacco
KNRCON	Construction & Engineering
KOHINOOR	Food & Tobacco
KOKUYOCMLN	Professional & Commercial Services
KOLTEPATIL	Real Estate Operations
KOPRAN	Pharmaceuticals
KOTAKBANK	Banking Services
KOTARISUG	Food & Tobacco
KOTHARIPET	Chemicals
KOTHARIPRO	Diversified Industrial Goods Wholesale
KOTIC	Textiles & Apparel
KOTYARK	Oil & Gas
KOVAI	Healthcare Providers & Services
KPEL	Construction & Engineering
KPIGREEN	Electrical Utilities & IPPs
KPIL	Construction & Engineering
KPITTECH	Software & IT Services
KPL	Pharmaceuticals
KPRMILL	Textiles & Apparel
KRBL	Food & Tobacco
KREBSBIO	Pharmaceuticals
KRIDHANINF	Metals & Mining
KRISHANA	Chemicals
KRISHIVAL	Food & Tobacco
KRISHNADEF	Metals & Mining
KRITI	Homebuilding & Construction Supplies
KRITIKA	Metals & Mining
KRITINUT	Food & Tobacco
KRN	Machinery, Equipment & Components
KRONOX	Chemicals
KROSS	Automobiles & Auto Parts
KRSNAA	Healthcare Providers & Services
KRYSTAL	Professional & Commercial Services
KSB	Machinery, Equipment & Components
KSCL	Food & Tobacco
KSE	Food & Tobacco
KSHINTL	Machinery, Equipment & Components
KSHITIJPOL	Chemicals
KSL	Metals & Mining
KSOLVES	Software & IT Services
KSR	Textiles & Apparel
KTKBANK	Banking Services
KUANTUM	Paper & Forest Products
KUSUMGAR	Textiles & Apparel
KWIL	Food & Tobacco
LADDERUP	Investment Banking & Investment Services
LAGNAM	Textiles & Apparel
LAHOTIOV	Textiles & Apparel
LAKSHMIMIL	Textiles & Apparel
LAL	Textiles & Apparel
LALPATHLAB	Healthcare Providers & Services
LAMBODHARA	Textiles & Apparel
LANCER	Freight & Logistics Services
LANCORHOL	Real Estate Operations
LANDMARK	Specialty Retailers
LANDSMILL	Construction & Engineering
LAOPALA	Household Goods
LASA	Pharmaceuticals
LASERPOWER	Machinery, Equipment & Components
LATENTVIEW	Software & IT Services
LATTEYS	Machinery, Equipment & Components
LAURUSLABS	Pharmaceuticals
LAXMICOT	Textiles & Apparel
LAXMIDENTL	Healthcare Equipment & Supplies
LAXMIINDIA	Banking Services
LCCINFOTEC	Software & IT Services
LCL	Machinery, Equipment & Components
LEAPIND	Professional & Commercial Services
LEENEE	Software & IT Services
LEMERITE	Textiles & Apparel
LEMONTREE	Hotels & Entertainment Services
LENSKART	Healthcare Equipment & Supplies
LEXUS	Homebuilding & Construction Supplies
LFIC	Banking Services
LGBBROSLTD	Automobiles & Auto Parts
LGEINDIA	Household Goods
LGHL	Textiles & Apparel
LIBAS	Specialty Retailers
LIBERTSHOE	Textiles & Apparel
LICHSGFIN	Banking Services
LICI	Insurance
LIKHITHA	Construction & Engineering
LINC	Professional & Commercial Services
LINCOLN	Pharmaceuticals
LINDEINDIA	Chemicals
LKPSEC	Investment Banking & Investment Services
LLOYDSENGG	Machinery, Equipment & Components
LLOYDSENT	Metals & Mining
LLOYDSME	Metals & Mining
LMW	Machinery, Equipment & Components
LODHA	Real Estate Operations
LOKESHMACH	Machinery, Equipment & Components
LORDSCHLO	Chemicals
LOTUSCHO	Food & Tobacco
LOTUSDEV	Real Estate Operations
LOTUSEYE	Healthcare Providers & Services
LOVABLE	Textiles & Apparel
LOYALTEX	Textiles & Apparel
LPDC	Specialty Retailers
LT	Construction & Engineering
LTF	Banking Services
LTFOODS	Food & Tobacco
LTM	Software & IT Services
LTTS	Construction & Engineering
LUMAXIND	Automobiles & Auto Parts
LUMAXTECH	Automobiles & Auto Parts
LUPIN	Pharmaceuticals
LUXIND	Textiles & Apparel
LXCHEM	Chemicals
LYKALABS	Pharmaceuticals
LYPSAGEMS	Textiles & Apparel
M&M	Automobiles & Auto Parts
M&MFIN	Banking Services
MAANALU	Metals & Mining
MACPOWER	Machinery, Equipment & Components
MADHAV	Homebuilding & Construction Supplies
MADHAVIPL	Construction & Engineering
MADHUCON	Construction & Engineering
MADRASFERT	Chemicals
MAFATIND	Textiles & Apparel
MAGADSUGAR	Food & Tobacco
MAGNUM	Paper & Forest Products
MAHABANK	Banking Services
MAHAPEXLTD	Banking Services
MAHASTEEL	Metals & Mining
MAHEPC	Machinery, Equipment & Components
MAHESHWARI	Paper & Forest Products
MAHLIFE	Real Estate Operations
MAHLOG	Freight & Logistics Services
MAHSCOOTER	Holding Companies
MAHSEAMLES	Metals & Mining
MAITHANALL	Metals & Mining
MAJESAUT	Professional & Commercial Services
MAKERSL	Pharmaceuticals
MALLCOM	Professional & Commercial Services
MALUPAPER	Paper & Forest Products
MAMATA	Machinery, Equipment & Components
MANAKALUCO	Metals & Mining
MANAKCOAT	Metals & Mining
MANAKSIA	Metals & Mining
MANAKSTEEL	Metals & Mining
MANALIPETC	Chemicals
MANAPPURAM	Banking Services
MANBA	Banking Services
MANBRO	Food & Drug Retailing
MANCREDIT	Banking Services
MANGALAM	Pharmaceuticals
MANGLMCEM	Construction Materials
MANINDS	Metals & Mining
MANINFRA	Construction & Engineering
MANIPALHOS	Healthcare Providers & Services
MANKIND	Pharmaceuticals
MANOMAY	Textiles & Apparel
MANORAMA	Food & Tobacco
MANORG	Chemicals
MANUGRAPH	Machinery, Equipment & Components
MANYAVAR	Specialty Retailers
MAPMYINDIA	Software & IT Services
MARALOVER	Textiles & Apparel
MARATHON	Real Estate Operations
MARICO	Food & Tobacco
MARINE	Machinery, Equipment & Components
MARKOLINES	Transport Infrastructure
MARKSANS	Pharmaceuticals
MARSONS	Machinery, Equipment & Components
MARUTI	Automobiles & Auto Parts
MASFIN	Banking Services
MASKINVEST	Banking Services
MASTEK	Software & IT Services
MASTERTR	Investment Banking & Investment Services
MATRIMONY	Software & IT Services
MAWANASUG	Food & Tobacco
MAXESTATES	Real Estate Operations
MAXHEALTH	Healthcare Providers & Services
MAXIND	Healthcare Providers & Services
MAYURUNIQ	Textiles & Apparel
MAZDA	Machinery, Equipment & Components
MAZDOCK	Aerospace & Defense
MBAPL	Chemicals
MBEL	Construction & Engineering
MBLINFRA	Construction & Engineering
MCCHRLS-B	Real Estate Operations
MCL	Machinery, Equipment & Components
MCLEODRUSS	Food & Tobacco
MCLOUD	Software & IT Services
MCX	Investment Banking & Investment Services
MEDANTA	Healthcare Providers & Services
MEDIASSIST	Healthcare Providers & Services
MEDICAMEQ	Pharmaceuticals
MEDICAPQ	Construction & Engineering
MEDICO	Pharmaceuticals
MEDPLUS	Food & Drug Retailing
MEESHO	Software & IT Services
MEGASTAR	Food & Tobacco
MEIL	Electronic Equipment & Parts
MENNPIS	Automobiles & Auto Parts
MENONBE	Automobiles & Auto Parts
MEP	Transport Infrastructure
MERCANTILE	Real Estate Operations
MERCURYEV	Automobiles & Auto Parts
METROBRAND	Specialty Retailers
METROGLOBL	Diversified Industrial Goods Wholesale
METROPOLIS	Healthcare Providers & Services
MFML	Textiles & Apparel
MFSL	Insurance
MGEL	Food & Tobacco
MGL	Natural Gas Utilities
MHLXMIRU	Textiles & Apparel
MHRIL	Hotels & Entertainment Services
MICEL	Semiconductors & Semiconductor Equipment
MIDHANI	Metals & Mining
MIDWESTLTD	Construction Materials
MIIL	Homebuilding & Construction Supplies
MILKYMIST	Food & Tobacco
MINALIND	Textiles & Apparel
MINDACORP	Automobiles & Auto Parts
MINDTECK	Software & IT Services
MIRZAINT	Textiles & Apparel
MITCON	Construction & Engineering
MITTAL	Textiles & Apparel
MKEXIM	Textiles & Apparel
MKPL	Food & Tobacco
MLKFOOD	Food & Tobacco
MMFL	Metals & Mining
MMP	Metals & Mining
MMTC	Metals & Mining
MMWL	Software & IT Services
MOBIKWIK	Professional & Commercial Services
MODINATUR	Food & Tobacco
MODIRUBBER	Hotels & Entertainment Services
MODIS	Homebuilding & Construction Supplies
MODISONLTD	Metals & Mining
MODTHREAD	Textiles & Apparel
MOHITE	Textiles & Apparel
MOHITIND	Textiles & Apparel
MOIL	Metals & Mining
MOKSH	Textiles & Apparel
MOL	Chemicals
MOLBIO	Healthcare Equipment & Supplies
MOLDTECH	Construction & Engineering
MOLDTKPAC	Containers & Packaging
MONARCH	Investment Banking & Investment Services
MONEYBOXX	Banking Services
MONTECARLO	Textiles & Apparel
MORARJEE	Textiles & Apparel
MOREPENLAB	Pharmaceuticals
MOSCHIP	Semiconductors & Semiconductor Equipment
MOTHERSON	Automobiles & Auto Parts
MOTILALOFS	Investment Banking & Investment Services
MOTISONS	Specialty Retailers
MOTOGENFIN	Real Estate Operations
MPDL	Real Estate Operations
MPHASIS	Software & IT Services
MPSLTD	Media & Publishing
MRF	Automobiles & Auto Parts
MRPL	Oil & Gas
MSL	Food & Tobacco
MSPL	Metals & Mining
MSTCLTD	Software & IT Services
MSUMI	Automobiles & Auto Parts
MTARTECH	Machinery, Equipment & Components
MTEDUCARE	Miscellaneous Educational Service Providers
MTNL	Telecommunications Services
MUFIN	Banking Services
MUFTI	Specialty Retailers
MUKANDLTD	Metals & Mining
MUKESHB	Banking Services
MUKKA	Food & Tobacco
MUKTAARTS	Media & Publishing
MUNJALAU	Automobiles & Auto Parts
MUNJALSHOW	Automobiles & Auto Parts
MURUDCERA	Homebuilding & Construction Supplies
MUTHOOTCAP	Banking Services
MUTHOOTFIN	Banking Services
MUTHOOTMF	Banking Services
MVELECTRO	Machinery, Equipment & Components
MVGJL	Specialty Retailers
MWL	Metals & Mining
MYSORPETRO	Chemicals
NACLIND	Chemicals
NAGREEKCAP	Investment Banking & Investment Services
NAGREEKEXP	Textiles & Apparel
NAHARCAP	Banking Services
NAHARINDUS	Textiles & Apparel
NAHARPOLY	Containers & Packaging
NAHARSPING	Textiles & Apparel
NAM-INDIA	Investment Banking & Investment Services
NARMADA	Food & Tobacco
NATCAPSUQ	Pharmaceuticals
NATCOPHARM	Pharmaceuticals
NATHBIOGEN	Food & Tobacco
NATIONALUM	Metals & Mining
NATIONSTD	Real Estate Operations
NAUKRI	Software & IT Services
NAVA	Consumer Goods Conglomerates
NAVINFLUOR	Chemicals
NAVKARCORP	Freight & Logistics Services
NAVKARURB	Construction & Engineering
NAVNETEDUL	Media & Publishing
NAZARA	Software & IT Services
NBCC	Construction & Engineering
NBIFIN	Investment Banking & Investment Services
NCC	Construction & Engineering
NCLIND	Construction Materials
NDGL	Investment Banking & Investment Services
NDL	Textiles & Apparel
NDLVENTURE	Real Estate Operations
NDRAUTO	Automobiles & Auto Parts
NDTV	Media & Publishing
NEAGI	Food & Tobacco
NECCLTD	Freight & Logistics Services
NECLIFE	Pharmaceuticals
NELCAST	Metals & Mining
NELCO	Communications & Networking
NEOGEN	Chemicals
NEPHROPLUS	Healthcare Providers & Services
NESCO	Real Estate Operations
NESTLEIND	Food & Tobacco
NETWEB	Software & IT Services
NETWORK18	Media & Publishing
NEULANDLAB	Pharmaceuticals
NEWGEN	Software & IT Services
NEXTMEDIA	Media & Publishing
NFL	Chemicals
NGIL	Food & Tobacco
NGLFINE	Pharmaceuticals
NH	Healthcare Providers & Services
NHPC	Electrical Utilities & IPPs
NIACL	Insurance
NIBE	Aerospace & Defense
NIBL	Machinery, Equipment & Components
NICCOPAR	Hotels & Entertainment Services
NIITLTD	Professional & Commercial Services
NIITMTS	Professional & Business Education
NILAINFRA	Real Estate Operations
NILASPACES	Real Estate Operations
NILE	Metals & Mining
NILKAMAL	Chemicals
NIMBSPROJ	Real Estate Operations
NINSYS	Software & IT Services
NIPPOBATRY	Machinery, Equipment & Components
NIRAJ	Construction & Engineering
NIRAJISPAT	Textiles & Apparel
NIRLON	Real Estate Operations
NITCO	Homebuilding & Construction Supplies
NITINSPIN	Textiles & Apparel
NITIRAJ	Machinery, Equipment & Components
NITTAGELA	Chemicals
NIVABUPA	Insurance
NKIND	Food & Tobacco
NLCINDIA	Electrical Utilities & IPPs
NMDC	Metals & Mining
NOCIL	Chemicals
NOIDATOLL	Transport Infrastructure
NORBTEAEXP	Food & Tobacco
NORTHARC	Banking Services
NOVAAGRI	Chemicals
NOVARTIND	Pharmaceuticals
NPST	Financial Technology (Fintech) & Infrastructure
NRAIL	Paper & Forest Products
NRBBEARING	Machinery, Equipment & Components
NRL	Professional & Commercial Services
NSIL	Banking Services
NSLNISP	Metals & Mining
NTCIND	Food & Tobacco
NTPC	Electrical Utilities & IPPs
NTPCGREEN	Electrical Utilities & IPPs
NUCLEUS	Software & IT Services
NURECA	Healthcare Equipment & Supplies
NUVAMA	Investment Banking & Investment Services
NUVOCO	Construction Materials
NYKAA	Diversified Retail
OAL	Chemicals
OBCL	Freight & Logistics Services
OBEROIRLTY	Real Estate Operations
OCCLLTD	Chemicals
ODIGMA	Media & Publishing
ODYCORP	Investment Banking & Investment Services
OFSS	Software & IT Services
OIL	Oil & Gas
OILCOUNTUB	Oil & Gas Related Equipment and Services
OLAELEC	Automobiles & Auto Parts
OLECTRA	Automobiles & Auto Parts
OMAXAUTO	Automobiles & Auto Parts
OMAXE	Real Estate Operations
OMFREIGHT	Freight & Logistics Services
OMINFRAL	Construction & Engineering
OMNI	Professional & Commercial Services
OMPOWER	Electrical Utilities & IPPs
ONEGLOBAL	Healthcare Equipment & Supplies
ONELIFECAP	Investment Banking & Investment Services
ONEPOINT	Professional & Commercial Services
ONESOURCE	Biotechnology & Medical Research
ONGC	Oil & Gas
ONIDA	Computers, Phones & Household Electronics
ONIXSOLAR	Electrical Utilities & IPPs
ONMOBILE	Software & IT Services
ONWARDTEC	Software & IT Services
OPTIEMUS	Computers, Phones & Household Electronics
OPTIFIN	Banking Services
ORBTEXP	Textiles & Apparel
ORCHASP	Software & IT Services
ORCHPHARMA	Pharmaceuticals
ORICONENT	Containers & Packaging
ORIENTALTL	Construction Materials
ORIENTBELL	Homebuilding & Construction Supplies
ORIENTCEM	Construction Materials
ORIENTCER	Construction Materials
ORIENTELEC	Household Goods
ORIENTHOT	Hotels & Entertainment Services
ORIENTLTD	Containers & Packaging
ORIENTPPR	Paper & Forest Products
ORIENTTECH	Software & IT Services
ORIRAIL	Machinery, Equipment & Components
ORISSAMINE	Metals & Mining
ORKLAINDIA	Food & Tobacco
ORTEL	Media & Publishing
ORTINGLOBE	Pharmaceuticals
OSIAHYPER	Food & Drug Retailing
OSWALAGRO	Investment Banking & Investment Services
OSWALGREEN	Real Estate Operations
OSWALPUMPS	Machinery, Equipment & Components
OSWALSEEDS	Food & Tobacco
PACEDIGITK	Construction & Engineering
PACIFICI	Construction Materials
PAGEIND	Textiles & Apparel
PAISALO	Banking Services
PAKKA	Paper & Forest Products
PALASHSECU	Investment Banking & Investment Services
PALREDTEC	Specialty Retailers
PANACEABIO	Pharmaceuticals
PANACHE	Computers, Phones & Household Electronics
PANAMAPET	Chemicals
PANCHMAHQ	Metals & Mining
PANORAMA	Media & Publishing
PANSARI	Real Estate Operations
PAR	Pharmaceuticals
PARACABLES	Machinery, Equipment & Components
PARADEEP	Chemicals
PARAGMILK	Food & Tobacco
PARAS	Aerospace & Defense
PARASPETRO	Holding Companies
PARKHOSPS	Healthcare Providers & Services
PARKHOTELS	Hotels & Entertainment Services
PARNAXLAB	Pharmaceuticals
PARSVNATH	Real Estate Operations
PASHUPATI	Textiles & Apparel
PASUPTAC	Textiles & Apparel
PATANJALI	Food & Tobacco
PATELENG	Construction & Engineering
PATELRMART	Food & Drug Retailing
PATINTLOG	Freight & Logistics Services
PAUSHAKLTD	Chemicals
PAVNAIND	Automobiles & Auto Parts
PAYTM	Professional & Commercial Services
PBMPOLY	Textiles & Apparel
PCBL	Chemicals
PCJEWELLER	Textiles & Apparel
PDMJEPAPER	Paper & Forest Products
PDSL	Textiles & Apparel
PEARLPOLY	Containers & Packaging
PENIND	Construction & Engineering
PENINLAND	Real Estate Operations
PERMAGN	Machinery, Equipment & Components
PERSISTENT	Software & IT Services
PETRONET	Oil & Gas Related Equipment and Services
PFC	Banking Services
PFIZER	Pharmaceuticals
PFOCUS	Media & Publishing
PFS	Banking Services
PGEL	Electronic Equipment & Parts
PGHH	Personal & Household Products & Services
PGHL	Pharmaceuticals
PGIL	Textiles & Apparel
PHOENIXLTD	Real Estate Operations
PHOENXINTL	Real Estate Operations
PICCADIL	Beverages
PIDILITIND	Chemicals
PIGL	Construction & Engineering
PIIND	Chemicals
PILANIINVS	Holding Companies
PILITA	Household Goods
PINELABS	Software & IT Services
PIONEEREMB	Textiles & Apparel
PIONRINV	Investment Banking & Investment Services
PIRAMALFIN	Banking Services
PITTIENG	Machinery, Equipment & Components
PIXTRANS	Automobiles & Auto Parts
PKTEA	Food & Tobacco
PLASTIBLEN	Chemicals
PLATIND	Chemicals
PLAZACABLE	Machinery, Equipment & Components
PML	Investment Banking & Investment Services
PNB	Banking Services
PNBGILTS	Investment Banking & Investment Services
PNBHOUSING	Banking Services
PNC	Media & Publishing
PNCINFRA	Construction & Engineering
PNGJL	Specialty Retailers
PNGSREVA	Textiles & Apparel
POCL	Metals & Mining
PODDARMENT	Chemicals
POEL	Chemicals
POKARNA	Construction Materials
POLICYBZR	Financial Technology (Fintech) & Infrastructure
POLYCAB	Machinery, Equipment & Components
POLYMED	Healthcare Equipment & Supplies
POLYPLEX	Chemicals
POLYSPIN	Containers & Packaging
PONNIERODE	Food & Tobacco
POONAWALLA	Banking Services
POWERGRID	Electrical Utilities & IPPs
POWERICA	Electrical Utilities & IPPs
POWERINDIA	Machinery, Equipment & Components
POWERMECH	Construction & Engineering
PPAP	Automobiles & Auto Parts
PPL	Homebuilding & Construction Supplies
PPLPHARMA	Pharmaceuticals
PRABHA	Oil & Gas
PRADPME	Metals & Mining
PRAENG	Real Estate Operations
PRAJIND	Construction & Engineering
PRAKASH	Metals & Mining
PRAKASHSTL	Metals & Mining
PRAVEG	Hotels & Entertainment Services
PRAXIS	Specialty Retailers
PRECAM	Automobiles & Auto Parts
PRECOT	Textiles & Apparel
PRECWIRE	Machinery, Equipment & Components
PREMCO	Textiles & Apparel
PREMEXPLN	Chemicals
PREMIER	Machinery, Equipment & Components
PREMIERENE	Renewable Energy
PREMIERPOL	Homebuilding & Construction Supplies
PRESTIGE	Real Estate Operations
PRICOLLTD	Automobiles & Auto Parts
PRIMESECU	Investment Banking & Investment Services
PRIMO	Chemicals
PRINCEPIPE	Homebuilding & Construction Supplies
PRISMX	Investment Banking & Investment Services
PRITI	Software & IT Services
PRITIKAUTO	Automobiles & Auto Parts
PRIVISCL	Chemicals
PROSTARM	Electrical Utilities & IPPs
PROTEAN	Software & IT Services
PROZONER	Real Estate Operations
PRSMJOHNSN	Construction Materials
PRUDENT	Investment Banking & Investment Services
PRUDMOULI	Food & Tobacco
PSB	Banking Services
PSPPROJECT	Construction & Engineering
PTC	Electrical Utilities & IPPs
PTCIL	Metals & Mining
PTL	Real Estate Operations
PUNJABCHEM	Chemicals
PURVA	Real Estate Operations
PVP	Real Estate Operations
PVRINOX	Hotels & Entertainment Services
PVSL	Passenger Transportation Services
PWL	Miscellaneous Educational Service Providers
PYRAMID	Containers & Packaging
QMSMEDI	Healthcare Equipment & Supplies
QPOWER	Machinery, Equipment & Components
QUADFUTURE	Machinery, Equipment & Components
QUESS	Professional & Commercial Services
QUICKHEAL	Software & IT Services
QUINT	Software & IT Services
RACE	Textiles & Apparel
RACLGEAR	Automobiles & Auto Parts
RADAAN	Media & Publishing
RADHIKAJWE	Specialty Retailers
RADIANTCMS	Professional & Commercial Services
RADICO	Beverages
RADIOCITY	Media & Publishing
RAILTEL	Telecommunications Services
RAIN	Chemicals
RAINBOW	Healthcare Providers & Services
RAJESHEXPO	Textiles & Apparel
RAJMET	Metals & Mining
RAJOOENG	Machinery, Equipment & Components
RAJPALAYAM	Textiles & Apparel
RAJRATAN	Metals & Mining
RAJRILTD	Textiles & Apparel
RAJSREESUG	Food & Tobacco
RAJTV	Media & Publishing
RALLIS	Chemicals
RAMANEWS	Beverages
RAMAPHO	Chemicals
RAMASTEEL	Metals & Mining
RAMBHAJO	Textiles & Apparel
RAMCOCEM	Construction Materials
RAMCOIND	Construction Materials
RAMCOSYS	Software & IT Services
RAMKY	Construction & Engineering
RAMRAT	Machinery, Equipment & Components
RANASUG	Food & Tobacco
RANEHOLDIN	Automobiles & Auto Parts
RATEGAIN	Software & IT Services
RATNAMANI	Metals & Mining
RATNAVEER	Metals & Mining
RAYMOND	Real Estate Operations
RAYMONDLSL	Specialty Retailers
RAYMONDREL	Real Estate Operations
RBA	Hotels & Entertainment Services
RBLBANK	Banking Services
RBZJEWEL	Specialty Retailers
RCF	Chemicals
RCOM	Telecommunications Services
RECLTD	Banking Services
REDINGTON	Computers, Phones & Household Electronics
REDTAPE	Specialty Retailers
REFEX	Coal
REGAAL	Food & Tobacco
REGENCERAM	Homebuilding & Construction Supplies
RELAXO	Textiles & Apparel
RELCHEMQ	Textiles & Apparel
RELIABLE	Professional & Commercial Services
RELIANCE	Oil & Gas
RELIGARE	Insurance
RELTD	Renewable Energy
REMSONSIND	Automobiles & Auto Parts
RENUKA	Food & Tobacco
REPCOHOME	Banking Services
REPL	Professional & Commercial Services
REPRO	Professional & Commercial Services
RESPONIND	Homebuilding & Construction Supplies
RETAIL	Food & Drug Retailing
RGL	Textiles & Apparel
RHETAN	Metals & Mining
RHFL	Banking Services
RHIM	Construction Materials
RHL	Hotels & Entertainment Services
RICOAUTO	Automobiles & Auto Parts
RIIL	Construction & Engineering
RIR	Semiconductors & Semiconductor Equipment
RISHABH	Machinery, Equipment & Components
RITCO	Freight & Logistics Services
RITES	Professional & Commercial Services
RKDL	Beverages
RKEC	Construction & Engineering
RKFORGE	Metals & Mining
RKSWAMY	Media & Publishing
RMC	Machinery, Equipment & Components
RMDRIP	Machinery, Equipment & Components
RML	Automobiles & Auto Parts
RNBDENIMS	Textiles & Apparel
ROHLTD	Hotels & Entertainment Services
ROLEXRINGS	Machinery, Equipment & Components
ROLLT	Containers & Packaging
ROML	Food & Tobacco
ROSSARI	Chemicals
ROSSELLIND	Aerospace & Defense
ROSSTECH	Aerospace & Defense
ROTO	Machinery, Equipment & Components
ROUTE	Software & IT Services
RPEL	Construction Materials
RPGLIFE	Pharmaceuticals
RPOWER	Electrical Utilities & IPPs
RPPINFRA	Construction & Engineering
RPPL	Containers & Packaging
RPSGVENT	Software & IT Services
RPTECH	Computers, Phones & Household Electronics
RRECL	Real Estate Operations
RRIL	Textiles & Apparel
RRKABEL	Machinery, Equipment & Components
RSDFIN	Banking Services
RSL	Metals & Mining
RSSOFTWARE	Software & IT Services
RSWM	Textiles & Apparel
RSYSTEMS	Software & IT Services
RTNINDIA	Software & IT Services
RTNPOWER	Electrical Utilities & IPPs
RTSPOWR	Metals & Mining
RUBFILA	Automobiles & Auto Parts
RUBICON	Biotechnology & Medical Research
RUBYMILLS	Textiles & Apparel
RUCHINFRA	Freight & Logistics Services
RUCHIRA	Paper & Forest Products
RUDRA	Metals & Mining
RUPA	Textiles & Apparel
RUSHIL	Paper & Forest Products
RUSTOMJEE	Real Estate Operations
RVHL	Real Estate Operations
RVNL	Construction & Engineering
RVTH	Machinery, Equipment & Components
S&SPOWER	Machinery, Equipment & Components
SAATVIKGL	Renewable Energy
SAB	Construction & Engineering
SABEVENTS	Software & IT Services
SADBHAV	Construction & Engineering
SADBHIN	Construction & Engineering
SADHNANIQ	Chemicals
SAFARI	Textiles & Apparel
SAGARDEEP	Metals & Mining
SAGCEM	Construction Materials
SAGILITY	Professional & Commercial Services
SAHLIBHFI	Banking Services
SAHYADRI	Construction Materials
SAICAPI	Investment Banking & Investment Services
SAIL	Metals & Mining
SAILIFE	Pharmaceuticals
SAIPARENT	Pharmaceuticals
SAKAR	Pharmaceuticals
SAKHTISUG	Food & Tobacco
SAKSOFT	Software & IT Services
SAKUMA	Food & Drug Retailing
SALASAR	Metals & Mining
SALONA	Textiles & Apparel
SALSTEEL	Metals & Mining
SALZERELEC	Machinery, Equipment & Components
SAMBANDAM	Textiles & Apparel
SAMBHAAV	Media & Publishing
SAMBHV	Metals & Mining
SAMHI	Hotels & Entertainment Services
SAMMAANCAP	Banking Services
SAMPANN	Automobiles & Auto Parts
SANATHAN	Textiles & Apparel
SANDESH	Media & Publishing
SANDHAR	Automobiles & Auto Parts
SANDUMA	Metals & Mining
SANGAMIND	Textiles & Apparel
SANGHVIMOV	Professional & Commercial Services
SANGINITA	Chemicals
SANOFI	Pharmaceuticals
SANOFICONR	Pharmaceuticals
SANSERA	Automobiles & Auto Parts
SANSTAR	Food & Tobacco
SANWARIA	Food & Tobacco
SAPPHIRE	Hotels & Entertainment Services
SAPPL	Containers & Packaging
SARDAEN	Metals & Mining
SAREGAMA	Media & Publishing
SARLAPOLY	Textiles & Apparel
SARVESHWAR	Food & Tobacco
SASKEN	Software & IT Services
SATIA	Paper & Forest Products
SATIN	Banking Services
SAURASHCEM	Construction Materials
SAYAJIHOTL	Hotels & Entertainment Services
SAYAJIIND	Food & Tobacco
SBC	Textiles & Apparel
SBCL	Machinery, Equipment & Components
SBFC	Banking Services
SBGLP	Real Estate Operations
SBICARD	Banking Services
SBIFUNDS	Investment Banking & Investment Services
SBILIFE	Insurance
SBIN	Banking Services
SCANSTL	Metals & Mining
SCHAEFFLER	Machinery, Equipment & Components
SCHAND	Media & Publishing
SCHNEIDER	Machinery, Equipment & Components
SCI	Freight & Logistics Services
SCILAL	Real Estate Operations
SCODATUBES	Metals & Mining
SCPL	Food & Tobacco
SDBL	Beverages
SEAMECLTD	Oil & Gas Related Equipment and Services
SECMARK	Software & IT Services
SECURKLOUD	Software & IT Services
SEDEMAC	Automobiles & Auto Parts
SEIL	Miscellaneous Educational Service Providers
SEJALLTD	Homebuilding & Construction Supplies
SEKURITIND	Automobiles & Auto Parts
SELMC	Textiles & Apparel
SEMAC	Construction & Engineering
SENCO	Textiles & Apparel
SENORES	Pharmaceuticals
SEPC	Construction & Engineering
SERVOTECH	Machinery, Equipment & Components
SESHAPAPER	Paper & Forest Products
SETCO	Automobiles & Auto Parts
SETL	Machinery, Equipment & Components
SETUINFRA	Construction & Engineering
SEYAIND	Chemicals
SFL	Household Goods
SGFIN	Banking Services
SGIL	Metals & Mining
SGL	Textiles & Apparel
SGLRES	Software & IT Services
SGMART	Homebuilding & Construction Supplies
SGRL	Biotechnology & Medical Research
SHADOWFAX	Freight & Logistics Services
SHAH	Metals & Mining
SHAHALLOYS	Metals & Mining
SHAILY	Chemicals
SHAKTIPUMP	Machinery, Equipment & Components
SHALBY	Healthcare Providers & Services
SHALPAINTS	Chemicals
SHANKARA	Specialty Retailers
SHANTI	Food & Tobacco
SHANTIGEAR	Machinery, Equipment & Components
SHANTIGOLD	Textiles & Apparel
SHARDACROP	Chemicals
SHARDAMOTR	Automobiles & Auto Parts
SHARDUL	Investment Banking & Investment Services
SHAREINDIA	Investment Banking & Investment Services
SHBAJRG	Metals & Mining
SHEKHAWATI	Textiles & Apparel
SHEMAROO	Media & Publishing
SHERVANI	Real Estate Operations
SHILCTECH	Machinery, Equipment & Components
SHILGRAVQ	Machinery, Equipment & Components
SHILPAMED	Pharmaceuticals
SHINDL	Food & Tobacco
SHIPROCKET	Software & IT Services
SHIVAAGRO	Chemicals
SHIVACEM	Construction Materials
SHIVALIK	Chemicals
SHIVAMAUTO	Automobiles & Auto Parts
SHIVAMILLS	Textiles & Apparel
SHIVATEX	Textiles & Apparel
SHIVAUM	Metals & Mining
SHK	Chemicals
SHOPERSTOP	Diversified Retail
SHRADDHA	Real Estate Operations
SHRADHA	Construction & Engineering
SHREDIGCEM	Construction Materials
SHREECEM	Construction Materials
SHREEJISPG	Freight & Logistics Services
SHREEPUSHK	Chemicals
SHREERAMA	Containers & Packaging
SHRENIK	Paper & Forest Products
SHREYANIND	Paper & Forest Products
SHRIKRISH	Real Estate Operations
SHRINGARMS	Textiles & Apparel
SHRIPISTON	Automobiles & Auto Parts
SHRIRAMFIN	Banking Services
SHRIRAMPPS	Real Estate Operations
SHRJAGP	Containers & Packaging
SHUKRAPHAR	Pharmaceuticals
SHYAMCENT	Metals & Mining
SHYAMMETL	Metals & Mining
SHYAMTEL	Communications & Networking
SICAGEN	Homebuilding & Construction Supplies
SICALLOG	Freight & Logistics Services
SIEL	Containers & Packaging
SIEMENS	Machinery, Equipment & Components
SIGACHI	Pharmaceuticals
SIGIND	Chemicals
SIGMA	Software & IT Services
SIGMAADV	Aerospace & Defense
SIGNATURE	Real Estate Operations
SIGNPOST	Media & Publishing
SIKA	Aerospace & Defense
SIKKO	Chemicals
SIL	Textiles & Apparel
SILGO	Textiles & Apparel
SILINV	Investment Banking & Investment Services
SILLYMONKS	Media & Publishing
SILVERTUC	Software & IT Services
SIMBHALS	Food & Tobacco
SIMPLEXINF	Construction & Engineering
SIMPLXREA	Real Estate Operations
SINCLAIR	Hotels & Entertainment Services
SINDHUTRAD	Freight & Logistics Services
SINGERIND	Household Goods
SINTERCOM	Automobiles & Auto Parts
SIRCA	Chemicals
SIS	Professional & Commercial Services
SITINET	Media & Publishing
SIYSIL	Textiles & Apparel
SJS	Automobiles & Auto Parts
SJVN	Electrical Utilities & IPPs
SKFINDIA	Machinery, Equipment & Components
SKFINDUS	Machinery, Equipment & Components
SKIPPER	Construction & Engineering
SKMEGGPROD	Food & Tobacco
SKYGOLD	Textiles & Apparel
SMARTLINK	Communications & Networking
SMARTWORKS	Real Estate Operations
SMCGLOBAL	Investment Banking & Investment Services
SMLMAH	Machinery, Equipment & Components
SMLT	Machinery, Equipment & Components
SMSPHARMA	Pharmaceuticals
SNOWMAN	Freight & Logistics Services
SOBHA	Real Estate Operations
SOFTTECH	Software & IT Services
SOLARA	Pharmaceuticals
SOLARINDS	Chemicals
SOLARWORLD	Renewable Energy
SOLEX	Renewable Energy
SOMANYCERA	Homebuilding & Construction Supplies
SOMATEX	Textiles & Apparel
SOMICONVEY	Automobiles & Auto Parts
SONACOMS	Automobiles & Auto Parts
SONAL	Banking Services
SONAMLTD	Specialty Retailers
SONATSOFTW	Software & IT Services
SOTL	Oil & Gas
SOUTHBANK	Banking Services
SOUTHWEST	Oil & Gas Related Equipment and Services
SPAL	Textiles & Apparel
SPANDANA	Banking Services
SPARC	Pharmaceuticals
SPCENET	Investment Banking & Investment Services
SPECIALITY	Hotels & Entertainment Services
SPECTRUM	Machinery, Equipment & Components
SPELS	Semiconductors & Semiconductor Equipment
SPENCERS	Specialty Retailers
SPIC	Chemicals
SPLIL	Textiles & Apparel
SPLPETRO	Chemicals
SPMLINFRA	Construction & Engineering
SPORTKING	Textiles & Apparel
SRD	Chemicals
SREEL	Textiles & Apparel
SRF	Chemicals
SRGHFL	Banking Services
SRHHYPOLTD	Chemicals
SRIKPRIND	Homebuilding & Construction Supplies
SRM	Construction & Engineering
SRTL	Textiles & Apparel
SSDL	Textiles & Apparel
SSWL	Automobiles & Auto Parts
STALLION	Chemicals
STANLEY	Household Goods
STAR	Pharmaceuticals
STARCEMENT	Construction Materials
STARHEALTH	Insurance
STARPAPER	Paper & Forest Products
STARTECK	Banking Services
STCINDIA	Diversified Industrial Goods Wholesale
STEELCAS	Metals & Mining
STEELCITY	Investment Banking & Investment Services
STEELXIND	Software & IT Services
STEL	Holding Companies
STERTOOLS	Automobiles & Auto Parts
STLNETWORK	Software & IT Services
STLSTRINF	Real Estate Operations
STLTECH	Communications & Networking
STOVEKRAFT	Household Goods
STUDDS	Leisure Products
STYL	Professional & Commercial Services
STYLAMIND	Homebuilding & Construction Supplies
STYLEBAAZA	Textiles & Apparel
STYRENIX	Chemicals
SUBEXLTD	Software & IT Services
SUBROS	Automobiles & Auto Parts
SUDARCOLOR	Chemicals
SUDARSCHEM	Chemicals
SUDEEPPHRM	Pharmaceuticals
SUKHJITS	Food & Tobacco
SULA	Beverages
SUMEDHA	Investment Banking & Investment Services
SUMEETINDS	Chemicals
SUMICHEM	Chemicals
SUMIT	Real Estate Operations
SUMMITSEC	Banking Services
SUNCLAY	Automobiles & Auto Parts
SUNDARAM	Paper & Forest Products
SUNDARMFIN	Banking Services
SUNDRMBRAK	Automobiles & Auto Parts
SUNDRMFAST	Automobiles & Auto Parts
SUNDROP	Food & Tobacco
SUNFLAG	Metals & Mining
SUNLOC	Pharmaceuticals
SUNPHARMA	Pharmaceuticals
SUNRAKSHAK	Textiles & Apparel
SUNSHIEL	Chemicals
SUNSHINE	Pharmaceuticals
SUNTECK	Real Estate Operations
SUNTV	Media & Publishing
SUPERHOUSE	Textiles & Apparel
SUPERSPIN	Real Estate Operations
SUPRAJIT	Automobiles & Auto Parts
SUPREME	Real Estate Operations
SUPREMEENG	Metals & Mining
SUPREMEIND	Chemicals
SUPREMEINF	Construction & Engineering
SUPRIYA	Pharmaceuticals
SUPTANERY	Textiles & Apparel
SURAJEST	Real Estate Operations
SURAJLTD	Metals & Mining
SURAKSHA	Healthcare Providers & Services
SURANASOL	Renewable Energy
SURANAT&P	Electrical Utilities & IPPs
SURYALA	Textiles & Apparel
SURYALAXMI	Textiles & Apparel
SURYAROSNI	Metals & Mining
SURYODAY	Banking Services
SUTLEJTEX	Textiles & Apparel
SUVEN	Biotechnology & Medical Research
SUVIDHAA	Software & IT Services
SUYOG	Construction & Engineering
SUZLON	Renewable Energy
SVGLOBAL	Real Estate Operations
SVLL	Freight & Logistics Services
SVPGLOB	Textiles & Apparel
SWANCORP	Textiles & Apparel
SWANDEF	Machinery, Equipment & Components
SWARAJ	Textiles & Apparel
SWARAJENG	Automobiles & Auto Parts
SWARNSAR	Textiles & Apparel
SWELECTES	Machinery, Equipment & Components
SWIGGY	Software & IT Services
SWISSMLTRY	Specialty Retailers
SWSOLAR	Construction & Engineering
SYMPHONY	Household Goods
SYNCOMF	Pharmaceuticals
SYNGENE	Biotechnology & Medical Research
SYRMA	Electronic Equipment & Parts
SYSTMTXC	Investment Banking & Investment Services
TAALTECH	Construction & Engineering
TAINWALCHM	Chemicals
TAJGVK	Hotels & Entertainment Services
TAKE	Biotechnology & Medical Research
TALBROAUTO	Automobiles & Auto Parts
TAMBOLIIN	Metals & Mining
TANAA	Aerospace & Defense
TANLA	Software & IT Services
TARACHAND	Construction & Engineering
TARAPUR	Machinery, Equipment & Components
TARC	Real Estate Operations
TARIL	Machinery, Equipment & Components
TARMAT	Construction & Engineering
TARSONS	Healthcare Equipment & Supplies
TASTYBITE	Food & Tobacco
TATACAP	Banking Services
TATACHEM	Chemicals
TATACOMM	Telecommunications Services
TATACONSUM	Food & Tobacco
TATAELXSI	Software & IT Services
TATAINVEST	Investment Banking & Investment Services
TATAPOWER	Electrical Utilities & IPPs
TATASTEEL	Metals & Mining
TATATECH	Integrated Hardware & Software
TATVA	Chemicals
TBOTEK	Hotels & Entertainment Services
TBZ	Specialty Retailers
TCC	Real Estate Operations
TCI	Freight & Logistics Services
TCIEXP	Freight & Logistics Services
TCIFINANCE	Banking Services
TCPLPACK	Containers & Packaging
TCS	Software & IT Services
TDPOWERSYS	Machinery, Equipment & Components
TEAMGTY	Banking Services
TEAMLEASE	Professional & Commercial Services
TECHM	Software & IT Services
TECHNOCRAF	Construction & Engineering
TECHNOE	Construction & Engineering
TECHNVISN	Software & IT Services
TECILCHEM	Holding Companies
TEGA	Machinery, Equipment & Components
TEJASNET	Communications & Networking
TEMBO	Textiles & Apparel
TENNIND	Automobiles & Auto Parts
TERAI	Food & Tobacco
TERASOFT	Software & IT Services
TEXINFRA	Real Estate Operations
TEXMOPIPES	Homebuilding & Construction Supplies
TEXRAIL	Machinery, Equipment & Components
TFCILTD	Banking Services
TFL	Investment Banking & Investment Services
TGBHOTELS	Hotels & Entertainment Services
TGVSL	Chemicals
THACKER	Real Estate Operations
THAKDEV	Real Estate Operations
THANGAMAYL	Specialty Retailers
THEINVEST	Investment Banking & Investment Services
THEJO	Professional & Commercial Services
THELEELA	Hotels & Entertainment Services
THEMISMED	Pharmaceuticals
THERMAX	Machinery, Equipment & Components
THOMASCOOK	Hotels & Entertainment Services
THOMASCOTT	Specialty Retailers
THYROCARE	Healthcare Providers & Services
TI	Beverages
TICL	Construction & Engineering
TIGERLOGS	Freight & Logistics Services
TIIL	Machinery, Equipment & Components
TIINDIA	Automobiles & Auto Parts
TIJARIA	Homebuilding & Construction Supplies
TIL	Machinery, Equipment & Components
TIMETECHNO	Containers & Packaging
TIMEX	Textiles & Apparel
TIMKEN	Machinery, Equipment & Components
TINNARUBR	Chemicals
TIPSFILMS	Media & Publishing
TIPSMUSIC	Media & Publishing
TIRUMALCHM	Chemicals
TIRUPATIFL	Metals & Mining
TITAGARH	Machinery, Equipment & Components
TITAN	Textiles & Apparel
TMB	Banking Services
TMCV	Automobiles & Auto Parts
TMPV	Automobiles & Auto Parts
TNPETRO	Chemicals
TNPL	Paper & Forest Products
TNTELE	Communications & Networking
TOKYOPLAST	Containers & Packaging
TOLINS	Automobiles & Auto Parts
TORNTPHARM	Pharmaceuticals
TORNTPOWER	Electrical Utilities & IPPs
TOTAL	Freight & Logistics Services
TOUCHWOOD	Media & Publishing
TOYAMSL	Hotels & Entertainment Services
TPHQ	Construction & Engineering
TPLPLASTEH	Containers & Packaging
TRACXN	Professional & Commercial Services
TRANSCOR	Professional & Commercial Services
TRANSPEK	Chemicals
TRANSRAILL	Construction & Engineering
TRANSWORLD	Freight & Logistics Services
TRAVELFOOD	Hotels & Entertainment Services
TREEHOUSE	Personal & Household Products & Services
TREJHARA	Software & IT Services
TREL	Real Estate Operations
TRENT	Diversified Retail
TRF	Machinery, Equipment & Components
TRIDENT	Textiles & Apparel
TRIGYN	Software & IT Services
TRITONV	Automobiles & Auto Parts
TRITURBINE	Machinery, Equipment & Components
TRIVENI	Food & Tobacco
TRU	Banking Services
TRUALT	Renewable Energy
TSFINV	Holding Companies
TTKHLTCARE	Pharmaceuticals
TTKPRESTIG	Household Goods
TTL	Textiles & Apparel
TTML	Telecommunications Services
TURTLEMINT	Software & IT Services
TUTIALKA	Chemicals
TVSELECT	Computers, Phones & Household Electronics
TVSHLTD	Automobiles & Auto Parts
TVSMOTOR	Automobiles & Auto Parts
TVSSCS	Freight & Logistics Services
TVSSRICHAK	Automobiles & Auto Parts
TVTODAY	Media & Publishing
TVVISION	Media & Publishing
UBL	Beverages
UCAL	Automobiles & Auto Parts
UCOBANK	Banking Services
UDAYJEW	Textiles & Apparel
UDS	Professional & Commercial Services
UEL	Electrical Utilities & IPPs
UFBL	Hotels & Entertainment Services
UFLEX	Containers & Packaging
UFO	Media & Publishing
UGARSUGAR	Food & Tobacco
UGROCAP	Banking Services
UJJIVANSFB	Banking Services
ULTRACEMCO	Construction Materials
ULTRAMAR	Chemicals
UMAEXPORTS	Food & Tobacco
UMESLTD	Metals & Mining
UMIYA-MRO	Homebuilding & Construction Supplies
UNICHEMLAB	Pharmaceuticals
UNIDT	Oil & Gas Related Equipment and Services
UNIECOM	Software & IT Services
UNIENTER	Chemicals
UNIINFO	Telecommunications Services
UNIMECH	Aerospace & Defense
UNIONBANK	Banking Services
UNIPARTS	Automobiles & Auto Parts
UNITDSPR	Beverages
UNITECH	Real Estate Operations
UNITEDPOLY	Textiles & Apparel
UNITEDTEA	Software & IT Services
UNIVASTU	Construction & Engineering
UNIVCABLES	Machinery, Equipment & Components
UNIVPHOTO	Computers, Phones & Household Electronics
UNOMINDA	Automobiles & Auto Parts
UPHOT	Hotels & Entertainment Services
UPL	Chemicals
URAVIDEF	Machinery, Equipment & Components
URBANCO	Software & IT Services
URJA	Renewable Energy
USHAMART	Metals & Mining
USK	Construction & Engineering
UTIAMC	Investment Banking & Investment Services
UTKARSHBNK	Banking Services
UTLSOLAR	Machinery, Equipment & Components
UTTAMSUGAR	Food & Tobacco
UYFINCORP	Banking Services
V2RETAIL	Specialty Retailers
VADILALIND	Food & Tobacco
VADILENT	Food & Drug Retailing
VAIBHAVGBL	Textiles & Apparel
VAISHALI	Pharmaceuticals
VAKRANGEE	Software & IT Services
VALIANTLAB	Chemicals
VALIANTORG	Chemicals
VAML	Metals & Mining
VARDHACRLC	Textiles & Apparel
VARDMNPOLY	Textiles & Apparel
VARROC	Automobiles & Auto Parts
VASCONEQ	Construction & Engineering
VASUPRADA	Food & Tobacco
VASWANI	Metals & Mining
VBL	Beverages
VCL	Textiles & Apparel
VEDAVAAG	Software & IT Services
VEDL	Metals & Mining
VEDPOWER	Electrical Utilities & IPPs
VEEDOL	Oil & Gas
VELJAN	Machinery, Equipment & Components
VENKEYS	Food & Tobacco
VENTIVE	Hotels & Entertainment Services
VENUSPIPES	Metals & Mining
VENUSREM	Pharmaceuticals
VERANDA	Miscellaneous Educational Service Providers
VERTOZ	Media & Publishing
VESUVIUS	Machinery, Equipment & Components
VETO	Machinery, Equipment & Components
VGCL	Investment Banking & Investment Services
VGL	Textiles & Apparel
VGUARD	Machinery, Equipment & Components
VHL	Banking Services
VHLTD	Hotels & Entertainment Services
VIDHIING	Food & Tobacco
VIDYAWIRES	Machinery, Equipment & Components
VIJAYA	Healthcare Providers & Services
VIJIFIN	Banking Services
VIJSOLX	Food & Tobacco
VIKASECO	Chemicals
VIKASLIFE	Chemicals
VIKRAMSOLR	Renewable Energy
VIKRAN	Construction & Engineering
VIMTALABS	Professional & Commercial Services
VINATIORGA	Chemicals
VINCOFE	Food & Tobacco
VINDHYATEL	Communications & Networking
VINEETLAB	Pharmaceuticals
VINNY	Textiles & Apparel
VINYLINDIA	Chemicals
VIPCLOTHNG	Textiles & Apparel
VIPIND	Textiles & Apparel
VIPULLTD	Real Estate Operations
VIRAT	Textiles & Apparel
VIRINCHI	Software & IT Services
VIRTUALG	Professional & Business Education
VISACHROME	Metals & Mining
VISAKAIND	Construction Materials
VISHAL	Textiles & Apparel
VISHNU	Chemicals
VISHWARAJ	Food & Tobacco
VISL	Metals & Mining
VITAL	Chemicals
VIVIANA	Electrical Utilities & IPPs
VIVIDHA	Textiles & Apparel
VIVIMEDLAB	Pharmaceuticals
VIVOBIOT	Biotechnology & Medical Research
VIYASH	Pharmaceuticals
VLEGOV	Professional & Commercial Services
VLSFINANCE	Investment Banking & Investment Services
VMART	Diversified Retail
VMM	Diversified Retail
VMSTMT	Metals & Mining
VOEPL	Electronic Equipment & Parts
VOGL	Metals & Mining
VOITHPAPR	Paper & Forest Products
VOLTAMP	Machinery, Equipment & Components
VOLTAS	Machinery, Equipment & Components
VPRPL	Construction & Engineering
VRAJ	Metals & Mining
VRLLOG	Freight & Logistics Services
VSSL	Metals & Mining
VSTIND	Food & Tobacco
VSTL	Metals & Mining
VSTTILLERS	Machinery, Equipment & Components
VTL	Textiles & Apparel
VTMLTD	Textiles & Apparel
WAAREEENER	Renewable Energy
WAAREEINDO	Renewable Energy
WAAREERTL	Electrical Utilities & IPPs
WABAG	Water Utilities
WAKEFIT	Household Goods
WALCHANNAG	Machinery, Equipment & Components
WANBURY	Pharmaceuticals
WARDINMOBI	Leisure Products
WATERBASE	Food & Tobacco
WCIL	Freight & Logistics Services
WEALTH	Investment Banking & Investment Services
WEBELSOLAR	Renewable Energy
WEIZMANIND	Textiles & Apparel
WEL	Household Goods
WELCORP	Metals & Mining
WELENT	Construction & Engineering
WELINV	Investment Banking & Investment Services
WELSPLSOL	Metals & Mining
WELSPUNLIV	Textiles & Apparel
WENDT	Machinery, Equipment & Components
WESTLIFE	Hotels & Entertainment Services
WEWIN	Professional & Commercial Services
WEWORK	Real Estate Operations
WHBRADY	Machinery, Equipment & Components
WHEELS	Automobiles & Auto Parts
WHIRLPOOL	Household Goods
WILLAMAGOR	Banking Services
WINDLAS	Pharmaceuticals
WINDMACHIN	Machinery, Equipment & Components
WINSOME	Textiles & Apparel
WIPL	Paper & Forest Products
WIPRO	Software & IT Services
WOCKPHARMA	Pharmaceuticals
WONDERLA	Hotels & Entertainment Services
WORTHPERI	Containers & Packaging
WPIL	Machinery, Equipment & Components
WSI	Construction & Engineering
WSTCSTPAPR	Paper & Forest Products
XCHANGING	Software & IT Services
XELPMOC	Software & IT Services
XPROINDIA	Chemicals
XTGLOBAL	Software & IT Services
XTRANET	Software & IT Services
YASHO	Chemicals
YATHARTH	Healthcare Providers & Services
YATRA	Hotels & Entertainment Services
YESBANK	Banking Services
YOGI	Construction & Engineering
YUKEN	Machinery, Equipment & Components
ZAGGLE	Financial Technology (Fintech) & Infrastructure
ZEEL	Media & Publishing
ZEELEARN	School, College & University
ZEEMEDIA	Media & Publishing
ZENITHEXPO	Textiles & Apparel
ZENITHSTL	Metals & Mining
ZENSARTECH	Software & IT Services
ZENTEC	Aerospace & Defense
ZFCVINDIA	Automobiles & Auto Parts
ZFSTEERING	Automobiles & Auto Parts
ZIMLAB	Pharmaceuticals
ZODIAC	Renewable Energy
ZODIACLOTH	Textiles & Apparel
ZOTA	Pharmaceuticals
ZSARACOM	Banking Services
ZUARI	Chemicals
ZUARIIND	Food & Tobacco
ZYDUSLIFE	Pharmaceuticals
ZYDUSWELL	Food & Tobacco"""


# ==============================================================================
# 4. MAIN SCANNER & EXCEL EXPORT TASK
# ==============================================================================
def run_automation_task() -> None:
    current_dt = datetime.datetime.now(IST)
    live_date_str = current_dt.strftime("%Y-%m-%d")
    print(f"Current Live IST Time: {current_dt.strftime('%Y-%m-%d %H:%M:%S')}")

    df_universe = pd.read_csv(io.StringIO(RAW_SECT_DATA), sep="\t")
    df_universe = (
        df_universe[df_universe["SECTOR"] != "#FIELD!"]
        .drop_duplicates(subset=["SYMBOL"])
        .reset_index(drop=True)
    )

    if QUICK_SAMPLE_MODE:
        df_universe = df_universe.head(SAMPLE_SIZE)

    sector_dict = dict(zip(df_universe["SYMBOL"], df_universe["SECTOR"]))
    symbols = list(df_universe["SYMBOL"])
    print(f"Loaded {len(symbols)} stocks. Scanning live session for date: {live_date_str}...")

    matched_results = []

    for i in range(0, len(symbols), BATCH_SIZE):
        batch_symbols = symbols[i : i + BATCH_SIZE]
        ticker_map = {f"{s}.NS": s for s in batch_symbols}
        tickers_str = " ".join(ticker_map.keys())

        try:
            # Fetch 2 months daily data for 20-day Volume SMA & prior day's close
            daily_data = yf.download(
                tickers_str,
                period="2mo",
                interval="1d",
                progress=False,
                auto_adjust=False,
            )
            # Fetch 5 days of 15m intraday data
            intra_data = yf.download(
                tickers_str,
                period="5d",
                interval="15m",
                progress=False,
                auto_adjust=False,
            )

            if daily_data.empty or intra_data.empty:
                continue

            for tk, sym in ticker_map.items():
                try:
                    # ---------------- Extract Daily Series ----------------
                    if isinstance(daily_data.columns, pd.MultiIndex):
                        if tk not in daily_data["Close"].columns:
                            continue
                        d_close = daily_data["Close"][tk].dropna()
                        d_vol = (
                            daily_data["Volume"][tk].dropna()
                            if "Volume" in daily_data
                            else pd.Series(dtype=float)
                        )
                    else:
                        d_close = daily_data["Close"].dropna()
                        d_vol = (
                            daily_data["Volume"].dropna()
                            if "Volume" in daily_data
                            else pd.Series(dtype=float)
                        )

                    if d_close.empty:
                        continue

                    if d_close.index.tz is None:
                        d_close_dates = d_close.index.date
                    else:
                        d_close_dates = d_close.index.tz_convert(IST).date

                    # Previous completed trading sessions
                    prior_mask = d_close_dates < current_dt.date()
                    past_closes = d_close[prior_mask]
                    past_vols = d_vol[prior_mask]

                    if past_closes.empty:
                        continue

                    prev_close = float(past_closes.iloc[-1])
                    sma_20_vol = (
                        float(past_vols.iloc[-20:].mean())
                        if len(past_vols) >= 20
                        else float(past_vols.mean())
                    )

                    # ---------------- Extract 15m Intraday Series ----------------
                    if isinstance(intra_data.columns, pd.MultiIndex):
                        if tk not in intra_data["Close"].columns:
                            continue
                        c = intra_data["Close"][tk].dropna()
                        o = intra_data["Open"][tk].dropna()
                        h = intra_data["High"][tk].dropna()
                        l = intra_data["Low"][tk].dropna()
                        v = (
                            intra_data["Volume"][tk].dropna()
                            if "Volume" in intra_data
                            else pd.Series(dtype=float)
                        )
                    else:
                        c = intra_data["Close"].dropna()
                        o = intra_data["Open"].dropna()
                        h = intra_data["High"].dropna()
                        l = intra_data["Low"].dropna()
                        v = (
                            intra_data["Volume"].dropna()
                            if "Volume" in intra_data
                            else pd.Series(dtype=float)
                        )

                    if c.empty or len(c) < 15:
                        continue

                    # Localize / convert to IST
                    if c.index.tz is None:
                        c_ist = c.tz_localize("UTC").tz_convert(IST)
                        o_ist = o.tz_localize("UTC").tz_convert(IST)
                        h_ist = h.tz_localize("UTC").tz_convert(IST)
                        l_ist = l.tz_localize("UTC").tz_convert(IST)
                        v_ist = (
                            v.tz_localize("UTC").tz_convert(IST)
                            if not v.empty
                            else pd.Series(dtype=float)
                        )
                    else:
                        c_ist = c.tz_convert(IST)
                        o_ist = o.tz_convert(IST)
                        h_ist = h.tz_convert(IST)
                        l_ist = l.tz_convert(IST)
                        v_ist = v.tz_convert(IST) if not v.empty else pd.Series(dtype=float)

                    today_mask = c_ist.index.date == current_dt.date()
                    day_c = c_ist[today_mask]
                    day_o = o_ist[today_mask]
                    day_h = h_ist[today_mask]
                    day_l = l_ist[today_mask]
                    day_v = v_ist[today_mask] if not v_ist.empty else pd.Series(dtype=float)

                    if len(day_c) < 2:
                        continue

                    # Rule 1: Gap Up
                    today_open = float(day_o.iloc[0])
                    if today_open <= prev_close:
                        continue

                    # Rule 2: ORB High Breakout
                    first_15m_high = float(day_h.iloc[0])
                    first_15m_low = float(day_l.iloc[0])
                    ltp = float(day_c.iloc[-1])
                    if ltp <= first_15m_high:
                        continue

                    # Rule 3: Day Gain strictly between 1.0% and 1.5%
                    gain_pct = ((ltp - prev_close) / prev_close) * 100.0
                    if not (1.0 <= gain_pct <= 1.5):
                        continue

                    # Rule 4: 15m RSI > 55
                    rsi_series = calculate_rsi(c, period=14)
                    if np.isnan(rsi_series.iloc[-1]) or rsi_series.iloc[-1] <= 55.0:
                        continue
                    curr_rsi = float(rsi_series.iloc[-1])

                    # Rule 5: Expanding ADX
                    adx_series = calculate_adx(h, l, c, period=14)
                    if (
                        np.isnan(adx_series.iloc[-1])
                        or np.isnan(adx_series.iloc[-2])
                        or (adx_series.iloc[-1] <= adx_series.iloc[-2])
                    ):
                        continue
                    curr_adx = float(adx_series.iloc[-1])

                    # ---------------- Trade Calculations (Buy, SL, Target) ----------------
                    buy_trigger = round(first_15m_high + 0.05, 2)
                    stop_loss = round(first_15m_low, 2)
                    risk_per_share = round(max(0.20, buy_trigger - stop_loss), 2)
                    target_1 = round(buy_trigger + (1.5 * risk_per_share), 2)
                    target_2 = round(buy_trigger + (2.0 * risk_per_share), 2)

                    # ---------------- Buyer / Seller Volume Delta ----------------
                    cur_live_vol = int(day_v.sum()) if not day_v.empty else 0
                    buy_vol = 0
                    sell_vol = 0
                    for bar_c, bar_o, bar_v in zip(day_c, day_o, day_v):
                        if bar_c >= bar_o:
                            buy_vol += bar_v
                        else:
                            sell_vol += bar_v

                    buyer_seller_ratio = (
                        (buy_vol / sell_vol)
                        if sell_vol > 0
                        else (2.5 if buy_vol > 0 else 1.0)
                    )
                    buyers_dominate = buy_vol > sell_vol and buyer_seller_ratio >= 1.20

                    # ---------------- Price Action Scoring (0 to 100 Scale) ----------------
                    pa_score = 0
                    latest_bar_range = float(day_h.iloc[-1] - day_l.iloc[-1])
                    if latest_bar_range > 0:
                        close_location = (
                            float(day_c.iloc[-1]) - float(day_l.iloc[-1])
                        ) / latest_bar_range
                    else:
                        close_location = 1.0
                    pa_score += int(min(30, close_location * 30))

                    if buyer_seller_ratio >= 2.0:
                        pa_score += 30
                    elif buyer_seller_ratio >= 1.4:
                        pa_score += 20
                    elif buyer_seller_ratio > 1.0:
                        pa_score += 10

                    bars_today = len(day_c)
                    expected_pacing = min(1.0, bars_today / 25.0)
                    expected_sma_vol = sma_20_vol * expected_pacing

                    if sma_20_vol > 0 and cur_live_vol >= sma_20_vol:
                        pa_score += 20
                    elif expected_sma_vol > 0 and cur_live_vol >= expected_sma_vol:
                        pa_score += 15
                    elif expected_sma_vol > 0 and cur_live_vol >= (expected_sma_vol * 0.75):
                        pa_score += 10

                    if curr_rsi >= 65:
                        pa_score += 10
                    elif curr_rsi >= 58:
                        pa_score += 5

                    if curr_adx >= 25:
                        pa_score += 10
                    elif curr_adx >= 18:
                        pa_score += 5

                    # ---------------- Volume Classification & Badges ----------------
                    if sma_20_vol > 0 and cur_live_vol >= sma_20_vol:
                        vol_status = "✔✔ Gold"
                        color_tag = "GOLD_DOUBLE"
                    elif buyers_dominate:
                        vol_status = "✔ Green"
                        color_tag = "GREEN_TICK"
                    elif expected_sma_vol > 0 and cur_live_vol >= (expected_sma_vol * 0.90):
                        vol_status = "✔ Gold"
                        color_tag = "GOLD_SINGLE"
                    else:
                        vol_status = "Parrot Green"
                        color_tag = "PARROT_GREEN"

                    matched_results.append({
                        "Date": live_date_str,
                        "Time_IST": c_ist.index[-1].strftime("%H:%M"),
                        "Symbol": sym,
                        "Sector": sector_dict.get(sym, "General"),
                        "PA_Score": pa_score,
                        "LTP": round(ltp, 2),
                        "Gain_%": round(gain_pct, 2),
                        "Buy_Trigger": buy_trigger,
                        "Stop_Loss": stop_loss,
                        "Target_1": target_1,
                        "Target_2": target_2,
                        "Risk_Share": risk_per_share,
                        "B_S_Ratio": round(buyer_seller_ratio, 2),
                        "Vol_Signal": vol_status,
                        "Live_Volume": cur_live_vol,
                        "Vol_SMA_20D": int(sma_20_vol),
                        "RSI_15m": round(curr_rsi, 2),
                        "ADX_15m": round(curr_adx, 2),
                        "_color_tag": color_tag,
                    })
                    print(
                        f"✓ HIT: {sym:<12} | Score: {pa_score}/100 | LTP: ₹{ltp:.2f} (+{gain_pct:.2f}%) | "
                        f"Buy: ₹{buy_trigger} | SL: ₹{stop_loss} | T1: ₹{target_1} | [{vol_status}]"
                    )

                except Exception:
                    continue

        except Exception:
            continue

    # ==========================================================================
    # 5. SUMMARY OUTPUT & OPENPYXL EXCEL EXPORT
    # ==========================================================================
    results_df = pd.DataFrame(matched_results)
    print("\n" + "=" * 105)
    print(
        f"LIVE SCAN COMPLETE ({current_dt.strftime('%Y-%m-%d %H:%M:%S')} IST): "
        f"Found {len(results_df)} qualified breakout trades."
    )
    print("SORTED BY: Best Price Action Score (PA_Score 0-100) | Strictly +1.0% to +1.5% Gain | No Loss.")
    print("=" * 105)

    now_str = current_dt.strftime("%d%m%y_%H%M")
    excel_filename = f"Live_ORB_Results_{now_str}.xlsx"

    color_map_tags = []
    if not results_df.empty:
        results_df = results_df.sort_values(
            by=["PA_Score", "B_S_Ratio", "Gain_%"],
            ascending=[False, False, False],
        ).reset_index(drop=True)
        color_map_tags = list(results_df["_color_tag"])
        export_df = results_df.drop(columns=["_color_tag"])
        print(export_df.to_string(i
