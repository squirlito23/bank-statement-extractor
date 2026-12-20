"""
Universal, location-agnostic offline transaction categorizer (EN & FR).

Categorizes transactions using:
  1. Optional user-defined rules in `custom_categories.json` (gitignored, highest priority)
  2. Structured transaction metadata (bank fee flags, account types, brokerage/CSV tx codes, refunds)
  3. Universal bilingual (English & French) banking & merchant vocabulary — no city-specific
     or user-specific merchant lists required.

To add your own local merchants or custom categories, copy `custom_categories.example.json`
to `custom_categories.json`:
  {
    "My Custom Category": ["MERCHANT KEYWORD 1", "MERCHANT KEYWORD 2"]
  }
"""

import json
import os
import re

CUSTOM_RULES_PATH = os.path.join(os.path.dirname(__file__), "custom_categories.json")


def _load_custom_rules() -> dict[str, list[str]]:
    if os.path.exists(CUSTOM_RULES_PATH):
        with open(CUSTOM_RULES_PATH, encoding="utf-8") as f:
            data = json.load(f)
        return {k: [kw.upper() for kw in v] for k, v in data.items()}
    return {}


CUSTOM_RULES = _load_custom_rules()


def _match_custom(u: str) -> str | None:
    for cat, kws in CUSTOM_RULES.items():
        if any(k in u for k in kws):
            return cat
    return None


def _categorize_universal_merchant(u: str) -> str:
    """
    Universal, location-agnostic bilingual (EN/FR) merchant classification
    based on generic industry vocabulary rather than personal/local merchant lists.
    """
    # Utilities, Telecom, Internet & Insurance
    if any(k in u for k in [
        "INSURANCE", "ASSURANCE", "MUTUELLE",
        "TELECOM", "MOBILE", "WIRELESS", "INTERNET", "FIBRE", "FIBER",
        "ELECTRIC", "HYDRO", "ENERGY", "ENERGIE", "WATER", "EAU ", "UTILITY",
    ]):
        return "Utilities, Telecom & Insurance"

    # Housing & Home
    if any(k in u for k in [
        "RENT", "LOYER", "MORTGAGE", "HYPOTHEQUE", "HYPOTHÈQUE",
        "PROPERTY", "CONDO", "SYNDIC", "BAIL", "HARDWARE", "BRICOLAGE",
        "FURNITURE", "MEUBLE", "HOME ", "MAISON", "DECOR",
    ]):
        return "Housing & Home"

    # Health, Medical & Pharmacy
    if any(k in u for k in [
        "PHARMAC", "FARMACIA", "DRUGSTORE", "APOTHECARY",
        "CLINIC", "CLINIQUE", "DENTIST", "DENTAIRE", "OPTOM", "OPTIC",
        "PHYSIO", "OSTEO", "KINE", "DOCTOR", "DOCTEUR", "MEDECIN", "MEDICAL",
        "HOSPITAL", "HOPITAL", "HÔPITAL", "LABO", "HEALTH", "SANTE", "SANTÉ",
    ]):
        return "Health & Pharmacy"

    # Travel, Flights & Lodging
    if any(k in u for k in [
        "HOTEL", "HÔTEL", "MOTEL", "HOSTEL", "AUBERGE", "RESORT", "AIRBNB", "VRBO",
        "AIRLINE", "AIRWAYS", "AIR ", "FLIGHT", "VOL ", "BAGGAGE", "BAGAGE",
        "AIRPORT", "AEROPORT", "AÉROPORT", "AEROPUERTO", "DUTY FREE",
        "CAR RENTAL", "LOCATION AUTO", "BOOKING", "EXPEDIA", "TRAVEL", "VOYAGE",
    ]):
        return "Travel & Lodging"

    # Transit, Fuel, Parking & Rideshare
    if any(k in u for k in [
        "TRANSIT", "SUBWAY", "TRAM", "BUS ", "TRAIN", "RAIL", "RAILWAY", "FERRY",
        "TAXI", "CAB ", "UBER", "LYFT", "RIDESHARE", "CHAUFFEUR", "BIKE", "VELO", "VÉLO",
        "PARKING", "STATIONNEMENT", "TOLL", "PEAGE", "PÉAGE", "AUTOROUTE", "HIGHWAY",
        "GAS ", "FUEL", "PETROL", "ESSENCE", "CARBURANT", "STATION SERVICE",
    ]) and "UBER EATS" not in u and "UBEREATS" not in u:
        return "Transit, Fuel & Rideshare"

    # Groceries, Bakery & Food Markets
    if any(k in u for k in [
        "GROCER", "SUPERMARKET", "SUPERMARCHE", "SUPERMARCHÉ", "HYPERMARCHE",
        "MARKET", "MARCHE ", "MARCHÉ", "EPICERIE", "ÉPICERIE", "ALIMENTATION",
        "BOULANGERIE", "BAKERY", "PATISSERIE", "PÂTISSERIE", "BUTCHER", "BOUCHERIE",
        "FROMAGERIE", "CHEESE", "FISHMONGER", "POISSONNERIE", "PRODUCE", "PRIMEUR",
        "FRUITERIE", "ORGANIC", "BIO ", "CONVENIENCE", "DEPANNEUR", "DÉPANNEUR",
        "LIQUOR", "WINE", "VIN ", "VINS ", "CAVISTE", "CAVE A VIN",
    ]):
        return "Groceries & Markets"

    # Restaurants, Cafes, Bars & Food Delivery
    if any(k in u for k in [
        "RESTAURANT", "RESTO", "BISTRO", "BRASSERIE", "TAVERNE", "PUB ", "BAR ",
        "CAFE", "CAFÉ", "COFFEE", "ESPRESSO", "TEA ", "THE ",
        "PIZZA", "BURGER", "SUSHI", "RAMEN", "TACO", "POKE", "PHO ", "CURRY",
        "THAI", "INDIAN", "NOODLE", "NOUILLES", "DUMPLING", "KEBAB", "SHAWARMA",
        "FALAFEL", "SANDWICH", "BAGEL", "DELI ", "DONUT", "GELATO", "ICE CREAM",
        "GLACIER", "CREPERIE", "CRÊPERIE", "GRILL", "STEAK", "KITCHEN", "CUISINE",
        "TRATTORIA", "OSTERIA", "CANTINE", "TRAITEUR", "FOOD HALL", "BREWERY",
        "MICROBRASSERIE", "UBER EATS", "UBEREATS", "DOORDASH", "DELIVEROO",
    ]):
        return "Restaurants, Cafés & Bars"

    # Fitness, Sports, Entertainment & Subscriptions
    if any(k in u for k in [
        "CINEMA", "MOVIE", "THEATRE", "THEATER", "CONCERT", "FESTIVAL", "TICKET",
        "MUSEUM", "MUSEE", "MUSÉE", "BOWLING", "GOLF", "TENNIS", "SKI ", "SWIM",
        "PISCINE", "GYM", "FITNESS", "YOGA", "CLIMB", "ESCALADE", "SPORT", "SPA ",
        "STREAMING", "MUSIC", "AUDIO", "GAMING", "GAME", "SUBSCRIPTION", "ABONNEMENT",
        "CLOUD", "SOFTWARE", "APP STORE", "PLAY STORE",
    ]):
        return "Fitness, Entertainment & Media"

    # Shopping, Retail & Personal Services
    if any(k in u for k in [
        "SHOP", "STORE", "MAGASIN", "BOUTIQUE", "DEPARTMENT", "RETAIL", "MALL",
        "CLOTHING", "APPAREL", "SHOE", "CHAUSSURE", "FASHION", "MODE",
        "ELECTRONICS", "COMPUTER", "BOOKSTORE", "LIBRAIRIE", "STATIONERY",
        "COSMETIC", "BEAUTY", "SALON ", "BARBER", "HAIR", "COIFFURE", "COIFFEUR",
        "LAUNDRY", "LAVERIE", "PRESSING", "DRY CLEAN",
        "POST ", "POSTAL", "POSTE", "COURIER", "SHIPPING", "DELIVERY", "PARCEL",
    ]):
        return "Shopping & Personal Services"

    return "Other"


def categorize_wealthsimple(tx: dict) -> str:
    u = tx["description"].upper()
    code = (tx.get("ws_tx_type") or "").upper()

    custom = _match_custom(u)
    if custom:
        return custom

    if code in (
        "BUY", "SELL", "BUYTOOPEN", "BUYTOCLOSE", "SELLTOOPEN", "SELLTOCLOSE",
        "EXPIRY", "ASSIGN", "EXERCISE", "STKDIS", "LOAN", "RECALL", "ROC",
    ):
        return "Trading & Options (Buy/Sell)"
    if code in ("DIV", "INT", "FPLINT"):
        return "Dividends & Interest"
    if code == "FXCONVERSION":
        return "FX Conversion"
    if code == "NRT":
        return "Tax & Withholding"
    if code == "INTCHARGED":
        return "Bank Fees & Adjustments"
    if code in ("TRFIN", "TRFOUT", "TRFINTF", "TRFOUTTF", "CONT", "IFT", "MONEY_MOVEMENT_IN"):
        return "Internal / Account Transfer"
    if code in ("E_TRFIN", "E_TRFOUT"):
        return "e-Transfer"
    if code in ("P2P_SENT", "P2P_RECEIVED"):
        return "P2P Transfer"
    if code in ("AFT_IN", "OBP_OUT"):
        return "Bank EFT & Bill Pay"
    if code in ("SPEND", "CASHBACK", "GIVEAWAY", "REFER", "AFFILIATE", "REFUND"):
        return "Card Spend & Rewards"
    return _categorize_universal_merchant(u)


def categorize_bank_tx(tx: dict) -> str:
    """Universal bank & credit card categorizer (structural banking rules + generic vocabulary)."""
    u = tx["description"].upper()
    acc_type = tx.get("account_type", "")
    credit = float(tx.get("credit", 0.0))

    custom = _match_custom(u)
    if custom:
        return custom

    # 1. Interest & Bank Fees
    if any(k in u for k in [
        "INTERETS CREDITEURS", "INTÉRÊTS CRÉDITEURS", "INTERETSCREDITEURS",
        "INTEREST EARNED", "INTEREST PAID", "CREDIT INTEREST",
    ]) or re.match(r"^INTERETS\s+20\d{2}\b", u):
        return "Interest Earned"

    if tx.get("is_bank_fee") or any(k in u for k in [
        "FRAIS DE GESTION", "FRAIS MENSUELS", "FRAIS ANNUELS", "FRAIS BANCAIRES",
        "COTISATION CARTE", "COTIS BOUQUET", "BOUQUET LIBE", "FR CARTE ADD",
        "MONTHLY FEE", "ANNUAL FEE", "ACCOUNT FEE", "SERVICE CHARGE",
        "OVERDRAFT", "AGIOS", "COMMISSION GAB", "EXONERATION", "REDRESSEMENT",
        "CONTREPASS. FRAIS", "PRIME PROMOTIONNELLE",
    ]):
        return "Bank Fees & Adjustments"

    # 2. Credit Card Payments & Refunds
    if any(k in u for k in [
        "CARTE DE CREDIT", "PAI. CRT DE CREDIT", "CREDIT CARD PAYMENT",
        "PAIEMENT DU -", "PAIEMENT PAR", "AUTOPAY",
    ]):
        return "Card Payment (Transfer)"

    if any(k in u for k in [
        "JUSTIFICAT CREDIT/RETOUR", "REMBOURSEMENT POINT DE VENTE",
        "REMBT ", "REMBOURSEMENT", "REFUND", "RETURN CREDIT",
    ]):
        return "Refund / Return"
    if acc_type == "Card" and credit > 0 and "PAIEMENT" not in u and "PAI." not in u and "PAYMENT" not in u:
        return "Refund / Return"

    # 3. Cash, ATM & Checks
    if any(k in u for k in [
        "RETRAIT GAB", "RETRAIT DAB", "RETRAITDAB", "RETRAIT ESPECES",
        "RETRAIT ESP", "ATM WITHDRAWAL", "CASH WITHDRAWAL",
    ]):
        return "ATM / Cash Withdrawal"

    if any(k in u for k in [
        "VERSEMENT ESPECES", "VERSEMENTESPECES", "OUVERTURE ESPECES",
        "REMISE CHEQUE", "REMISECHEQUE", "CHEQUE ", "CHQ ", "CHECK DEPOSIT", "CASH DEPOSIT",
    ]):
        return "Cash & Check Deposits/Payments"

    # 4. Loans & Debt
    if any(k in u for k in [
        "ECH PRET", "MENSUALITE PRET", "PRET ETUDIANT", "REMBT PRET",
        "LOAN PAYMENT", "FINANCEMENT", "CREDIT CONSO",
    ]):
        return "Loans & Debt Payments"

    # 5. Investments & Brokerage
    if any(k in u for k in [
        "BROKERAGE", "INVESTMENT", "INVESTISSEMENT", "TRADING", "SECURITIES",
        "BOURSE", "PEA ", "RRSP", "TFSA", "FHSA", "CELI", "REER", "DIVIDEND",
    ]):
        return "Investments & Brokerage"

    # 6. Income, Payroll, Government & Tax
    if any(k in u for k in [
        "DEP. PAYE", "PAYROLL", "SALARY", "SALAIRE", "PAIE ", "WAGE",
        "STAGE", "GRATIF", "ALTERNANCE", "PENSION", "ALLOCATION", "ALLOC ",
        "GOVERNMENT", "GOUVERNEMENT", "TAX ", "IMPOT", "IMPÔT", "DGFIP",
        "TRESOR PUBLIC", "REVENU", "CRA ", "IRS ", "TPS", "TVQ", "VAT ",
    ]):
        return "Income, Payroll & Tax"

    # 7. Savings & Transfers
    if acc_type.startswith("Savings"):
        return "Internal / Savings Transfer"

    if any(k in u for k in [
        "VIREMENT INTERAC", "INTERAC E-TRANSFER", "E-TRANSFER",
    ]):
        return "e-Transfer"

    if re.search(r"VIREMENT (?:EN FAVEUR DE|DE LA PART DE) \d{5}\b", u) or any(k in u for k in [
        "OP VIREMENT EN FAVEUR", "CC SUR LDD", "LDD SUR CC", "CC SUR CC",
        "VIREMENT LDD", "INTERNAL TRANSFER", "SELF TRANSFER",
    ]):
        return "Internal / Savings Transfer"

    if any(k in u for k in [
        "VIR SEPA", "VIR RECU", "VIRRECU", "VIREMENT RECU", "VIR INST",
        "VIR EUROPEEN", "VIR PERM", "VIREMENT ", "WIRE TRANSFER", "EFT ",
    ]):
        return "Bank Transfers (Wire / SEPA / EFT)"

    # 8. Universal merchant vocabulary fallback
    return _categorize_universal_merchant(u)


def categorize(tx: dict) -> str:
    if tx.get("bank") == "Wealthsimple":
        return categorize_wealthsimple(tx)
    return categorize_bank_tx(tx)
