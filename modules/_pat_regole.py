"""Regole generiche per proporre la categoria di una spesa partendo dalla descrizione.

Prima di queste regole l'app guarda lo storico: se una spesa con lo stesso esercente
(la parte prima di " - ") è già stata registrata, propone la categoria usata più spesso.
"""
import re

REGOLE = [
 ("Contanti", [r"^PRELIEVO", r"PRELIEVO CONTANTI", r"ACQUISTO VALUTA", r"CAMBIO VALUTA"]),
 ("Tasse e imposte", [r"RITENUTA", r"\bRIT\.", r"\bF24\b", r"\bBOLLO\b(?!.*(SPESA|NOTARILE))", r"\bIMU\b", r"\bTARI\b", r"IMPOSTA", r"AGENZIA (DELLE )?ENTRATE", r"\bIRPEF\b", r"CANONE RAI", r"TASSA", r"MULTA", r"CONTRAVVENZ", r"\bPAGOPA\b", r"\b730\b", r"ACI - "]),
 ("Investimenti", [r"\bPAC\b", r"VERSAMENTO FONDO", r"SOTTOSCRIZ", r"\bETF\b", r"BTP\b", r"FONDO PENSIONE"]),
 ("Abbonamenti e digitale", [r"^SKY\b", r"NETFLIX", r"\bDAZN\b", r"SPOTIFY", r"APPLE", r"ICLOUD", r"GOOGLE", r"AMAZON PRIME", r"PRIME VIDEO", r"DISNEY", r"NOW TV", r"ARUBA", r"FILESONIC", r"WUPLOAD", r"MICROSOFT", r"OFFICE 365", r"ABB\.", r"ABBONAMENTO", r"RICARICA", r"TIM\b", r"VODAFONE", r"WIND", r"ILIAD", r"FASTWEB", r"\bESIM\b", r"HOLAFLY", r"TRAVELSIM", r"APP STORE", r"PLAYSTATION", r"CHATGPT", r"OPENAI", r"CLAUDE", r"ANTHROPIC", r"YOUTUBE", r"AUDIBLE", r"KINDLE", r"MONDADORI", r"FOCUS", r"CORRIERE", r"GAZZETTA", r"SOLE 24", r"LINKEDIN", r"DROPBOX", r"NORDVPN", r"VPN"]),
 ("Vino e cantina", [r"\bVINO\b", r"\bVINI\b", r"ENOTECA", r"WINE", r"CANTINA", r"BOTTIGLIE", r"MAGNUM", r"BAROLO", r"BARBARESCO", r"AMARONE", r"BRUNELLO", r"CHAMPAGNE", r"ORNELLAIA", r"SASSICAIA", r"TIGNANELLO", r"PASSIONEVINO", r"VINO\.COM", r"TANNICO", r"XTRAWINE", r"CALLMEWINE", r"VINATIS", r"BOTTIGLIERIA", r"ONAF", r"\bAIS\b", r"SOMMELIER", r"DEGUSTAZ", r"VIGNET", r"TENUTA", r"CHATEAU", r"DOMAINE", r"COURVOISIER", r"COGNAC", r"WHISK", r"GRAPPA", r"RHUM", r"\bRUM\b", r"GIN\b", r"MASI\b", r"VIVINO", r"CORTILIA"]),
 ("Ristoranti e bar", [r"RISTORANTE", r"\bREST\.", r"RESTAURANT", r"TRATTORIA", r"OSTERIA", r"PIZZ", r"\bBAR\b", r"CAFF", r"CAFE", r"APERITIVO", r"\bCENA\b", r"PRANZO", r"GASTROPUB", r"\bPUB\b", r"SUSHI", r"BURGER", r"MC ?DONALD", r"AUTOGRILL", r"STARBUCKS", r"GELAT", r"PASTICC", r"BISTRO", r"ROOFTOP", r"LOUNGE", r"KITCHEN", r"TAVERN", r"LOCANDA", r"BRASSERIE", r"DELIVEROO", r"JUST ?EAT", r"GLOVO", r"UBER ?EATS", r"BIRRERIA", r"ENOTAVOLA", r"STEAK", r"GRILL", r"KEBAB", r"RAMEN", r"TAPAS", r"VOUCHER CENA", r"CUISTO", r"DINER", r"BRUNCH", r"COLAZIONE"]),
 ("Spesa alimentare", [r"ESSELUNGA", r"CONAD", r"COOP\b", r"CARREFOUR", r"LIDL", r"\bPAM\b", r"IPER", r"SUPERMERCAT", r"U2\b", r"\bSPAR\b", r"EUROSPIN", r"PENNY", r"ALDI\b", r"TIGROS", r"BENNET", r"MACELLERIA", r"PANETTERIA", r"PANIFICIO", r"FRUTTA", r"SALUMERIA", r"GASTRONOMIA", r"PESCHERIA", r"SAPORE DI MARE", r"TESCO", r"AUCHAN", r"SIMPLY", r"NATURASI", r"EATALY", r"PECK\b", r"BOTTEGA", r"ALIMENTAR", r"MERCATO", r"\bDM\b", r"ROSSMANN", r"PRIVALIA"]),
 ("Auto e moto", [r"RIFORNIMENTO", r"CARBURANTE", r"BENZINA", r"\bENI\b", r"\bESSO\b", r"\bQ8\b", r"\bIP\b", r"TAMOIL", r"SHELL", r"TOTAL", r"\bERG\b", r"FASTPAY", r"TELEPASS", r"PEDAGGI", r"AUTOSTRAD", r"PARCHEGG", r"PARKING", r"PARKOS", r"PARK\b", r"EASYPARK", r"TAGLIANDO", r"PNEUMATIC", r"GOMM", r"CARROZZ", r"OFFICINA", r"AUTOLAVAGG", r"AUDI", r"GOLF\b", r"SHIVER", r"APRILIA", r"PROXAUTO", r"REVISIONE", r"MECCANIC", r"MOTO\b", r"AUTO\b", r"CAMMI&BERETTA", r"RASCHIANI", r"SONAX", r"NOLEGGIO AUTO", r"DISCOVERCARS", r"RENTALCARS", r"HERTZ", r"AVIS\b", r"EUROPCAR", r"SIXT", r"TARGA", r"CAR WASH"]),
 ("Viaggi e vacanze", [r"HOTEL", r"BOOKING", r"AIRBNB", r"EXPEDIA", r"RYANAIR", r"EASYJET", r"WIZZ", r"ALITALIA", r"\bITA AIRWAYS", r"LUFTHANSA", r"EMIRATES", r"QATAR", r"VOLO", r"VOLI\b", r"AEROPORT", r"AIRPORT", r"TRENITALIA", r"ITALO\b", r"TRENO", r"\bONCF\b", r"UBER\b", r"CAREEM", r"TAXI", r"BOLT\b", r"\bLODGE\b", r"RESORT", r"B&B", r"\bB & B", r"OSTELLO", r"HOSTEL", r"VACANZA", r"SETTIMANA BIANCA", r"SKI.?PASS", r"DOLOMITISUPERSKI", r"FUNIVIA", r"TICKET INGRESSO", r"MUSEO", r"MUSEUM", r"TOUR\b", r"ESCURSION", r"TRAGHETT", r"FERRY", r"CROCIERA", r"APPART", r"RIFUGIO", r"AGRITURISMO", r"VIAGGI", r"TRAVEL", r"MARKETS", r"NEURON", r"E-SCOOTER", r"LIME\b", r"METRO\b", r"VISTO\b", r"VISA ONLINE", r"ESTA\b", r"BAGAGLI"]),
 ("Salute e benessere", [r"FARMACI", r"PARAFARM", r"\bDR\.", r"DOTT", r"MEDIC", r"VISITA", r"ECOGRAF", r"ESAMI", r"ANALISI", r"OSPEDAL", r"AUSL", r"\bASL\b", r"CLINIC", r"DENTIST", r"ODONTO", r"OCULIST", r"OTTIC", r"LENTI", r"LENTE", r"FISIOTER", r"KINESIS", r"OSTEOPAT", r"MASSAGG", r"TICKET", r"INTEGRATOR", r"REDCARE", r"FARMAWEB", r"NUTRIBAY", r"BIOTECH", r"PROTEIN", r"POWERHOUSE", r"CENTRO REDI", r"IMAGING", r"RADIOLOG", r"LABORATORIO", r"HAIR CLINIC", r"\bSPA\b", r"TERME", r"BENESSERE"]),
 ("Sport e palestra", [r"PALESTRA", r"FITNESS", r"ACROBATIC", r"GYM", r"CROSSFIT", r"PISCINA", r"TENNIS", r"PADEL", r"GOLF CLUB", r"DECATHLON", r"SPORT", r"SCI\b", r"SNOWBOARD", r"BICI", r"CICLO", r"RUNNING", r"MARATONA", r"COLMAR", r"ISCRIZIONE GARA", r"\bCAI\b", r"ARRAMPIC", r"HOBBY SPORT", r"G-HEAT"]),
 ("Abbigliamento e cura della persona", [r"PARRUCCH", r"BARBIER", r"TAGLIO", r"ESTETIST", r"PROFUM", r"SEPHORA", r"DOUGLAS", r"CREMA", r"DEODORANT", r"COSMET", r"GUESS", r"TOMMY", r"HILFIGER", r"FOOT LOCKER", r"ZARA\b", r"H&M", r"BENETTON", r"HARMONT", r"REPLAY", r"LEVI", r"NIKE", r"ADIDAS", r"SCARPE", r"CALZATUR", r"T-SHIRT", r"CAMICI", r"GIACCA", r"PIUMINO", r"MAGLION", r"CARDIGAN", r"PANTALON", r"JEANS", r"ABBIGLIAM", r"BOUTIQUE", r"OUTLET", r"ORIOCENTER", r"SARTO", r"SARTTORE", r"OCCHIALI", r"OROLOG", r"BORSA", r"CINTURA", r"ZALANDO", r"YOOX", r"PICCADILLY", r"ELLIS PARK", r"OLIMPIA", r"SLIP", r"COSTUM", r"UNDERWEAR", r"HAIRCARE", r"COLLISTAR", r"CLASS PARRUCCHIERI"]),
 ("Regali e donazioni", [r"REGAL", r"LISTA NOZZE", r"DONAZ", r"FILO D'ORO", r"BENEFICEN", r"ONLUS", r"UNICEF", r"EMERGENCY", r"AIRC", r"TELETHON", r"FIORI", r"FIORAIO", r"VOUCHER", r"NATALE", r"COMPLEANNO", r"BOMBONIER", r"MEDICI SENZA"]),
 ("Casa e utenze", [r"ENEL", r"\bA2A\b", r"IREN", r"HERA\b", r"GAS\b", r"LUCE\b", r"ACQUA\b", r"BOLLETT", r"CONDOMIN", r"AFFITTO", r"MUTUO", r"IKEA", r"LEROY", r"BRICO", r"OBI\b", r"MOBIL", r"ARREDA", r"ELETTRODOM", r"DELONGHI", r"UNIEURO", r"MEDIAWORLD", r"EURONICS", r"DARTY", r"MONCLICK", r"TRONY", r"CARTUCCIA", r"STAMPANTE", r"LAMPAD", r"IDRAULIC", r"ELETTRICIST", r"PULIZI", r"LAVANDERIA", r"TINTORIA", r"FERRAMENTA", r"CASALINGH", r"QUOTA APPART", r"SPESE CONDOM", r"TENDE", r"DECODER", r"TV\b", r"LOVEOFFICE", r"CANCELLERIA", r"RACCOGLITORI"]),
]

# Operazioni che sono INVESTIMENTI e non spese: alimentazione fondi, PAC, acquisto di azioni/obbligazioni…
INVESTIMENTI = [r"SOTTOSCRIZ", r"\bSOTT\.", r"COMPRAVENDITA", r"ACQUISTO\s+(DI\s+)?TITOL", r"\bACQ\.?\s+TITOL",
                r"ACQUISTO\s+(AZION|OBBLIGAZ|ETF|FOND|BTP|CERTIFIC)", r"\bPAC\b", r"PIANO\s+(DI\s+)?ACCUMULO",
                r"VERSAMENTO\s+(AGGIUNTIVO|FONDO|PIANO|PAC|PREMIO|POLIZZA)", r"\bSICAV\b", r"\bETF\b",
                r"\bOBBLIGAZION", r"\bAZIONI\b", r"\bBTP\b", r"\bBSKT/", r"CERTIFICAT[OI]\s+(DI\s+)?INVESTIMENT", r"\bSWITCH\b", r"FONDO\s+PENSIONE",
                r"\bFOND[OI]\s+(COMUNE|D.INVESTIMENTO|INVESTIMENTO)", r"\bTITOLI\s*-\s*SOTT"]
# (le rate del P-Plan e i premi delle polizze non sono investimenti: vedi categoria_assicurativa)
_NON_INVESTIMENTI = [r"RITENUTA", r"\bRIT\.", r"IMPOSTA", r"BOLLO", r"COMMISSION", r"CEDOL", r"DIVIDEND",
                     r"CANONE", r"INTERESS"]
_INV = [re.compile(p) for p in INVESTIMENTI]
_NON_INV = [re.compile(p) for p in _NON_INVESTIMENTI]


def e_investimento(testo: str) -> bool:
    """True se il testo descrive un acquisto di strumenti finanziari (non una spesa né un premio assicurativo)."""
    t = (testo or "").upper()
    if categoria_assicurativa(t):
        return False
    return any(p.search(t) for p in _INV) and not any(p.search(t) for p in _NON_INV)


# --------------------------------------------------------------------------
# Prodotti assicurativi: né spese correnti, né tasse, né investimenti
# --------------------------------------------------------------------------
# premi di polizze vita / risparmio e piani pensionistici in forma assicurativa (PIP)
_POLIZZE_VITA = [r"GENERALI\.IT", r"GENERALI ITALIA", r"PREMIO VITA", r"\bUCI\s+LIF", r"\bULI\s+RATA",
                 r"P-?PLAN", r"CISALPINA", r"ADDEBITO RATA ASSICURAZIONE", r"\bPIP\b", r"UNIT.?LINKED"]
# coperture di protezione: LTC, viaggio, sport, auto, casa, salute…
_PROTEZIONE = [r"ASSICURAZ", r"ASSICUR\s+AZION", r"\bASSIC\.", r"POLIZZA", r"LUNGAVITA", r"\bLTC\b", r"ASSIVIA", r"24H\s*ASSISTANCE",
               r"MULTISPORT", r"HEYMONDO", r"GENIALLOYD", r"REALE MUTUA", r"UNIPOL", r"\bAXA\b", r"ZURICH",
               r"LINEAR\b", r"PRIMA\.IT", r"VERTI\b", r"CONTE\.IT", r"GENERTEL", r"\bAMV\b"]
_NON_ASSICURAZIONI = [r"SINISTRO", r"RIMBORS", r"LIQUIDAZ", r"RISCATTO", r"SICAV", r"GLOBAL INVESTORS"]
_VITA = [re.compile(p) for p in _POLIZZE_VITA]
_PROT = [re.compile(p) for p in _PROTEZIONE]
_NON_ASS = [re.compile(p) for p in _NON_ASSICURAZIONI]
CAT_POLIZZE_VITA = "Polizze vita e previdenza"
CAT_PROTEZIONE = "Assicurazioni"


def categoria_assicurativa(testo: str) -> str | None:
    """Categoria per un premio assicurativo pagato, oppure None."""
    t = (testo or "").upper()
    if any(p.search(t) for p in _NON_ASS):
        return None
    if any(p.search(t) for p in _VITA):
        return CAT_POLIZZE_VITA
    if any(p.search(t) for p in _PROT):
        return CAT_PROTEZIONE
    return None


# Entrate che sono solo rientro di capitale investito (vendite, rimborsi di titoli e fondi): non sono reddito
DISINVESTIMENTI = [r"COMPRAVENDITA", r"\bVENDITA\s+(DI\s+)?(TITOL|AZION|OBBLIGAZ|FOND|QUOTE|ETF)", r"^VENDITA\b",
                   r"RIMBORSO\s+(TITOL|FOND|QUOTE|OBBLIGAZ|SICAV|POLIZZA)", r"\bRIMB\.\s*(SICAV|SGR|FOND)", r"RISCATTO", r"DISINVEST",
                   r"\bSWITCH\b", r"\bSICAV\b", r"LIQUIDAZIONE\s+(QUOTE|FOND|POLIZZA)", r"SCADENZA\s+(TITOL|BTP|OBBLIG)"]
_DIS = [re.compile(p) for p in DISINVESTIMENTI]
_NON_DIS = [re.compile(p) for p in (r"CEDOL", r"DIVIDEND", r"PROVENTI", r"INTERESS", r"STIPEND")]


def e_disinvestimento(testo: str) -> bool:
    t = (testo or "").upper()
    return any(p.search(t) for p in _DIS) and not any(p.search(t) for p in _NON_DIS)


_COMPILATE = [(c, [re.compile(p) for p in ps]) for c, ps in REGOLE]


def categoria_da_regole(descrizione: str):
    d = (descrizione or "").upper()
    if cat := categoria_assicurativa(d):
        return cat
    if e_investimento(d):
        return "Investimenti"
    for categoria, schemi in _COMPILATE:
        if any(s.search(d) for s in schemi):
            return categoria
    return None


# --------------------------------------------------------------------------
# Rettifiche: movimenti che non sono entrate/uscite a sé, ma riducono un'altra voce
# --------------------------------------------------------------------------
# entrate che riducono un costo (sconti, abbuoni, rimborsi del fondo sanitario)
_RIDUZIONI_COSTO = [
    (re.compile(r"SCONTO\s+CANONE|ABBUONO\s+COMM|ABBUONO\s+CANONE|RETTIFICA\s+COMMISSION"), "Commissioni bancarie"),
    (re.compile(r"FONDO\s+ASSISTENZA\s+SANITARIA|\bFASI\b"), "Salute e benessere"),
]
# uscite che riducono una rendita (tasse trattenute su dividendi, cedole, interessi, plusvalenze)
_TASSE_SU_RENDITE = re.compile(r"RITENUTA|\bRIT\.|CAPITAL\s+GAIN|PLUSVALENZ|IMPOSTA\s+SOSTITUTIVA|TASSAZIONE\s+PROVENTI")


def categoria_rettifica(testo: str, entrata: bool) -> str | None:
    """Categoria a cui il movimento va sottratto (importo negativo), oppure None se è un movimento normale."""
    t = (testo or "").upper()
    if entrata:
        for schema, categoria in _RIDUZIONI_COSTO:
            if schema.search(t):
                return categoria
        return None
    if _TASSE_SU_RENDITE.search(t) and "BOLLO" not in t:
        return "Rendite finanziarie"
    return None
