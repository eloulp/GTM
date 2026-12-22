"""Complete official ISO 3166-1 alpha-2 / alpha-3 country resolution (Spanish + aliases)."""

from __future__ import annotations

import re
import unicodedata

# Official ISO 3166-1 (alpha-2, alpha-3) mapped from Spanish canonical names and common aliases.
_OFFICIAL_COUNTRY_ENTRIES: tuple[tuple[str, str, str], ...] = (
    ("Afganistán", "AF", "AFG"),
    ("Albania", "AL", "ALB"),
    ("Alemania", "DE", "DEU"),
    ("Andorra", "AD", "AND"),
    ("Angola", "AO", "AGO"),
    ("Anguila", "AI", "AIA"),
    ("Antártida", "AQ", "ATA"),
    ("Antigua y Barbuda", "AG", "ATG"),
    ("Arabia Saudita", "SA", "SAU"),
    ("Arabia Saudí", "SA", "SAU"),
    ("Argelia", "DZ", "DZA"),
    ("Argentina", "AR", "ARG"),
    ("Armenia", "AM", "ARM"),
    ("Aruba", "AW", "ABW"),
    ("Australia", "AU", "AUS"),
    ("Austria", "AT", "AUT"),
    ("Azerbaiyán", "AZ", "AZE"),
    ("Bahamas", "BS", "BHS"),
    ("Bangladés", "BD", "BGD"),
    ("Bangladesh", "BD", "BGD"),
    ("Barbados", "BB", "BRB"),
    ("Baréin", "BH", "BHR"),
    ("Bahréin", "BH", "BHR"),
    ("Bélgica", "BE", "BEL"),
    ("Belice", "BZ", "BLZ"),
    ("Benín", "BJ", "BEN"),
    ("Bermudas", "BM", "BMU"),
    ("Bielorrusia", "BY", "BLR"),
    ("Birmania", "MM", "MMR"),
    ("Myanmar", "MM", "MMR"),
    ("Bolivia", "BO", "BOL"),
    ("Bonaire, San Eustaquio y Saba", "BQ", "BES"),
    ("Bosnia y Herzegovina", "BA", "BIH"),
    ("Botsuana", "BW", "BWA"),
    ("Botswana", "BW", "BWA"),
    ("Brasil", "BR", "BRA"),
    ("Brazil", "BR", "BRA"),
    ("Brunéi", "BN", "BRN"),
    ("Bulgaria", "BG", "BGR"),
    ("Burkina Faso", "BF", "BFA"),
    ("Burundi", "BI", "BDI"),
    ("Bután", "BT", "BTN"),
    ("Cabo Verde", "CV", "CPV"),
    ("Camboya", "KH", "KHM"),
    ("Camerún", "CM", "CMR"),
    ("Canadá", "CA", "CAN"),
    ("Catar", "QA", "QAT"),
    ("Qatar", "QA", "QAT"),
    ("Chad", "TD", "TCD"),
    ("Chile", "CL", "CHL"),
    ("China", "CN", "CHN"),
    ("Chipre", "CY", "CYP"),
    ("Ciudad del Vaticano", "VA", "VAT"),
    ("Vaticano", "VA", "VAT"),
    ("Colombia", "CO", "COL"),
    ("Comoras", "KM", "COM"),
    ("Congo", "CG", "COG"),
    ("República del Congo", "CG", "COG"),
    ("República Democrática del Congo", "CD", "COD"),
    ("Corea del Norte", "KP", "PRK"),
    ("Corea del Sur", "KR", "KOR"),
    ("Costa de Marfil", "CI", "CIV"),
    ("Costa Rica", "CR", "CRI"),
    ("Croacia", "HR", "HRV"),
    ("Cuba", "CU", "CUB"),
    ("Curazao", "CW", "CUW"),
    ("Dinamarca", "DK", "DNK"),
    ("Dominica", "DM", "DMA"),
    ("Ecuador", "EC", "ECU"),
    ("Egipto", "EG", "EGY"),
    ("El Salvador", "SV", "SLV"),
    ("Emiratos Árabes Unidos", "AE", "ARE"),
    ("Eritrea", "ER", "ERI"),
    ("Eslovaquia", "SK", "SVK"),
    ("Eslovenia", "SI", "SVN"),
    ("España", "ES", "ESP"),
    ("Spain", "ES", "ESP"),
    ("Estados Unidos", "US", "USA"),
    ("Estados Unidos de América", "US", "USA"),
    ("EE. UU.", "US", "USA"),
    ("EEUU", "US", "USA"),
    ("USA", "US", "USA"),
    ("United States", "US", "USA"),
    ("Estonia", "EE", "EST"),
    ("Esuatini", "SZ", "SWZ"),
    ("Suazilandia", "SZ", "SWZ"),
    ("Etiopía", "ET", "ETH"),
    ("Filipinas", "PH", "PHL"),
    ("Finlandia", "FI", "FIN"),
    ("Fiyi", "FJ", "FJI"),
    ("Fiji", "FJ", "FJI"),
    ("Francia", "FR", "FRA"),
    ("France", "FR", "FRA"),
    ("Gabón", "GA", "GAB"),
    ("Gambia", "GM", "GMB"),
    ("Georgia", "GE", "GEO"),
    ("Ghana", "GH", "GHA"),
    ("Gibraltar", "GI", "GIB"),
    ("Granada", "GD", "GRD"),
    ("Grecia", "GR", "GRC"),
    ("Groenlandia", "GL", "GRL"),
    ("Guadalupe", "GP", "GLP"),
    ("Guam", "GU", "GUM"),
    ("Guatemala", "GT", "GTM"),
    ("Guayana Francesa", "GF", "GUF"),
    ("Guernsey", "GG", "GGY"),
    ("Guinea", "GN", "GIN"),
    ("Guinea-Bisáu", "GW", "GNB"),
    ("Guinea Ecuatorial", "GQ", "GNQ"),
    ("Guyana", "GY", "GUY"),
    ("Haití", "HT", "HTI"),
    ("Honduras", "HN", "HND"),
    ("Hong Kong", "HK", "HKG"),
    ("Hungría", "HU", "HUN"),
    ("India", "IN", "IND"),
    ("Indonesia", "ID", "IDN"),
    ("Irak", "IQ", "IRQ"),
    ("Iraq", "IQ", "IRQ"),
    ("Irán", "IR", "IRN"),
    ("Irlanda", "IE", "IRL"),
    ("Isla Bouvet", "BV", "BVT"),
    ("Isla de Man", "IM", "IMN"),
    ("Isla de Navidad", "CX", "CXR"),
    ("Isla Norfolk", "NF", "NFK"),
    ("Islandia", "IS", "ISL"),
    ("Islas Åland", "AX", "ALA"),
    ("Islas Caimán", "KY", "CYM"),
    ("Islas Cocos", "CC", "CCK"),
    ("Islas Cook", "CK", "COK"),
    ("Islas Feroe", "FO", "FRO"),
    ("Islas Georgias del Sur y Sandwich del Sur", "GS", "SGS"),
    ("Islas Heard y McDonald", "HM", "HMD"),
    ("Islas Malvinas", "FK", "FLK"),
    ("Islas Marianas del Norte", "MP", "MNP"),
    ("Islas Marshall", "MH", "MHL"),
    ("Islas Pitcairn", "PN", "PCN"),
    ("Islas Salomón", "SB", "SLB"),
    ("Islas Turcas y Caicos", "TC", "TCA"),
    ("Islas Ultramarinas Menores de Estados Unidos", "UM", "UMI"),
    ("Islas Vírgenes Británicas", "VG", "VGB"),
    ("Islas Vírgenes de los Estados Unidos", "VI", "VIR"),
    ("Israel", "IL", "ISR"),
    ("Italia", "IT", "ITA"),
    ("Italy", "IT", "ITA"),
    ("Jamaica", "JM", "JAM"),
    ("Japón", "JP", "JPN"),
    ("Japan", "JP", "JPN"),
    ("Jersey", "JE", "JEY"),
    ("Jordania", "JO", "JOR"),
    ("Kazajistán", "KZ", "KAZ"),
    ("Kenia", "KE", "KEN"),
    ("Kenya", "KE", "KEN"),
    ("Kirguistán", "KG", "KGZ"),
    ("Kiribati", "KI", "KIR"),
    ("Kuwait", "KW", "KWT"),
    ("Laos", "LA", "LAO"),
    ("Lesoto", "LS", "LSO"),
    ("Letonia", "LV", "LVA"),
    ("Líbano", "LB", "LBN"),
    ("Liberia", "LR", "LBR"),
    ("Libia", "LY", "LBY"),
    ("Liechtenstein", "LI", "LIE"),
    ("Lituania", "LT", "LTU"),
    ("Luxemburgo", "LU", "LUX"),
    ("Macao", "MO", "MAC"),
    ("Macedonia del Norte", "MK", "MKD"),
    ("Madagascar", "MG", "MDG"),
    ("Malasia", "MY", "MYS"),
    ("Malaui", "MW", "MWI"),
    ("Malawi", "MW", "MWI"),
    ("Maldivas", "MV", "MDV"),
    ("Malí", "ML", "MLI"),
    ("Malta", "MT", "MLT"),
    ("Marruecos", "MA", "MAR"),
    ("Martinica", "MQ", "MTQ"),
    ("Mauricio", "MU", "MUS"),
    ("Mauritania", "MR", "MRT"),
    ("Mayotte", "YT", "MYT"),
    ("México", "MX", "MEX"),
    ("Mexico", "MX", "MEX"),
    ("Micronesia", "FM", "FSM"),
    ("Moldavia", "MD", "MDA"),
    ("Mónaco", "MC", "MCO"),
    ("Mongolia", "MN", "MNG"),
    ("Montenegro", "ME", "MNE"),
    ("Montserrat", "MS", "MSR"),
    ("Mozambique", "MZ", "MOZ"),
    ("Namibia", "NA", "NAM"),
    ("Nauru", "NR", "NRU"),
    ("Nepal", "NP", "NPL"),
    ("Nicaragua", "NI", "NIC"),
    ("Níger", "NE", "NER"),
    ("Nigeria", "NG", "NGA"),
    ("Niue", "NU", "NIU"),
    ("Noruega", "NO", "NOR"),
    ("Nueva Caledonia", "NC", "NCL"),
    ("Nueva Zelanda", "NZ", "NZL"),
    ("Omán", "OM", "OMN"),
    ("Países Bajos", "NL", "NLD"),
    ("Holanda", "NL", "NLD"),
    ("Pakistán", "PK", "PAK"),
    ("Palaos", "PW", "PLW"),
    ("Palestina", "PS", "PSE"),
    ("Panamá", "PA", "PAN"),
    ("Panama", "PA", "PAN"),
    ("Papúa Nueva Guinea", "PG", "PNG"),
    ("Paraguay", "PY", "PRY"),
    ("Perú", "PE", "PER"),
    ("Peru", "PE", "PER"),
    ("Polinesia Francesa", "PF", "PYF"),
    ("Polonia", "PL", "POL"),
    ("Portugal", "PT", "PRT"),
    ("Puerto Rico", "PR", "PRI"),
    ("Reino Unido", "GB", "GBR"),
    ("Gran Bretaña", "GB", "GBR"),
    ("Inglaterra", "GB", "GBR"),
    ("United Kingdom", "GB", "GBR"),
    ("UK", "GB", "GBR"),
    ("República Centroafricana", "CF", "CAF"),
    ("República Checa", "CZ", "CZE"),
    ("Chequia", "CZ", "CZE"),
    ("República Dominicana", "DO", "DOM"),
    ("Reunión", "RE", "REU"),
    ("Ruanda", "RW", "RWA"),
    ("Rumania", "RO", "ROU"),
    ("Rumanía", "RO", "ROU"),
    ("Rusia", "RU", "RUS"),
    ("Federación de Rusia", "RU", "RUS"),
    ("Sáhara Occidental", "EH", "ESH"),
    ("Samoa", "WS", "WSM"),
    ("Samoa Americana", "AS", "ASM"),
    ("San Bartolomé", "BL", "BLM"),
    ("San Cristóbal y Nieves", "KN", "KNA"),
    ("San Marino", "SM", "SMR"),
    ("San Martín (parte francesa)", "MF", "MAF"),
    ("San Martín (parte neerlandesa)", "SX", "SXM"),
    ("San Pedro y Miquelón", "PM", "SPM"),
    ("San Vicente y las Granadinas", "VC", "VCT"),
    ("Santa Elena, Ascensión y Tristán de Acuña", "SH", "SHN"),
    ("Santa Lucía", "LC", "LCA"),
    ("Santo Tomé y Príncipe", "ST", "STP"),
    ("Senegal", "SN", "SEN"),
    ("Serbia", "RS", "SRB"),
    ("Seychelles", "SC", "SYC"),
    ("Sierra Leona", "SL", "SLE"),
    ("Singapur", "SG", "SGP"),
    ("Siria", "SY", "SYR"),
    ("Somalia", "SO", "SOM"),
    ("Sri Lanka", "LK", "LKA"),
    ("Sudáfrica", "ZA", "ZAF"),
    ("Sudán", "SD", "SDN"),
    ("Sudán del Sur", "SS", "SSD"),
    ("Suecia", "SE", "SWE"),
    ("Suiza", "CH", "CHE"),
    ("Surinam", "SR", "SUR"),
    ("Svalbard y Jan Mayen", "SJ", "SJM"),
    ("Tailandia", "TH", "THA"),
    ("Taiwán", "TW", "TWN"),
    ("Tanzania", "TZ", "TZA"),
    ("Tayikistán", "TJ", "TJK"),
    ("Territorio Británico del Océano Índico", "IO", "IOT"),
    ("Territorios Australes Franceses", "TF", "ATF"),
    ("Timor Oriental", "TL", "TLS"),
    ("Togo", "TG", "TGO"),
    ("Tokelau", "TK", "TKL"),
    ("Tonga", "TO", "TON"),
    ("Trinidad y Tobago", "TT", "TTO"),
    ("Túnez", "TN", "TUN"),
    ("Turkmenistán", "TM", "TKM"),
    ("Turquía", "TR", "TUR"),
    ("Türkiye", "TR", "TUR"),
    ("Tuvalu", "TV", "TUV"),
    ("Ucrania", "UA", "UKR"),
    ("Uganda", "UG", "UGA"),
    ("Uruguay", "UY", "URY"),
    ("Uzbekistán", "UZ", "UZB"),
    ("Vanuatu", "VU", "VUT"),
    ("Venezuela", "VE", "VEN"),
    ("Vietnam", "VN", "VNM"),
    ("Wallis y Futuna", "WF", "WLF"),
    ("Yemen", "YE", "YEM"),
    ("Yibuti", "DJ", "DJI"),
    ("Zambia", "ZM", "ZMB"),
    ("Zimbabue", "ZW", "ZWE"),
)

# Non-sovereign regional groupings present in Talaia exports (internal 2-letter code CM avoids CA=Canada).
_EXTRA_REGION_ENTRIES: tuple[tuple[str, str, str], ...] = (
    ("Centroamérica", "CM", "CAM"),
)

COUNTRY_ISO2: dict[str, str] = {}
COUNTRY_ISO3: dict[str, str] = {}
_NORM_TO_CODES: dict[str, tuple[str, str]] = {}
_CONNECTOR_WORDS = {"de", "del", "la", "las", "los", "y", "and", "of", "the"}


def _strip_accents(text: str) -> str:
    return "".join(
        ch for ch in unicodedata.normalize("NFKD", text) if not unicodedata.combining(ch)
    )


def _norm_key(text: str) -> str:
    cleaned = " ".join(_strip_accents(text).strip().lower().split())
    return cleaned


for _name, _iso2, _iso3 in _OFFICIAL_COUNTRY_ENTRIES:
    COUNTRY_ISO2[_name] = _iso2
    COUNTRY_ISO3[_name] = _iso3
    _NORM_TO_CODES[_norm_key(_name)] = (_iso2, _iso3)

for _name, _iso2, _iso3 in _EXTRA_REGION_ENTRIES:
    _NORM_TO_CODES[_norm_key(_name)] = (_iso2, _iso3)


def resolve_country_codes(country_name: str | None) -> tuple[str, str]:
    """Return (iso2, iso3) for a country or geographic region, with safe fallback."""
    raw = (country_name or "").strip()
    if not raw:
        return "", ""

    norm = _norm_key(raw)
    if norm in _NORM_TO_CODES:
        return _NORM_TO_CODES[norm]

    words = [
        w
        for w in re.split(r"[^a-zA-Z]+", _strip_accents(raw))
        if w and w.lower() not in _CONNECTOR_WORDS
    ]
    if not words:
        return "", ""

    if len(words) == 1:
        iso2 = words[0][:2].upper().ljust(2, "X")
        iso3 = words[0][:3].upper().ljust(3, "X")
    elif len(words) == 2:
        iso2 = (words[0][0] + words[1][0]).upper()
        iso3 = (words[0][0] + words[1][:2]).upper()
    else:
        iso2 = "".join(w[0] for w in words[:2]).upper()
        iso3 = "".join(w[0] for w in words[:3]).upper()
    return iso2, iso3


def resolve_country_iso2(country_name: str | None) -> str:
    """Return official ISO 3166-1 alpha-2 code (or regional/fallback 2-letter code)."""
    return resolve_country_codes(country_name)[0]


def resolve_country_iso3(country_name: str | None) -> str:
    """Return official ISO 3166-1 alpha-3 code (used by Plotly choropleth maps)."""
    return resolve_country_codes(country_name)[1]
