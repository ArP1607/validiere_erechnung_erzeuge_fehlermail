"""
erechnung_fehlermail.py
=======================
Prüft ZUGFeRD-PDFs und XRechnungen (CII/UBL) auf §14 UStG Pflichtfelder,
extrahiert Lieferanten-E-Mail, erstellt PDF-Schnappschuss der Fehlerseite
und öffnet einen Outlook-Entwurf (win32com) – ohne automatischen Versand.

Aufruf:
    python erechnung_fehlermail.py <datei.pdf|datei.xml>
    python erechnung_fehlermail.py <datei.pdf|datei.xml> --lieferant-nr 12345

Voraussetzungen (Windows):
    pip install factur-x lxml pymupdf pywin32
"""

import sys
import os
import re
import tempfile
import argparse
from pathlib import Path
from lxml import etree

# ── Namespaces ────────────────────────────────────────────────────────────────

NS_CII = {
    "rsm": "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100",
    "ram": "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100",
    "udt": "urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100",
}

NS_UBL = {
    "cbc": "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2",
    "cac": "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
}

# ── §14 UStG Pflichtfelder: (Bezeichnung, XPath_CII, XPath_UBL, BT-Nr) ──────
# Felder mit XPath_UBL=None werden bei UBL gesondert behandelt.

PFLICHTFELDER_CII = [
    # (label, xpath_prüfung, bt, xpath_anzeige_baywa_guideline)
    # Prüf-XPath: kurzes .//ram: – funktioniert unabhängig von Namespace-Prefix-Varianten
    # Anzeige-XPath: BayWa-Guideline-Pfad (in Mail sichtbar)

    ("Fortlaufende Rechnungsnummer",
     ".//rsm:ExchangedDocument/ram:ID",
     "BT-1",
     "/CrossIndustryInvoice/ExchangedDocument/ID"),

    ("Rechnungsdatum (Ausstellungsdatum)",
     ".//rsm:ExchangedDocument/ram:IssueDateTime/udt:DateTimeString",
     "BT-2",
     "/CrossIndustryInvoice/ExchangedDocument/IssueDateTime/DateTimeString"),

    ("Name des Leistungserbringers (Lieferant)",
     ".//ram:SellerTradeParty/ram:Name",
     "BT-27",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/SellerTradeParty/Name"),

    ("Anschrift des Leistungserbringers – Straße",
     ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:LineOne",
     "BT-35",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/SellerTradeParty/PostalTradeAddress/LineOne"),

    ("Anschrift des Leistungserbringers – PLZ",
     ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:PostcodeCode",
     "BT-38",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/SellerTradeParty/PostalTradeAddress/PostcodeCode"),

    ("Anschrift des Leistungserbringers – Ort",
     ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:CityName",
     "BT-37",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/SellerTradeParty/PostalTradeAddress/CityName"),

    ("Anschrift des Leistungserbringers – Land",
     ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:CountryID",
     "BT-40",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/SellerTradeParty/PostalTradeAddress/CountryID"),

    ("USt-IdNr. (BT-48, schemeID='VA') oder Steuernummer (BT-32, schemeID='FC') des Leistungserbringers",
     [
         ".//ram:SellerTradeParty/ram:SpecifiedTaxRegistration[ram:ID[@schemeID='VA']]/ram:ID",
         ".//ram:SellerTradeParty/ram:SpecifiedTaxRegistration[ram:ID[@schemeID='FC']]/ram:ID",
     ],
     "BT-48/BT-32",
     "USt-IdNr.: /CrossIndustryInvoice/.../SellerTradeParty/SpecifiedTaxRegistration/ID[@schemeID='VA']\n"
     "Steuernummer: /CrossIndustryInvoice/.../SellerTradeParty/SpecifiedTaxRegistration/ID[@schemeID='FC']"),

    ("Name des Leistungsempfängers (Auftraggeber)",
     ".//ram:BuyerTradeParty/ram:Name",
     "BT-44",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/BuyerTradeParty/Name"),

    ("Anschrift des Leistungsempfängers – Straße",
     ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:LineOne",
     "BT-50",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/BuyerTradeParty/PostalTradeAddress/LineOne"),

    ("Anschrift des Leistungsempfängers – PLZ",
     ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:PostcodeCode",
     "BT-53",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/BuyerTradeParty/PostalTradeAddress/PostcodeCode"),

    ("Anschrift des Leistungsempfängers – Ort",
     ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:CityName",
     "BT-52",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/BuyerTradeParty/PostalTradeAddress/CityName"),

    ("Anschrift des Leistungsempfängers – Land",
     ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:CountryID",
     "BT-55",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/BuyerTradeParty/PostalTradeAddress/CountryID"),

    ("Liefer-/Leistungsdatum",
     [
         # Prio 1: konkretes Lieferdatum
         ".//ram:ActualDeliverySupplyChainEvent/ram:OccurrenceDateTime/udt:DateTimeString",
         # Prio 2: Abrechnungszeitraum (BillingSpecifiedPeriod)
         ".//ram:BillingSpecifiedPeriod/ram:StartDateTime/udt:DateTimeString",
         ".//ram:BillingSpecifiedPeriod/ram:EndDateTime/udt:DateTimeString",
     ],
     "BT-72",
     "Lieferdatum (Prio 1): /CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeDelivery/ActualDeliverySupplyChainEvent/OccurrenceDateTime/DateTimeString\n"
     "Abrechnungszeitraum (Prio 2): /CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeDelivery/BillingSpecifiedPeriod/StartDateTime/DateTimeString"),

    ("Artikelname / Leistungsbeschreibung",
     ".//ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedTradeProduct/ram:Name",
     "BT-153",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/IncludedSupplyChainTradeLineItem/SpecifiedTradeProduct/Name"),

    ("MwSt-Satz",
     ".//ram:ApplicableTradeTax/ram:RateApplicablePercent",
     "BT-119",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeSettlement/ApplicableTradeTax/RateApplicablePercent"),

    ("MwSt-Betrag",
     ".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TaxTotalAmount",
     "BT-110",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeSettlement/SpecifiedTradeSettlementHeaderMonetarySummation/TaxTotalAmount"),

    ("Nettorechnungswert",
     ".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TaxBasisTotalAmount",
     "BT-106",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeSettlement/SpecifiedTradeSettlementHeaderMonetarySummation/TaxBasisTotalAmount"),

    ("Bruttorechnungswert (Gesamtbetrag)",
     ".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:GrandTotalAmount",
     "BT-112",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeSettlement/SpecifiedTradeSettlementHeaderMonetarySummation/GrandTotalAmount"),

]

# ── BayWa-Pflichtdaten CII (separate Rubrik in der Mail) ─────────────────
# xpath_prüfung kann ein String (einfache Prüfung) oder eine Liste sein.
# Bei Liste gilt: Feld ist OK wenn MINDESTENS EIN XPath einen Treffer liefert.
BAYWA_PFLICHTDATEN_CII = [
    # (label, xpath_oder_liste, bt, xpath_anzeige_baywa_guideline)

    ("Bestellnummer / BayWa-Bestellreferenz",
     [
         # Kopfebene
         ".//ram:BuyerOrderReferencedDocument/ram:IssuerAssignedID",
         # Positionsebene
         ".//ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedLineTradeAgreement/ram:BuyerOrderReferencedDocument/ram:IssuerAssignedID",
     ],
     "BT-13",
     "Kopfebene: /CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/BuyerOrderReferencedDocument/IssuerAssignedID\n"
     "Positionsebene: /CrossIndustryInvoice/SupplyChainTradeTransaction/IncludedSupplyChainTradeLineItem/SpecifiedLineTradeAgreement/BuyerOrderReferencedDocument/IssuerAssignedID"),

    ("GLN des Auftraggebers (Leistungsempfänger)",
     ".//ram:BuyerTradeParty/ram:GlobalID[@schemeID='0088']",
     "BT-46",
     "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement/BuyerTradeParty/GlobalID mit schemeID=\"0088\""),

    ("Lieferscheinnummer",
     [
         # Kopfebene
         ".//ram:DeliveryNoteReferencedDocument/ram:IssuerAssignedID",
         # Positionsebene
         ".//ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedLineTradeDelivery/ram:ShipmentDocumentReferencedDocument/ram:IssuerAssignedID",
     ],
     "BT-16",
     "Kopfebene: /CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeDelivery/DeliveryNoteReferencedDocument/IssuerAssignedID\n"
     "Positionsebene: /CrossIndustryInvoice/SupplyChainTradeTransaction/IncludedSupplyChainTradeLineItem/SpecifiedLineTradeDelivery/ShipmentDocumentReferencedDocument/IssuerAssignedID"),
]

PFLICHTFELDER_UBL = [
    # (label, xpath_prüfung_offiziell, bt, xpath_anzeige_baywa_guideline)

    ("Fortlaufende Rechnungsnummer",
     ".//cbc:ID[parent::*[local-name()='Invoice']]",
     "BT-1",
     "Invoice/ID"),

    ("Rechnungsdatum (Ausstellungsdatum)",
     ".//cbc:IssueDate",
     "BT-2",
     "Invoice/IssueDate"),

    ("Name des Leistungserbringers (Rechnungssteller)",
     [
         ".//cac:AccountingSupplierParty/cac:Party/cac:PartyName/cbc:Name",
         ".//cac:AccountingSupplierParty/cac:Party/cac:PartyLegalEntity/cbc:RegistrationName",
     ],
     "BT-27",
     "Invoice/AccountingSupplierParty/Party/PartyName/Name\n"
     "oder Invoice/AccountingSupplierParty/Party/PartyLegalEntity/RegistrationName"),

    ("Anschrift des Leistungserbringers – Straße",
     ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cbc:StreetName",
     "BT-35",
     "Invoice/AccountingSupplierParty/Party/PostalAddress/Streetname"),

    ("Anschrift des Leistungserbringers – PLZ",
     ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cbc:PostalZone",
     "BT-38",
     "Invoice/AccountingSupplierParty/Party/PostalAddress/PostalZone"),

    ("Anschrift des Leistungserbringers – Ort",
     ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cbc:CityName",
     "BT-37",
     "Invoice/AccountingSupplierParty/Party/PostalAddress/CityName"),

    ("Anschrift des Leistungserbringers – Land",
     ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cac:Country/cbc:IdentificationCode",
     "BT-40",
     "Invoice/AccountingSupplierParty/Party/PostalAddress/Country/IdentificationCode"),

    ("USt-IdNr. (BT-48, TaxScheme='VAT') oder Steuernummer (BT-32, TaxScheme='TAX') des Leistungserbringers",
     [
         ".//cac:AccountingSupplierParty/cac:Party/cac:PartyTaxScheme[cac:TaxScheme/cbc:ID[text()='VAT']]/cbc:CompanyID",
         ".//cac:AccountingSupplierParty/cac:Party/cac:PartyTaxScheme[cac:TaxScheme/cbc:ID[text()='TAX']]/cbc:CompanyID",
     ],
     "BT-48/BT-32",
     "USt-IdNr.: Invoice/AccountingSupplierParty/Party/PartyTaxScheme[TaxScheme/ID='VAT']/CompanyID\n"
     "Steuernummer: Invoice/AccountingSupplierParty/Party/PartyTaxScheme[TaxScheme/ID='TAX']/CompanyID"),

    ("Name des Leistungsempfängers (Rechnungsempfänger)",
     [
         ".//cac:AccountingCustomerParty/cac:Party/cac:PartyName/cbc:Name",
         ".//cac:AccountingCustomerParty/cac:Party/cac:PartyLegalEntity/cbc:RegistrationName",
     ],
     "BT-44",
     "Invoice/AccountingCustomerParty/Party/PartyName/Name\n"
     "oder Invoice/AccountingCustomerParty/Party/PartyLegalEntity/RegistrationName"),

    ("Anschrift des Leistungsempfängers – Straße",
     ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cbc:StreetName",
     "BT-50",
     "Invoice/AccountingCustomerParty/Party/PostalAddress/Streetname"),

    ("Anschrift des Leistungsempfängers – PLZ",
     ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cbc:PostalZone",
     "BT-53",
     "Invoice/AccountingCustomerParty/Party/PostalAddress/PostalZone"),

    ("Anschrift des Leistungsempfängers – Ort",
     ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cbc:CityName",
     "BT-52",
     "Invoice/AccountingCustomerParty/Party/PostalAddress/CityName"),

    ("Anschrift des Leistungsempfängers – Land",
     ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cac:Country/cbc:IdentificationCode",
     "BT-55",
     "Invoice/AccountingCustomerParty/Party/PostalAddress/Country/IdentificationCode"),

    ("Liefer-/Leistungsdatum",
     [
         # Prio 1: konkretes Lieferdatum
         ".//cac:Delivery/cbc:ActualDeliveryDate",
         # Prio 2: Abrechnungszeitraum (InvoicePeriod)
         ".//cac:InvoicePeriod/cbc:StartDate",
         ".//cac:InvoicePeriod/cbc:EndDate",
     ],
     "BT-72",
     "Lieferdatum (Prio 1): Invoice/Delivery/ActualDeliveryDate\n"
     "Abrechnungszeitraum (Prio 2): Invoice/InvoicePeriod/StartDate"),

    ("Artikelname / Leistungsbeschreibung",
     ".//cac:InvoiceLine/cac:Item/cbc:Name",
     "BT-153",
     "Invoice/InvoiceLine/Item/Name"),

    ("MwSt-Prozentsatz",
     ".//cac:TaxTotal/cac:TaxSubtotal/cac:TaxCategory/cbc:Percent",
     "BT-119",
     "Invoice/TaxTotal/TaxSubtotal/TaxCategory/Percent"),

    ("MwSt-Betrag",
     ".//cac:TaxTotal/cbc:TaxAmount",
     "BT-110",
     "Invoice/TaxTotal/TaxAmount"),

    ("Nettorechnungswert",
     ".//cac:LegalMonetaryTotal/cbc:TaxExclusiveAmount",
     "BT-106",
     "Invoice/LegalMonetaryTotal/TaxExclusiveAmount"),

    ("Bruttorechnungswert (Gesamtbetrag)",
     ".//cac:LegalMonetaryTotal/cbc:TaxInclusiveAmount",
     "BT-112",
     "Invoice/LegalMonetaryTotal/TaxInclusiveAmount"),

]

# ── BayWa-Pflichtdaten UBL (separate Rubrik in der Mail) ─────────────────
BAYWA_PFLICHTDATEN_UBL = [
    # (label, xpath_oder_liste, bt, xpath_anzeige_baywa_guideline)

    ("Bestellnummer / BayWa-Bestellreferenz",
     [
         # Kopfebene
         ".//cac:OrderReference/cbc:ID",
         # Positionsebene
         ".//cac:InvoiceLine/cac:OrderLineReference/cbc:LineID",
     ],
     "BT-13",
     "Kopfebene: Invoice/OrderReference/ID\n"
     "Positionsebene: Invoice/InvoiceLine/OrderLineReference/LineID"),

    ("GLN des Leistungsempfängers (Rechnungsempfänger)",
     ".//cac:AccountingCustomerParty/cac:Party/cac:PartyIdentification/cbc:ID[@schemeID='0088']",
     "BT-46",
     "Invoice/AccountingCustomerParty/Party/EndpointID"),

    ("Lieferscheinnummer",
     [
         # Kopfebene
         ".//cac:DespatchDocumentReference/cbc:ID",
         # Positionsebene
         ".//cac:InvoiceLine/cac:DocumentReference/cbc:ID",
     ],
     "BT-16",
     "Kopfebene: Invoice/DespatchDocumentReference/ID\n"
     "Positionsebene: Invoice/InvoiceLine/DocumentReference/ID"),
]

# ── Hilfsfunktionen ───────────────────────────────────────────────────────────

def detect_format(xml_bytes: bytes) -> str:
    """Erkennt CII, UBL oder unbekannt."""
    try:
        root = etree.fromstring(xml_bytes)
        tag = root.tag  # z.B. "{urn:un:unece:...}CrossIndustryInvoice"

        # Root-Tag-basiert
        if "CrossIndustryInvoice" in tag:
            return "CII"
        if "Invoice" in tag or "CreditNote" in tag:
            # UBL wenn oasis/ubl Namespace vorhanden
            all_ns = " ".join(root.nsmap.values()).lower()
            if "ubl" in all_ns or "oasis" in all_ns:
                return "UBL"

        # Namespace-Map des Root-Elements prüfen
        for prefix, uri in root.nsmap.items():
            if uri and "CrossIndustryInvoice" in uri:
                return "CII"
            if uri and ("ubl" in uri.lower() or "oasis" in uri.lower()):
                return "UBL"
            if uri and "reusableaggregatebusinessinformationentity" in uri.lower():
                return "CII"  # typischer CII-Namespace

    except Exception:
        pass

    # Letzter Fallback: rohe Bytesuche
    head = xml_bytes[:2000].lower()
    if b"crossindustryinvoice" in head or b"rsm:" in head or b"ram:" in head:
        return "CII"
    if b"<invoice" in head and (b"ubl" in head or b"oasis" in head):
        return "UBL"
    if b"<invoice" in head:
        return "UBL"  # Invoice ohne expliziten UBL-Hinweis → wahrscheinlich UBL

    return "UNBEKANNT"


def txt(root, xpath, ns):
    """Gibt Textinhalt des ersten XPath-Treffers zurück oder None.
    Leere Elemente (<Tag/> oder <Tag></Tag>) gelten als nicht vorhanden."""
    try:
        res = root.xpath(xpath, namespaces=ns)
        if res:
            el = res[0]
            if isinstance(el, str):
                return el.strip() or None
            val = (el.text or "").strip()
            return val if val else None
    except Exception:
        pass
    return None


def extract_xml_from_pdf(pdf_path: str):
    """
    Extrahiert ZUGFeRD-XML aus PDF. Gibt (xml_bytes, profil) zurück.

    Strategie:
      1. PyMuPDF direkter Zugriff auf eingebettete Dateien via /EmbeddedFiles-Catalog
      2. PyMuPDF xref-Scan (alle Streams, ohne Subtype-Filter)
      3. facturx mit deaktivierter Schematron-Validierung als letzter Fallback
    """
    import fitz  # PyMuPDF – muss installiert sein

    doc = fitz.open(pdf_path)

    # ── 1. Eingebettete Dateien über PDF-Namen-Dictionary ───────────────────
    try:
        for i in range(doc.embfile_count()):
            try:
                info = doc.embfile_info(i)
                name = info.get("filename", "").lower()
                data = doc.embfile_get(i)
                if not data:
                    continue
                head = data[:1000]
                if (b"CrossIndustryInvoice" in head or b"rsm:" in head
                        or b"<?xml" in head[:200]):
                    fmt = "ZUGFeRD-UBL" if (b"<Invoice" in head and b"oasis" in head.lower()) else "ZUGFeRD"
                    print(f"  → XML via embfile_get [{name}] gefunden ({fmt})")
                    return data, fmt
            except Exception:
                continue
    except Exception:
        pass

    # ── 2. PyMuPDF xref-Scan: alle Streams ohne Subtype-Filter ─────────────
    xml_kandidaten = []
    for i in range(doc.xref_length()):
        try:
            stream = doc.xref_stream(i)
            if not stream or len(stream) < 100:
                continue
            head = stream[:1000]

            if b"CrossIndustryInvoice" in head or b"rsm:" in head:
                print(f"  → XML via xref [{i}] gefunden (CII/ZUGFeRD)")
                return stream, "ZUGFeRD"
            if b"<Invoice" in head and (b"oasis" in head.lower() or b"ubl" in head.lower()):
                print(f"  → XML via xref [{i}] gefunden (UBL)")
                return stream, "ZUGFeRD-UBL"
            # XML-Kandidat merken (<?xml vorhanden, kein Bild/Font)
            if b"<?xml" in head[:300] and b"<" in head[50:]:
                xml_kandidaten.append((i, stream))
        except Exception:
            continue

    if xml_kandidaten:
        i, stream = xml_kandidaten[0]
        print(f"  → XML via xref [{i}] gefunden (generisch)")
        return stream, "ZUGFeRD"

    # ── 3. facturx-Fallback mit deaktivierter Validierung ───────────────────
    try:
        import facturx
        import inspect

        with open(pdf_path, "rb") as f:
            pdf_bytes = f.read()

        try:
            level = facturx.get_facturx_level(pdf_bytes)
        except Exception:
            level = "ZUGFeRD"

        # check_xsd=False unterdrückt Schematron-Validierung
        sig = inspect.signature(facturx.get_facturx_xml_from_pdf)
        kwargs = {"check_xsd": False} if "check_xsd" in sig.parameters else {}
        raw = facturx.get_facturx_xml_from_pdf(pdf_bytes, **kwargs)

        if isinstance(raw, (bytes, bytearray)) and len(raw) > 10:
            return raw, level
        elif isinstance(raw, tuple) and len(raw) == 2:
            _, xml_part = raw
            if isinstance(xml_part, (bytes, bytearray)) and len(xml_part) > 10:
                return xml_part, level
            if hasattr(xml_part, "tag"):
                from lxml import etree as _etree
                return _etree.tostring(xml_part, xml_declaration=True, encoding="UTF-8"), level
        elif hasattr(raw, "tag"):
            from lxml import etree as _etree
            return _etree.tostring(raw, xml_declaration=True, encoding="UTF-8"), level

    except Exception as fx_err:
        raise RuntimeError(
            f"XML-Extraktion fehlgeschlagen (alle Methoden).\n"
            f"  facturx : {fx_err}\n"
            f"  Hinweis : PDF enthält möglicherweise kein eingebettetes XML."
        )

    raise RuntimeError(
        "XML-Extraktion fehlgeschlagen: facturx gab kein verwertbares Ergebnis zurück.\n"
        "Hinweis: PDF enthält möglicherweise kein eingebettetes ZUGFeRD-XML."
    )


def extract_email_cii(root):
    """Extrahiert E-Mail des Verkäufers aus CII-XML."""
    candidates = [
        ".//ram:SellerTradeParty/ram:DefinedTradeContact/ram:EmailURIUniversalCommunication/ram:URIID",
        ".//ram:SellerTradeParty/ram:URIUniversalCommunication/ram:URIID",
    ]
    for xpath in candidates:
        val = txt(root, xpath, NS_CII)
        if val and "@" in val:
            return val
    return None


def extract_email_ubl(root):
    """Extrahiert E-Mail des Verkäufers aus UBL-XML."""
    candidates = [
        ".//cac:AccountingSupplierParty/cac:Party/cac:Contact/cbc:ElectronicMail",
        ".//cac:AccountingSupplierParty/cac:Party/cbc:EndpointID",
    ]
    for xpath in candidates:
        val = txt(root, xpath, NS_UBL)
        if val and "@" in val:
            return val
    return None


def get_lieferant_name_cii(root):
    return txt(root, ".//ram:SellerTradeParty/ram:Name", NS_CII) or "Unbekannter Lieferant"


def get_lieferant_name_ubl(root):
    return txt(root, ".//cac:AccountingSupplierParty/cac:Party/cac:PartyName/cbc:Name", NS_UBL) or "Unbekannter Lieferant"


def pruefe_pflichtfelder(root, fmt: str) -> tuple[list[dict], list[dict]]:
    """
    Gibt zwei getrennte Fehlerlisten zurück:
      (fehler_ustg, fehler_baywa)
    fehler_ustg  = §14 UStG Pflichtfelder
    fehler_baywa = BayWa-Pflichtdaten (Bestellnummer, GLN, Lieferscheinnummer)

    xpath_prüfung kann ein String oder eine Liste sein:
    - String: Feld muss an genau diesem XPath vorhanden sein
    - Liste:  Feld ist OK wenn MINDESTENS EIN XPath einen Treffer liefert
              (Kopfebene ODER Positionsebene)
    """
    felder_ustg  = PFLICHTFELDER_CII       if fmt == "CII" else PFLICHTFELDER_UBL
    felder_baywa = BAYWA_PFLICHTDATEN_CII  if fmt == "CII" else BAYWA_PFLICHTDATEN_UBL
    ns           = NS_CII                  if fmt == "CII" else NS_UBL

    fehler_ustg  = []
    fehler_baywa = []

    def pruefe_feld(xpath_oder_liste):
        """Gibt (gefunden: bool, fundort: str, wert: str|None) zurück."""
        if isinstance(xpath_oder_liste, list):
            labels = ["Kopfebene", "Positionsebene"]
            for i, xp in enumerate(xpath_oder_liste):
                wert = txt(root, xp, ns)
                if wert:
                    return True, labels[i] if i < len(labels) else f"Ebene {i+1}", wert
            return False, None, None
        else:
            wert = txt(root, xpath_oder_liste, ns)
            return bool(wert), None, wert if wert else None

    BESTELL_NR_PATTERN = __import__('re').compile(r'^15\d{8}$')

    print("\n  §14 UStG Pflichtfelder:")
    for label, xpath, bt, xpath_anzeige in felder_ustg:
        gefunden, _, _ = pruefe_feld(xpath)
        print(f"    [{bt:12s}] {'OK' if gefunden else 'FEHLT'}")
        if not gefunden:
            fehler_ustg.append({"label": label, "bt": bt,
                                 "xpath_anzeige": xpath_anzeige, "wert": None})

    print("  BayWa-Pflichtdaten:")
    for label, xpath, bt, xpath_anzeige in felder_baywa:
        gefunden, fundort, wert = pruefe_feld(xpath)

        # BT-13: Bestellnummer muss 10-stellig sein und mit "15" beginnen
        if bt == "BT-13" and gefunden and wert:
            if not BESTELL_NR_PATTERN.match(wert.strip()):
                print(f"    [{bt:12s}] UNGÜLTIG ({wert!r} – kein BayWa-Format: 10-stellig, beginnt mit '15')")
                fehler_baywa.append({
                    "label": (f"Bestellnummer hat ungültiges Format: '{wert}' "
                              f"(muss 10-stellig sein und mit '15' beginnen)"),
                    "bt":            bt,
                    "xpath_anzeige": xpath_anzeige,
                    "wert":          None,
                })
                continue

        if gefunden and fundort:
            print(f"    [{bt:12s}] OK  ({fundort})")
        else:
            print(f"    [{bt:12s}] {'OK' if gefunden else 'FEHLT'}")
        if not gefunden:
            fehler_baywa.append({"label": label, "bt": bt,
                                  "xpath_anzeige": xpath_anzeige, "wert": None})

    return fehler_ustg, fehler_baywa


def dezimal(s) -> float | None:
    """Konvertiert String zu float, toleriert Komma als Dezimaltrennzeichen."""
    if s is None:
        return None
    try:
        return float(str(s).replace(",", ".").strip())
    except (ValueError, TypeError):
        return None


def pruefe_br_co_regeln(root, fmt: str) -> list[dict]:
    """
    Prüft EN 16931 BR-CO Geschäftsregeln (arithmetische/logische Konsistenz).
    Gibt Liste von Verstößen zurück: {regel, beschreibung, ist_wert, soll_wert, xpath_anzeige}

    Implementierte Regeln (gem. EN 16931-1):
      BR-CO-4  : Positionssteuerkategorie muss in Kopf-MwSt-Aufschlüsselung vorkommen
      BR-CO-9  : USt-IdNr. Verkäufer/Käufer beginnt mit ISO-3166-1-α2-Länderkürzel
      BR-CO-10 : BT-106 = Σ BT-131 (Summe aller Positionsbeträge)
      BR-CO-11 : BT-107 = Σ BT-92  (Summe aller Dokumentebene-Rabatte)
      BR-CO-12 : BT-108 = Σ BT-99  (Summe aller Dokumentebene-Zuschläge)
      BR-CO-13 : BT-109 = BT-106 − BT-107 + BT-108
      BR-CO-14 : BT-110 = Σ BT-117 (Summe aller Kategorie-MwSt-Beträge)
      BR-CO-15 : BT-112 = BT-109 + BT-110
      BR-CO-16 : BT-115 = BT-112 − BT-113 + BT-114
      BR-CO-18 : BT-131 ≈ BT-146 × BT-129 / BT-149 (Positionsbetrag = Preis × Menge)
      BR-CO-21 : Je Dokumentrabatt: BT-97 (Grund-Text) oder BT-98 (Grund-Code) Pflicht
      BR-CO-22 : Je Dokumentzuschlag: BT-104 oder BT-105 Pflicht
      BR-CO-25 : Wenn BT-115 > 0: BT-9 (Fälligkeitsdatum) oder BT-20 (Zahlungsbedingungen) Pflicht
      BR-CO-26 : Verkäufer-ID (BT-29/BT-30) oder USt-IdNr (BT-31) oder Steuernummer (BT-32) Pflicht
      BR-CO-27 : BT-109 = Σ BT-116 (Steuerbasisbetrag = Σ Kategorie-Bemessungsgrundlagen)
    """
    ns     = NS_CII if fmt == "CII" else NS_UBL
    fehler = []
    TOL    = 0.02  # Rundungstoleranz in EUR

    def f(xpath):
        return dezimal(txt(root, xpath, ns))

    def alle(xpath):
        try:
            return [dezimal((el.text or "").strip())
                    for el in root.xpath(xpath, namespaces=ns)]
        except Exception:
            return []

    def alle_el(xpath):
        try:
            return root.xpath(xpath, namespaces=ns)
        except Exception:
            return []

    def alle_txt(xpath):
        try:
            return [(el.text or "").strip()
                    for el in root.xpath(xpath, namespaces=ns)]
        except Exception:
            return []

    def melde(regel, beschreibung, ist, soll, xpath):
        fehler.append({
            "regel":         regel,
            "beschreibung":  beschreibung,
            "ist_wert":      str(ist) if ist is not None else "–",
            "soll_wert":     str(soll) if soll is not None else "–",
            "xpath_anzeige": xpath,
        })

    def summe(liste):
        vals = [x for x in liste if x is not None]
        return round(sum(vals), 2) if vals else None

    # ── XPaths und BT-Werte je Format ─────────────────────────────────────
    if fmt == "CII":
        # Kopfebene Beträge
        bt106 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:LineTotalAmount")
        bt107 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:AllowanceTotalAmount")
        bt108 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:ChargeTotalAmount")
        bt109 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TaxBasisTotalAmount")
        bt110 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TaxTotalAmount")
        bt112 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:GrandTotalAmount")
        bt113 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TotalPrepaidAmount")
        bt114 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:RoundingAmount")
        bt115 = f(".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:DuePayableAmount")
        # Listen – BT-92/BT-99 explizit nur Dokumentebene (ApplicableHeaderTradeSettlement),
        # NICHT Positionsebene (IncludedSupplyChainTradeLineItem/SpecifiedLineTradeSettlement)
        bt131_liste  = alle(".//ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount")
        bt92_liste   = alle(".//ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeAllowanceCharge[ram:ChargeIndicator/udt:Indicator[text()='false']]/ram:ActualAmount")
        bt99_liste   = alle(".//ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeAllowanceCharge[ram:ChargeIndicator/udt:Indicator[text()='true']]/ram:ActualAmount")
        bt116_liste  = alle(".//ram:ApplicableTradeTax/ram:BasisAmount")
        bt117_liste  = alle(".//ram:ApplicableTradeTax/ram:CalculatedAmount")
        bt118_liste  = alle_txt(".//ram:ApplicableTradeTax/ram:CategoryCode")
        bt151_liste  = alle_txt(".//ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedLineTradeSettlement/ram:ApplicableTradeTax/ram:CategoryCode")
        # Positionsdetails für BR-CO-18
        positionen_el = alle_el(".//ram:IncludedSupplyChainTradeLineItem")
        # Zahlungsbedingungen BR-CO-25
        bt9  = (txt(root, ".//ram:SpecifiedTradePaymentTerms/ram:DueDateDateTime/udt:DateTimeString", ns) or
                txt(root, ".//ram:SpecifiedTradePaymentTerms/ram:DirectDebitMandateID", ns))
        bt20 = txt(root, ".//ram:SpecifiedTradePaymentTerms/ram:Description", ns)
        # Verkäufer-IDs BR-CO-26
        bt29 = txt(root, ".//ram:SellerTradeParty/ram:ID", ns)
        bt30 = txt(root, ".//ram:SellerTradeParty/ram:SpecifiedLegalOrganization/ram:ID", ns)
        bt31 = txt(root, ".//ram:SellerTradeParty/ram:SpecifiedTaxRegistration[ram:ID[@schemeID='VA']]/ram:ID", ns)
        bt32 = txt(root, ".//ram:SellerTradeParty/ram:SpecifiedTaxRegistration[ram:ID[@schemeID='FC']]/ram:ID", ns)
        # BR-CO-9: Länderpräfix nur für USt-IdNr. (schemeID="VA"), NICHT für Steuernummer (schemeID="FC")
        bt48_seller = txt(root, ".//ram:SellerTradeParty/ram:SpecifiedTaxRegistration[ram:ID[@schemeID='VA']]/ram:ID", ns)
        bt48_buyer  = txt(root, ".//ram:BuyerTradeParty/ram:SpecifiedTaxRegistration[ram:ID[@schemeID='VA']]/ram:ID", ns)
        bt40_seller = txt(root, ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:CountryID", ns)
        bt40_buyer  = txt(root, ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:CountryID", ns)
        # Dokumentebene Rabatt-/Zuschlagselemente (nur ApplicableHeaderTradeSettlement, nicht Positionsebene)
        rabatt_el   = alle_el(".//ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeAllowanceCharge[ram:ChargeIndicator/udt:Indicator[text()='false']]")
        zuschlag_el = alle_el(".//ram:ApplicableHeaderTradeSettlement/ram:SpecifiedTradeAllowanceCharge[ram:ChargeIndicator/udt:Indicator[text()='true']]")
        # XPath-Anzeigen
        p = "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeSettlement"
        pl = "/CrossIndustryInvoice/SupplyChainTradeTransaction"
        xp_bt106 = f"{p}/SpecifiedTradeSettlementHeaderMonetarySummation/LineTotalAmount"
        xp_bt107 = f"{p}/SpecifiedTradeSettlementHeaderMonetarySummation/AllowanceTotalAmount"
        xp_bt108 = f"{p}/SpecifiedTradeSettlementHeaderMonetarySummation/ChargeTotalAmount"
        xp_bt109 = f"{p}/SpecifiedTradeSettlementHeaderMonetarySummation/TaxBasisTotalAmount"
        xp_bt110 = f"{p}/SpecifiedTradeSettlementHeaderMonetarySummation/TaxTotalAmount"
        xp_bt112 = f"{p}/SpecifiedTradeSettlementHeaderMonetarySummation/GrandTotalAmount"
        xp_bt115 = f"{p}/SpecifiedTradeSettlementHeaderMonetarySummation/DuePayableAmount"
        xp_bt116 = f"{p}/ApplicableTradeTax/BasisAmount"
        xp_bt117 = f"{p}/ApplicableTradeTax/CalculatedAmount"
        xp_bt131 = f"{pl}/IncludedSupplyChainTradeLineItem/SpecifiedLineTradeSettlement/SpecifiedTradeSettlementLineMonetarySummation/LineTotalAmount"
        xp_bt92  = f"{pl}/ApplicableHeaderTradeSettlement/SpecifiedTradeAllowanceCharge[ChargeIndicator=false]/ActualAmount"
        xp_bt99  = f"{pl}/ApplicableHeaderTradeSettlement/SpecifiedTradeAllowanceCharge[ChargeIndicator=true]/ActualAmount"
        xp_bt151 = f"{pl}/IncludedSupplyChainTradeLineItem/SpecifiedLineTradeSettlement/ApplicableTradeTax/CategoryCode"
        xp_bt118 = f"{p}/ApplicableTradeTax/CategoryCode"

        def pos_bt146(el):
            return dezimal(txt(el, ".//ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:ChargeAmount", NS_CII))
        def pos_bt129(el):
            return dezimal(txt(el, ".//ram:SpecifiedLineTradeDelivery/ram:BilledQuantity", NS_CII))
        def pos_bt149(el):
            return dezimal(txt(el, ".//ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:BasisQuantity", NS_CII))
        def pos_bt131(el):
            return dezimal(txt(el, ".//ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount", NS_CII))
        def pos_bt_rabatt(el):
            # Element-relativ: nur Abzüge dieser Position, nicht des gesamten Dokuments
            try:
                vals = [dezimal((x.text or "").strip()) for x in el.xpath(
                    "ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeAllowanceCharge"
                    "[ram:ChargeIndicator/udt:Indicator[text()='false']]/ram:ActualAmount",
                    namespaces=NS_CII)]
                vals = [v for v in vals if v is not None]
                return round(sum(vals), 2) if vals else None
            except Exception:
                return None
        def pos_bt_zuschlag(el):
            # Element-relativ: nur Zuschläge dieser Position, nicht des gesamten Dokuments
            try:
                vals = [dezimal((x.text or "").strip()) for x in el.xpath(
                    "ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeAllowanceCharge"
                    "[ram:ChargeIndicator/udt:Indicator[text()='true']]/ram:ActualAmount",
                    namespaces=NS_CII)]
                vals = [v for v in vals if v is not None]
                return round(sum(vals), 2) if vals else None
            except Exception:
                return None
        def el_txt(el, xp):
            return txt(el, xp, NS_CII)
        xp_pos_grund = "SpecifiedLineTradeAgreement/... / Reason bzw. ReasonCode"
        def rabatt_grund(el):
            return (el_txt(el, "ram:Reason"), el_txt(el, "ram:ReasonCode"))
    else:
        bt106 = f(".//cac:LegalMonetaryTotal/cbc:LineExtensionAmount")
        bt107 = f(".//cac:LegalMonetaryTotal/cbc:AllowanceTotalAmount")
        bt108 = f(".//cac:LegalMonetaryTotal/cbc:ChargeTotalAmount")
        bt109 = f(".//cac:LegalMonetaryTotal/cbc:TaxExclusiveAmount")
        bt110 = f(".//cac:TaxTotal/cbc:TaxAmount")
        bt112 = f(".//cac:LegalMonetaryTotal/cbc:TaxInclusiveAmount")
        bt113 = f(".//cac:LegalMonetaryTotal/cbc:PrepaidAmount")
        bt114 = f(".//cac:LegalMonetaryTotal/cbc:PayableRoundingAmount")
        bt115 = f(".//cac:LegalMonetaryTotal/cbc:PayableAmount")
        bt131_liste  = alle(".//cac:InvoiceLine/cbc:LineExtensionAmount")
        # Dokumentebene: AllowanceCharge direkt unter Invoice-Root,
        # NICHT unter InvoiceLine (Positionsebene)
        bt92_liste   = [dezimal((x.text or "").strip())
                        for x in root.xpath(
                            "cac:AllowanceCharge[cbc:ChargeIndicator[text()='false']]/cbc:Amount",
                            namespaces=NS_UBL)]
        bt99_liste   = [dezimal((x.text or "").strip())
                        for x in root.xpath(
                            "cac:AllowanceCharge[cbc:ChargeIndicator[text()='true']]/cbc:Amount",
                            namespaces=NS_UBL)]
        bt116_liste  = alle(".//cac:TaxTotal/cac:TaxSubtotal/cbc:TaxableAmount")
        bt117_liste  = alle(".//cac:TaxTotal/cac:TaxSubtotal/cbc:TaxAmount")
        bt118_liste  = alle_txt(".//cac:TaxTotal/cac:TaxSubtotal/cac:TaxCategory/cbc:ID")
        bt151_liste  = alle_txt(".//cac:InvoiceLine/cac:Item/cac:ClassifiedTaxCategory/cbc:ID")
        positionen_el = alle_el(".//cac:InvoiceLine")
        bt9  = (txt(root, ".//cac:PaymentMeans/cbc:PaymentDueDate", ns) or
                txt(root, ".//cac:PaymentTerms/cbc:PaymentDueDate", ns))
        bt20 = txt(root, ".//cac:PaymentTerms/cbc:Note", ns)
        bt29 = txt(root, ".//cac:AccountingSupplierParty/cac:Party/cac:PartyIdentification/cbc:ID", ns)
        bt30 = txt(root, ".//cac:AccountingSupplierParty/cac:Party/cac:PartyLegalEntity/cbc:CompanyID", ns)
        bt31 = txt(root, ".//cac:AccountingSupplierParty/cac:Party/cac:PartyTaxScheme[cac:TaxScheme/cbc:ID[text()='VAT']]/cbc:CompanyID", ns)
        bt32 = txt(root, ".//cac:AccountingSupplierParty/cac:Party/cac:PartyTaxScheme[cac:TaxScheme/cbc:ID[text()='TAX']]/cbc:CompanyID", ns)
        bt48_seller = bt31
        bt48_buyer  = txt(root, ".//cac:AccountingCustomerParty/cac:Party/cac:PartyTaxScheme[cac:TaxScheme/cbc:ID[text()='VAT']]/cbc:CompanyID", ns)
        bt40_seller = txt(root, ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cac:Country/cbc:IdentificationCode", ns)
        bt40_buyer  = txt(root, ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cac:Country/cbc:IdentificationCode", ns)
        # Dokumentebene: AllowanceCharge direkt unter Invoice-Root (nicht unter InvoiceLine)
        rabatt_el   = root.xpath("cac:AllowanceCharge[cbc:ChargeIndicator[text()='false']]",
                                 namespaces=NS_UBL)
        zuschlag_el = root.xpath("cac:AllowanceCharge[cbc:ChargeIndicator[text()='true']]",
                                 namespaces=NS_UBL)
        xp_bt106 = "Invoice/LegalMonetaryTotal/LineExtensionAmount"
        xp_bt107 = "Invoice/LegalMonetaryTotal/AllowanceTotalAmount"
        xp_bt108 = "Invoice/LegalMonetaryTotal/ChargeTotalAmount"
        xp_bt109 = "Invoice/LegalMonetaryTotal/TaxExclusiveAmount"
        xp_bt110 = "Invoice/TaxTotal/TaxAmount"
        xp_bt112 = "Invoice/LegalMonetaryTotal/TaxInclusiveAmount"
        xp_bt115 = "Invoice/LegalMonetaryTotal/PayableAmount"
        xp_bt116 = "Invoice/TaxTotal/TaxSubtotal/TaxableAmount"
        xp_bt117 = "Invoice/TaxTotal/TaxSubtotal/TaxAmount"
        xp_bt131 = "Invoice/InvoiceLine/LineExtensionAmount"
        xp_bt92  = "Invoice/AllowanceCharge[ChargeIndicator=false]/Amount"
        xp_bt99  = "Invoice/AllowanceCharge[ChargeIndicator=true]/Amount"
        xp_bt151 = "Invoice/InvoiceLine/Item/ClassifiedTaxCategory/ID"
        xp_bt118 = "Invoice/TaxTotal/TaxSubtotal/TaxCategory/ID"

        def pos_bt146(el):
            return dezimal(txt(el, ".//cac:Price/cbc:PriceAmount", NS_UBL))
        def pos_bt129(el):
            return dezimal(txt(el, ".//cbc:InvoicedQuantity", NS_UBL))
        def pos_bt149(el):
            return dezimal(txt(el, ".//cac:Price/cbc:BaseQuantity", NS_UBL))
        def pos_bt131(el):
            return dezimal(txt(el, ".//cbc:LineExtensionAmount", NS_UBL))
        def pos_bt_rabatt(el):
            vals = [dezimal((x.text or "").strip())
                    for x in el.xpath(".//cac:AllowanceCharge[cbc:ChargeIndicator[text()='false']]/cbc:Amount", namespaces=NS_UBL)]
            return summe(vals)
        def pos_bt_zuschlag(el):
            vals = [dezimal((x.text or "").strip())
                    for x in el.xpath(".//cac:AllowanceCharge[cbc:ChargeIndicator[text()='true']]/cbc:Amount", namespaces=NS_UBL)]
            return summe(vals)
        def el_txt(el, xp):
            return txt(el, xp, NS_UBL)
        def rabatt_grund(el):
            return (el_txt(el, "cbc:AllowanceChargeReason"),
                    el_txt(el, "cbc:AllowanceChargeReasonCode"))

    # Defaults
    abzuege    = bt107 or 0.0
    zuschlaege = bt108 or 0.0
    rundung    = bt114 or 0.0
    voraus     = bt113 or 0.0

    # ── BR-CO-4: Positionssteuerkategorie muss in Kopf-MwSt-Aufschlüsselung ─
    bt118_set = set(k.upper() for k in bt118_liste if k)
    for i, kat in enumerate(bt151_liste, 1):
        if kat and kat.upper() not in bt118_set:
            melde("BR-CO-4",
                  f"Positionssteuerkategorie '{kat}' (Zeile {i}) fehlt in Kopf-MwSt-Aufschlüsselung",
                  kat, str(bt118_set), f"{xp_bt151} ∈ {xp_bt118}")

    # ── BR-CO-9: USt-IdNr. Verkäufer/Käufer beginnt mit Länderkürzel ───────
    for label, ust_id, land in [
        ("Verkäufer", bt48_seller, bt40_seller),
        ("Käufer",    bt48_buyer,  bt40_buyer),
    ]:
        if ust_id and land:
            land2 = land.strip().upper()
            ust   = ust_id.strip().upper()
            if len(land2) == 2 and not ust.startswith(land2):
                melde("BR-CO-9",
                      f"USt-IdNr. {label} ({ust_id!r}) beginnt nicht mit Länderkürzel '{land2}'",
                      ust_id, f"{land2}...",
                      "SellerTradeParty/SpecifiedTaxRegistration/ID" if fmt == "CII"
                      else "AccountingSupplierParty/Party/PartyTaxScheme/CompanyID")

    # ── BR-CO-10: BT-106 = Σ BT-131 ─────────────────────────────────────────
    s_bt131 = summe(bt131_liste)
    if s_bt131 is not None and bt106 is not None:
        if abs(s_bt131 - bt106) > TOL:
            melde("BR-CO-10",
                  f"Σ Positionsbeträge ({s_bt131}) ≠ BT-106 LineTotalAmount ({bt106})",
                  s_bt131, bt106, f"Σ {xp_bt131} muss = {xp_bt106}")

    # ── BR-CO-11: BT-107 = Σ BT-92 ───────────────────────────────────────────
    s_bt92 = summe(bt92_liste)
    if s_bt92 is not None and bt107 is not None:
        if abs(s_bt92 - bt107) > TOL:
            melde("BR-CO-11",
                  f"Σ Dokumentrabatte ({s_bt92}) ≠ BT-107 AllowanceTotalAmount ({bt107})",
                  s_bt92, bt107, f"Σ {xp_bt92} muss = {xp_bt107}")

    # ── BR-CO-12: BT-108 = Σ BT-99 ───────────────────────────────────────────
    s_bt99 = summe(bt99_liste)
    if s_bt99 is not None and bt108 is not None:
        if abs(s_bt99 - bt108) > TOL:
            melde("BR-CO-12",
                  f"Σ Dokumentzuschläge ({s_bt99}) ≠ BT-108 ChargeTotalAmount ({bt108})",
                  s_bt99, bt108, f"Σ {xp_bt99} muss = {xp_bt108}")

    # ── BR-CO-13: BT-109 = BT-106 − BT-107 + BT-108 ─────────────────────────
    if bt106 is not None and bt109 is not None:
        erw = round(bt106 - abzuege + zuschlaege, 2)
        if abs(erw - bt109) > TOL:
            melde("BR-CO-13",
                  f"BT-106 ({bt106}) − BT-107 ({abzuege}) + BT-108 ({zuschlaege}) = {erw} ≠ BT-109 ({bt109})",
                  erw, bt109,
                  f"{xp_bt106} − {xp_bt107} + {xp_bt108} muss = {xp_bt109}")

    # ── BR-CO-14: BT-110 = Σ BT-117 ─────────────────────────────────────────
    s_bt117 = summe(bt117_liste)
    if s_bt117 is not None and bt110 is not None:
        if abs(s_bt117 - bt110) > TOL:
            melde("BR-CO-14",
                  f"Σ Kategorie-MwSt-Beträge ({s_bt117}) ≠ BT-110 TaxTotalAmount ({bt110})",
                  s_bt117, bt110, f"Σ {xp_bt117} muss = {xp_bt110}")

    # ── BR-CO-15: BT-112 = BT-109 + BT-110 ──────────────────────────────────
    # Offiziell: TaxInclusiveAmount = TaxExclusiveAmount + TaxTotal/TaxAmount[@currencyID=DocumentCurrencyCode]
    # Wichtig: Bei zwei TaxTotal-Elementen (Dokument- und Buchungswährung) nur das mit DocumentCurrencyCode nehmen
    if bt109 is not None and bt112 is not None:
        if fmt == "CII":
            # CII: Währungscode aus InvoiceCurrencyCode
            waehrung = txt(root, ".//ram:ApplicableHeaderTradeSettlement/ram:InvoiceCurrencyCode", ns)
            if waehrung:
                # TaxTotalAmount mit passendem currencyID oder erster Wert
                tax_betraege = root.xpath(
                    ".//ram:SpecifiedTradeSettlementHeaderMonetarySummation"
                    "/ram:TaxTotalAmount[@currencyID=$w]",
                    namespaces=ns, **{"w": waehrung})
                if not tax_betraege:
                    tax_betraege = root.xpath(
                        ".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:TaxTotalAmount",
                        namespaces=ns)
                bt110_gefiltert = dezimal((tax_betraege[0].text or "").strip()) if tax_betraege else bt110
            else:
                bt110_gefiltert = bt110
        else:
            # UBL: Währungscode aus DocumentCurrencyCode
            waehrung = txt(root, ".//cbc:DocumentCurrencyCode", ns)
            if waehrung:
                tax_betraege = root.xpath(
                    "cac:TaxTotal/cbc:TaxAmount[@currencyID=$w]",
                    namespaces=ns, **{"w": waehrung})
                bt110_gefiltert = dezimal((tax_betraege[0].text or "").strip()) if tax_betraege else bt110
            else:
                bt110_gefiltert = bt110

        if bt110_gefiltert is not None:
            erw = round(bt109 + bt110_gefiltert, 2)
            if abs(erw - bt112) > TOL:
                melde("BR-CO-15",
                      f"BT-109 ({bt109}) + BT-110 ({bt110_gefiltert}) = {erw} ≠ BT-112 GrandTotal ({bt112})",
                      erw, bt112,
                      f"{xp_bt109} + {xp_bt110} [currencyID=DocumentCurrencyCode] muss = {xp_bt112}")

    # ── BR-CO-16: BT-115 = BT-112 − BT-113 + BT-114 ─────────────────────────
    if bt112 is not None and bt115 is not None:
        erw = round(bt112 - voraus + rundung, 2)
        if abs(erw - bt115) > TOL:
            formel = f"BT-112 ({bt112})"
            if voraus:   formel += f" − BT-113 ({voraus})"
            if rundung:  formel += f" + BT-114 ({rundung})"
            melde("BR-CO-16",
                  f"{formel} = {erw} ≠ BT-115 DuePayable ({bt115})",
                  erw, bt115, xp_bt115)

    # ── BR-CO-18: BT-131 ≈ BT-146 × BT-129 / BT-149 ± Zu-/Abschläge ────────
    for i, el in enumerate(positionen_el, 1):
        bt131v = pos_bt131(el)
        bt146  = pos_bt146(el)
        bt129  = pos_bt129(el)
        bt149  = pos_bt149(el)  # Basismengeneinheit (optional, default 1)
        if bt131v is not None and bt146 is not None and bt129 is not None:
            basis = bt149 if bt149 and bt149 != 0 else 1.0
            erw   = round(bt146 * bt129 / basis, 2)
            rab   = pos_bt_rabatt(el) or 0.0
            zus   = pos_bt_zuschlag(el) or 0.0
            erw_netto = round(erw - rab + zus, 2)
            if abs(erw_netto - bt131v) > TOL:
                melde("BR-CO-18",
                      f"Position {i}: Preis ({bt146}) × Menge ({bt129}) / Basis ({basis}) "
                      f"± Zu-/Abschläge = {erw_netto} ≠ BT-131 ({bt131v})",
                      erw_netto, bt131v,
                      f"Position {i}: {xp_bt131}")

    # ── BR-CO-21: Je Dokumentrabatt: BT-97 oder BT-98 Pflicht ───────────────
    for i, el in enumerate(rabatt_el, 1):
        grund_txt, grund_code = rabatt_grund(el)
        if not grund_txt and not grund_code:
            melde("BR-CO-21",
                  f"Dokumentrabatt {i}: weder Grundtext (BT-97) noch Grundcode (BT-98) vorhanden",
                  "–", "BT-97 oder BT-98", xp_bt92)

    # ── BR-CO-22: Je Dokumentzuschlag: BT-104 oder BT-105 Pflicht ────────────
    for i, el in enumerate(zuschlag_el, 1):
        grund_txt, grund_code = rabatt_grund(el)
        if not grund_txt and not grund_code:
            melde("BR-CO-22",
                  f"Dokumentzuschlag {i}: weder Grundtext (BT-104) noch Grundcode (BT-105) vorhanden",
                  "–", "BT-104 oder BT-105", xp_bt99)

    # ── BR-CO-25: Wenn BT-115 > 0 → BT-9 oder BT-20 Pflicht ─────────────────
    if bt115 is not None and bt115 > TOL:
        if not bt9 and not bt20:
            melde("BR-CO-25",
                  f"Zahlbetrag (BT-115={bt115}) > 0, aber weder Fälligkeitsdatum (BT-9) "
                  f"noch Zahlungsbedingungen (BT-20) vorhanden",
                  "–", "BT-9 oder BT-20",
                  "SpecifiedTradePaymentTerms/DueDateDateTime oder Description" if fmt == "CII"
                  else "PaymentMeans/PaymentDueDate oder PaymentTerms/Note")

    # ── BR-CO-26: Verkäufer-ID (BT-29/30) oder USt-IdNr (BT-31) oder StNr (BT-32) ─
    if not any([bt29, bt30, bt31, bt32]):
        melde("BR-CO-26",
              "Keine Verkäuferkennung vorhanden: weder BT-29/BT-30 (ID/Org-ID) "
              "noch BT-31 (USt-IdNr.) noch BT-32 (Steuernummer)",
              "–", "BT-29 ∨ BT-30 ∨ BT-31 ∨ BT-32",
              "SellerTradeParty/ID oder SpecifiedLegalOrganization/ID oder SpecifiedTaxRegistration/ID"
              if fmt == "CII"
              else "AccountingSupplierParty/Party/PartyIdentification/ID oder PartyLegalEntity/CompanyID")

    # ── BR-CO-27: BT-109 = Σ BT-116 ─────────────────────────────────────────
    s_bt116 = summe(bt116_liste)
    if s_bt116 is not None and bt109 is not None:
        if abs(s_bt116 - bt109) > TOL:
            melde("BR-CO-27",
                  f"Σ Kategorie-Bemessungsgrundlagen ({s_bt116}) ≠ BT-109 TaxBasisTotal ({bt109})",
                  s_bt116, bt109, f"Σ {xp_bt116} muss = {xp_bt109}")

    # ── Konsole ───────────────────────────────────────────────────────────────
    print(f"  BR-CO Geschäftsregeln: {len(fehler)} Verstoß/Verstöße")
    for v in fehler:
        print(f"    [{v['regel']}] {v['beschreibung']}")
    return fehler



def pruefe_br_regeln(root, fmt: str) -> list[dict]:
    """
    Prüft EN 16931 Strukturregeln (BR) und deutsche CIUS-Regeln (BR-DE),
    basierend auf den offiziellen KoSIT/CEN-Definitionen (XRechnung 3.0.2).

    BR-01  : BT-24 (Spezifikationskennung) muss vorhanden sein
    BR-02  : BT-1  (Rechnungsnummer) muss vorhanden sein
    BR-03  : BT-2  (Rechnungsdatum) muss vorhanden sein
    BR-04  : BT-3  (Rechnungstyp-Code) muss vorhanden sein
    BR-05  : BT-5  (Währungscode) muss vorhanden sein
    BR-06  : BT-27 (Name des Verkäufers) muss vorhanden sein
    BR-07  : BT-44 (Name des Käufers) muss vorhanden sein
    BR-08  : BG-5  (Postanschrift Verkäufer) muss vorhanden sein
    BR-09  : BT-40 (Ländercode Verkäufer) muss vorhanden sein
    BR-10  : BG-8  (Postanschrift Käufer) muss vorhanden sein
    BR-11  : BT-55 (Ländercode Käufer) muss vorhanden sein
    BR-14  : BT-112 (Gesamtbetrag inkl. MwSt.) muss vorhanden sein
    BR-16  : BG-25 (mind. eine Rechnungsposition) muss vorhanden sein
    BR-24  : BT-126 (Positionsnummer) je Position Pflicht
    BR-29  : BT-129 (Menge) je Position Pflicht
    BR-30  : BT-130 (Mengeneinheit-Code, Attribut unitCode) je Position Pflicht
    BR-46  : BT-131 (Positionsnettobetrag) je Position Pflicht
    BR-CO-18: BT-131 = BT-146 × BT-129 / BT-149 ± Positionszuschläge/-abzüge
    BR-DE-1 : BT-10 (Käuferreferenz / Leitweg-ID) muss vorhanden sein
    BR-DE-3 : BT-41 (Ansprechpartner Verkäufer) muss vorhanden sein
    BR-DE-4 : BT-42 (Telefonnummer Verkäufer) muss vorhanden sein
    """
    ns     = NS_CII if fmt == "CII" else NS_UBL
    fehler = []
    TOL    = 0.02

    def melde(regel, beschreibung, ist, soll, xpath):
        fehler.append({
            "regel":         regel,
            "beschreibung":  beschreibung,
            "ist_wert":      str(ist) if ist is not None else "–",
            "soll_wert":     str(soll) if soll is not None else "–",
            "xpath_anzeige": xpath,
        })

    def t(xpath):
        return txt(root, xpath, ns)

    def el_exists(xpath):
        try:
            return len(root.xpath(xpath, namespaces=ns)) > 0
        except Exception:
            return False

    def alle_el(xpath):
        try:
            return root.xpath(xpath, namespaces=ns)
        except Exception:
            return []

    def dezimal_el(el, xp, ns_map):
        return dezimal(txt(el, xp, ns_map))

    def summe_el(el, xp, ns_map):
        try:
            vals = [dezimal((x.text or "").strip()) for x in el.xpath(xp, namespaces=ns_map)]
            vals = [v for v in vals if v is not None]
            return round(sum(vals), 2) if vals else None
        except Exception:
            return None

    # ── Format-spezifische XPaths ──────────────────────────────────────────
    if fmt == "CII":
        xp_bt24   = ".//rsm:ExchangedDocumentContext/ram:GuidelineSpecifiedDocumentContextParameter/ram:ID"
        xp_bt1    = ".//rsm:ExchangedDocument/ram:ID"
        xp_bt2    = ".//rsm:ExchangedDocument/ram:IssueDateTime/udt:DateTimeString"
        xp_bt3    = ".//rsm:ExchangedDocument/ram:TypeCode"
        xp_bt5    = ".//ram:ApplicableHeaderTradeSettlement/ram:InvoiceCurrencyCode"
        xp_bt27   = ".//ram:SellerTradeParty/ram:Name"
        xp_bt44   = ".//ram:BuyerTradeParty/ram:Name"
        xp_bg5    = ".//ram:SellerTradeParty/ram:PostalTradeAddress"
        xp_bt40   = ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:CountryID"
        xp_bg8    = ".//ram:BuyerTradeParty/ram:PostalTradeAddress"
        xp_bt55   = ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:CountryID"
        xp_bt112  = ".//ram:SpecifiedTradeSettlementHeaderMonetarySummation/ram:GrandTotalAmount"
        xp_bt10   = ".//ram:ApplicableHeaderTradeAgreement/ram:BuyerReference"
        xp_bt41   = ".//ram:SellerTradeParty/ram:DefinedTradeContact/ram:PersonName"
        xp_bt42   = ".//ram:SellerTradeParty/ram:DefinedTradeContact/ram:TelephoneUniversalCommunication/ram:CompleteNumber"
        xp_pos    = ".//ram:IncludedSupplyChainTradeLineItem"
        xp_bt126  = "ram:AssociatedDocumentLineDocument/ram:LineID"
        xp_bt129  = "ram:SpecifiedLineTradeDelivery/ram:BilledQuantity"
        xp_bt131  = "ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount"
        xp_bt146  = "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:ChargeAmount"
        xp_bt149  = "ram:SpecifiedLineTradeAgreement/ram:NetPriceProductTradePrice/ram:BasisQuantity"
        xp_p_rab  = "ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeAllowanceCharge[ram:ChargeIndicator/udt:Indicator[text()=\'false\']]/ram:ActualAmount"
        xp_p_zus  = "ram:SpecifiedLineTradeSettlement/ram:SpecifiedTradeAllowanceCharge[ram:ChargeIndicator/udt:Indicator[text()=\'true\']]/ram:ActualAmount"
        d = "/CrossIndustryInvoice"
        s = d + "/SupplyChainTradeTransaction"
        ha = s + "/ApplicableHeaderTradeAgreement"
        hs = s + "/ApplicableHeaderTradeSettlement"
        pl = s + "/IncludedSupplyChainTradeLineItem"
        disp = {
            "bt24":  d + "/ExchangedDocumentContext/GuidelineSpecifiedDocumentContextParameter/ID",
            "bt1":   d + "/ExchangedDocument/ID",
            "bt2":   d + "/ExchangedDocument/IssueDateTime/DateTimeString",
            "bt3":   d + "/ExchangedDocument/TypeCode",
            "bt5":   hs + "/InvoiceCurrencyCode",
            "bt27":  ha + "/SellerTradeParty/Name",
            "bt44":  ha + "/BuyerTradeParty/Name",
            "bg5":   ha + "/SellerTradeParty/PostalTradeAddress",
            "bt40":  ha + "/SellerTradeParty/PostalTradeAddress/CountryID",
            "bg8":   ha + "/BuyerTradeParty/PostalTradeAddress",
            "bt55":  ha + "/BuyerTradeParty/PostalTradeAddress/CountryID",
            "bt112": hs + "/SpecifiedTradeSettlementHeaderMonetarySummation/GrandTotalAmount",
            "bt10":  ha + "/BuyerReference",
            "bt41":  ha + "/SellerTradeParty/DefinedTradeContact/PersonName",
            "bt42":  ha + "/SellerTradeParty/DefinedTradeContact/TelephoneUniversalCommunication/CompleteNumber",
            "pos":   pl,
            "bt126": pl + "/AssociatedDocumentLineDocument/LineID",
            "bt129": pl + "/SpecifiedLineTradeDelivery/BilledQuantity",
            "bt131": pl + "/SpecifiedLineTradeSettlement/SpecifiedTradeSettlementLineMonetarySummation/LineTotalAmount",
        }
        NS_POS = NS_CII
    else:
        xp_bt24   = ".//cbc:CustomizationID"
        xp_bt1    = ".//cbc:ID[parent::*[local-name()=\'Invoice\']]"
        xp_bt2    = ".//cbc:IssueDate"
        xp_bt3    = ".//cbc:InvoiceTypeCode"
        xp_bt5    = ".//cbc:DocumentCurrencyCode"
        xp_bt27   = ".//cac:AccountingSupplierParty/cac:Party/cac:PartyLegalEntity/cbc:RegistrationName"
        xp_bt44   = ".//cac:AccountingCustomerParty/cac:Party/cac:PartyLegalEntity/cbc:RegistrationName"
        xp_bg5    = ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress"
        xp_bt40   = ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cac:Country/cbc:IdentificationCode"
        xp_bg8    = ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress"
        xp_bt55   = ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cac:Country/cbc:IdentificationCode"
        xp_bt112  = ".//cac:LegalMonetaryTotal/cbc:TaxInclusiveAmount"
        xp_bt10   = ".//cbc:BuyerReference"
        xp_bt41   = ".//cac:AccountingSupplierParty/cac:Party/cac:Contact/cbc:Name"
        xp_bt42   = ".//cac:AccountingSupplierParty/cac:Party/cac:Contact/cbc:Telephone"
        xp_pos    = ".//cac:InvoiceLine"
        xp_bt126  = "cbc:ID"
        xp_bt129  = "cbc:InvoicedQuantity"
        xp_bt131  = "cbc:LineExtensionAmount"
        xp_bt146  = "cac:Price/cbc:PriceAmount"
        xp_bt149  = "cac:Price/cbc:BaseQuantity"
        xp_p_rab  = "cac:AllowanceCharge[cbc:ChargeIndicator[text()=\'false\']]/cbc:Amount"
        xp_p_zus  = "cac:AllowanceCharge[cbc:ChargeIndicator[text()=\'true\']]/cbc:Amount"
        disp = {
            "bt24":  "Invoice/CustomizationID",
            "bt1":   "Invoice/ID",
            "bt2":   "Invoice/IssueDate",
            "bt3":   "Invoice/InvoiceTypeCode",
            "bt5":   "Invoice/DocumentCurrencyCode",
            "bt27":  "Invoice/AccountingSupplierParty/Party/PartyLegalEntity/RegistrationName",
            "bt44":  "Invoice/AccountingCustomerParty/Party/PartyLegalEntity/RegistrationName",
            "bg5":   "Invoice/AccountingSupplierParty/Party/PostalAddress",
            "bt40":  "Invoice/AccountingSupplierParty/Party/PostalAddress/Country/IdentificationCode",
            "bg8":   "Invoice/AccountingCustomerParty/Party/PostalAddress",
            "bt55":  "Invoice/AccountingCustomerParty/Party/PostalAddress/Country/IdentificationCode",
            "bt112": "Invoice/LegalMonetaryTotal/TaxInclusiveAmount",
            "bt10":  "Invoice/BuyerReference",
            "bt41":  "Invoice/AccountingSupplierParty/Party/Contact/Name",
            "bt42":  "Invoice/AccountingSupplierParty/Party/Contact/Telephone",
            "pos":   "Invoice/InvoiceLine",
            "bt126": "Invoice/InvoiceLine/ID",
            "bt129": "Invoice/InvoiceLine/InvoicedQuantity",
            "bt131": "Invoice/InvoiceLine/LineExtensionAmount",
        }
        NS_POS = NS_UBL

    # ── Hilfsfunktionen (positionsspezifisch) ─────────────────────────────
    def p_val(el, xp): return txt(el, xp, NS_POS)
    def p_dez(el, xp): return dezimal_el(el, xp, NS_POS)
    def p_sum(el, xp): return summe_el(el, xp, NS_POS)

    # ── Kopf-Prüfungen ──────────────────────────────────────────────────────

    # BR-01
    if not t(xp_bt24):
        melde("BR-01", "Spezifikationskennung (BT-24) fehlt", "–", "Pflicht", disp["bt24"])
    # BR-02
    if not t(xp_bt1):
        melde("BR-02", "Rechnungsnummer (BT-1) fehlt", "–", "Pflicht", disp["bt1"])
    # BR-03
    if not t(xp_bt2):
        melde("BR-03", "Rechnungsdatum (BT-2) fehlt", "–", "Pflicht", disp["bt2"])
    # BR-04
    if not t(xp_bt3):
        melde("BR-04", "Rechnungstyp-Code (BT-3) fehlt", "–", "Pflicht", disp["bt3"])
    # BR-05
    if not t(xp_bt5):
        melde("BR-05", "Währungscode (BT-5) fehlt", "–", "Pflicht", disp["bt5"])
    # BR-06: Name des Verkäufers (BT-27) – entweder PartyLegalEntity/RegistrationName ODER PartyName/Name
    if fmt == "UBL":
        bt27_alternativ = t(".//cac:AccountingSupplierParty/cac:Party/cac:PartyName/cbc:Name")
        if not t(xp_bt27) and not bt27_alternativ:
            melde("BR-06", "Name des Verkäufers (BT-27) fehlt (weder PartyLegalEntity/RegistrationName noch PartyName/Name)",
                  "–", "Pflicht",
                  "Invoice/AccountingSupplierParty/Party/PartyLegalEntity/RegistrationName "
                  "oder Invoice/AccountingSupplierParty/Party/PartyName/Name")
    else:
        if not t(xp_bt27):
            melde("BR-06", "Name des Verkäufers (BT-27) fehlt", "–", "Pflicht", disp["bt27"])

    # BR-07: Name des Käufers (BT-44) – entweder PartyLegalEntity/RegistrationName ODER PartyName/Name
    if fmt == "UBL":
        bt44_alternativ = t(".//cac:AccountingCustomerParty/cac:Party/cac:PartyName/cbc:Name")
        if not t(xp_bt44) and not bt44_alternativ:
            melde("BR-07", "Name des Käufers (BT-44) fehlt (weder PartyLegalEntity/RegistrationName noch PartyName/Name)",
                  "–", "Pflicht",
                  "Invoice/AccountingCustomerParty/Party/PartyLegalEntity/RegistrationName "
                  "oder Invoice/AccountingCustomerParty/Party/PartyName/Name")
    else:
        if not t(xp_bt44):
            melde("BR-07", "Name des Käufers (BT-44) fehlt", "–", "Pflicht", disp["bt44"])
    # BR-08: Postanschrift Verkäufer (BG-5) muss als Gruppe existieren
    if not el_exists(xp_bg5):
        melde("BR-08", "Postanschrift des Verkäufers (BG-5) fehlt komplett",
              "–", "Pflicht", disp["bg5"])
    # BR-09
    if not t(xp_bt40):
        melde("BR-09", "Ländercode Verkäufer (BT-40) fehlt", "–", "Pflicht", disp["bt40"])
    # BR-10: Postanschrift Käufer (BG-8) muss als Gruppe existieren
    if not el_exists(xp_bg8):
        melde("BR-10", "Postanschrift des Käufers (BG-8) fehlt komplett",
              "–", "Pflicht", disp["bg8"])
    # BR-11
    if not t(xp_bt55):
        melde("BR-11", "Ländercode Käufer (BT-55) fehlt", "–", "Pflicht", disp["bt55"])
    # BR-14
    if not t(xp_bt112):
        melde("BR-14", "Gesamtbetrag inkl. MwSt. (BT-112) fehlt", "–", "Pflicht", disp["bt112"])
    # BR-16
    positionen = alle_el(xp_pos)
    if not positionen:
        melde("BR-16", "Keine Rechnungsposition (BG-25) vorhanden – mind. eine Pflicht",
              0, "≥ 1", disp["pos"])

    # ── Positions-Prüfungen BR-24, BR-29, BR-30, BR-46, BR-CO-18 ─────────
    for i, el in enumerate(positionen, 1):
        lbl = f"Position {i}"

        # BR-24: Positionsnummer (BT-126)
        if not p_val(el, xp_bt126):
            melde("BR-24", f"{lbl}: Positionsnummer (BT-126) fehlt",
                  "–", "Pflicht", f"{disp['bt126']} [{i}]")

        # BR-29: Menge (BT-129)
        bt129_els = el.xpath(xp_bt129, namespaces=NS_POS)
        bt129_val = (bt129_els[0].text or "").strip() if bt129_els else ""
        if not bt129_val:
            melde("BR-29", f"{lbl}: Menge (BT-129) fehlt",
                  "–", "Pflicht", f"{disp['bt129']} [{i}]")

        # BR-30: Mengeneinheit-Code (BT-130, unitCode Attribut)
        unitcode = bt129_els[0].get("unitCode", "").strip() if bt129_els else ""
        if bt129_val and not unitcode:
            melde("BR-30", f"{lbl}: Mengeneinheit-Code (BT-130, Attribut unitCode) fehlt",
                  "–", "Pflicht", f"{disp['bt129']}[@unitCode] [{i}]")

    # ── BR-46: Jede MwSt-Aufschlüsselung (BG-23) muss Steuerbetrag (BT-117) haben ─
    # Offiziell (CEN schematron): context=cac:TaxTotal/cac:TaxSubtotal, test=exists(cbc:TaxAmount)
    # CII-Äquivalent: ApplicableHeaderTradeSettlement/ApplicableTradeTax (nur Kopfebene, NICHT Positionsebene)
    if fmt == "CII":
        vat_subtotals_cii = alle_el(".//ram:ApplicableHeaderTradeSettlement/ram:ApplicableTradeTax")
        for i, el in enumerate(vat_subtotals_cii, 1):
            if not txt(el, "ram:CalculatedAmount", NS_CII):
                melde("BR-46",
                      f"MwSt-Aufschlüsselung {i} (BG-23): Steuerbetrag (BT-117/CalculatedAmount) fehlt",
                      "–", "Pflicht",
                      "/CrossIndustryInvoice/SupplyChainTradeTransaction/"
                      "ApplicableHeaderTradeSettlement/ApplicableTradeTax/CalculatedAmount")
    else:
        vat_subtotals_ubl = alle_el(".//cac:TaxTotal/cac:TaxSubtotal")
        for i, el in enumerate(vat_subtotals_ubl, 1):
            if not txt(el, "cbc:TaxAmount", NS_UBL):
                melde("BR-46",
                      f"MwSt-Aufschlüsselung {i} (BG-23): Steuerbetrag (BT-117/TaxAmount) fehlt",
                      "–", "Pflicht",
                      "Invoice/TaxTotal/TaxSubtotal/TaxAmount")

    # ── BR-54: Jedes Artikelattribut (BG-32) muss Name (BT-160) und Wert (BT-161) haben ─
    # Offiziell (CEN schematron): context=Item/AdditionalItemProperty, test=exists(Name) and exists(Value)
    if fmt == "CII":
        item_attrs_cii = alle_el(".//ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedTradeProduct/ram:ApplicableProductCharacteristic")
        for i, el in enumerate(item_attrs_cii, 1):
            has_name  = bool(txt(el, "ram:Description", NS_CII))
            has_value = bool(txt(el, "ram:Value", NS_CII))
            if not has_name or not has_value:
                melde("BR-54",
                      f"Artikelattribut {i} (BG-32): {'Name (BT-160)' if not has_name else ''}"
                      f"{' und ' if not has_name and not has_value else ''}"
                      f"{'Wert (BT-161)' if not has_value else ''} fehlt",
                      "–", "Pflicht",
                      "/CrossIndustryInvoice/SupplyChainTradeTransaction/"
                      "IncludedSupplyChainTradeLineItem/SpecifiedTradeProduct/"
                      "ApplicableProductCharacteristic/Description oder Value")
    else:
        item_attrs_ubl = alle_el(".//cac:InvoiceLine/cac:Item/cac:AdditionalItemProperty")
        for i, el in enumerate(item_attrs_ubl, 1):
            has_name  = bool(txt(el, "cbc:Name",  NS_UBL))
            has_value = bool(txt(el, "cbc:Value", NS_UBL))
            if not has_name or not has_value:
                melde("BR-54",
                      f"Artikelattribut {i} (BG-32): {'Name (BT-160)' if not has_name else ''}"
                      f"{' und ' if not has_name and not has_value else ''}"
                      f"{'Wert (BT-161)' if not has_value else ''} fehlt",
                      "–", "Pflicht",
                      "Invoice/InvoiceLine/Item/AdditionalItemProperty/Name oder Value")

    # ── BR-DE Regeln (CIUS XRechnung KoSIT, nur validierte Teilmenge) ───────

    if fmt == "CII":
        xp_bt37 = ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:CityName"
        xp_bt38 = ".//ram:SellerTradeParty/ram:PostalTradeAddress/ram:PostcodeCode"
        xp_bt41 = ".//ram:SellerTradeParty/ram:DefinedTradeContact/ram:PersonName"
        xp_bt52 = ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:CityName"
        xp_bt53 = ".//ram:BuyerTradeParty/ram:PostalTradeAddress/ram:PostcodeCode"
        d_bt37  = ha + "/SellerTradeParty/PostalTradeAddress/CityName"
        d_bt38  = ha + "/SellerTradeParty/PostalTradeAddress/PostcodeCode"
        d_bt41  = ha + "/SellerTradeParty/DefinedTradeContact/PersonName"
        d_bt52  = ha + "/BuyerTradeParty/PostalTradeAddress/CityName"
        d_bt53  = ha + "/BuyerTradeParty/PostalTradeAddress/PostcodeCode"
    else:
        xp_bt37 = ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cbc:CityName"
        xp_bt38 = ".//cac:AccountingSupplierParty/cac:Party/cac:PostalAddress/cbc:PostalZone"
        xp_bt41 = ".//cac:AccountingSupplierParty/cac:Party/cac:Contact/cbc:Name"
        xp_bt52 = ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cbc:CityName"
        xp_bt53 = ".//cac:AccountingCustomerParty/cac:Party/cac:PostalAddress/cbc:PostalZone"
        d_bt37  = "Invoice/AccountingSupplierParty/Party/PostalAddress/CityName"
        d_bt38  = "Invoice/AccountingSupplierParty/Party/PostalAddress/PostalZone"
        d_bt41  = "Invoice/AccountingSupplierParty/Party/Contact/Name"
        d_bt52  = "Invoice/AccountingCustomerParty/Party/PostalAddress/CityName"
        d_bt53  = "Invoice/AccountingCustomerParty/Party/PostalAddress/PostalZone"

    # BR-DE-3: BT-37 (Seller city / Ort des Verkäufers)
    if not t(xp_bt37):
        melde("BR-DE-3",
              "Ort des Verkäufers (BT-37) fehlt – Pflicht gemäß CIUS XRechnung",
              "–", "Pflicht", d_bt37)

    # BR-DE-4: BT-38 (Seller post code / PLZ des Verkäufers)
    if not t(xp_bt38):
        melde("BR-DE-4",
              "Postleitzahl des Verkäufers (BT-38) fehlt – Pflicht gemäß CIUS XRechnung",
              "–", "Pflicht", d_bt38)

    # BR-DE-8: BT-52 (Buyer city / Ort des Käufers)
    if not t(xp_bt52):
        melde("BR-DE-8",
              "Ort des Käufers (BT-52) fehlt – Pflicht gemäß CIUS XRechnung",
              "–", "Pflicht", d_bt52)

    # BR-DE-9: BT-53 (Buyer post code / PLZ des Käufers)
    if not t(xp_bt53):
        melde("BR-DE-9",
              "Postleitzahl des Käufers (BT-53) fehlt – Pflicht gemäß CIUS XRechnung",
              "–", "Pflicht", d_bt53)

    print(f"  BR / BR-DE Regeln: {len(fehler)} Verstoß/Verstöße")
    for v in fehler:
        print(f"    [{v['regel']}] {v['beschreibung']}")
    return fehler

def erstelle_pdf_snippet(pdf_path: str, suchbegriffe: list[str], out_path: str) -> bool:
    """
    Rendert die erste Seite der PDF, auf der ein Suchbegriff vorkommt,
    als PNG und speichert sie nach out_path.
    Gibt True zurück wenn erfolgreich.
    """
    try:
        import fitz
        doc = fitz.open(pdf_path)
        for page in doc:
            text = page.get_text().lower()
            treffer = [b for b in suchbegriffe if b and b.lower() in text]
            if treffer or page.number == 0:
                pix = page.get_pixmap(dpi=150)
                pix.save(out_path)
                return True
    except ImportError:
        print("  [WARN] PyMuPDF nicht installiert – kein PDF-Snippet.")
    except Exception as e:
        print(f"  [WARN] PDF-Snippet fehlgeschlagen: {e}")
    return False


def erstelle_outlook_entwurf(
    empfaenger:      str,
    betreff:         str,
    body_html:       str,
    anhang_pfade:    list[str],
):
    """Öffnet einen Outlook-Entwurf via win32com (kein automatischer Versand)."""
    ABSENDER = "edi.management@baywa.de"
    CC       = "edi.management@baywa.de"
    try:
        import win32com.client as win32
        outlook = win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # olMailItem
        mail.To = empfaenger
        mail.CC = CC
        mail.Subject = betreff
        mail.HTMLBody = body_html

        # Absender setzen – drei Strategien der Reihe nach:
        absender_gesetzt = False

        # 1. Vollwertiges Konto (z.B. eigenes Postfach direkt als Konto eingerichtet)
        try:
            for account in outlook.Session.Accounts:
                if account.SmtpAddress.lower() == ABSENDER.lower():
                    mail.SendUsingAccount = account
                    absender_gesetzt = True
                    print(f"  → Absender via SendUsingAccount: {ABSENDER}")
                    break
        except Exception:
            pass

        # 2. Freigegebenes Postfach / Exchange-Store
        if not absender_gesetzt:
            try:
                for store in outlook.Session.Stores:
                    try:
                        root = store.GetRootFolder()
                        # Exchange-Adresse aus dem Store-DisplayName oder Owner prüfen
                        store_name = store.DisplayName.lower()
                        if ABSENDER.split("@")[0].lower() in store_name or \
                           ABSENDER.lower() in store_name:
                            # Store gefunden – über dessen Account senden
                            for account in outlook.Session.Accounts:
                                if account.DeliveryStore and \
                                   account.DeliveryStore.StoreID == store.StoreID:
                                    mail.SendUsingAccount = account
                                    absender_gesetzt = True
                                    print(f"  → Absender via Store-Account: {ABSENDER}")
                                    break
                    except Exception:
                        continue
                    if absender_gesetzt:
                        break
            except Exception:
                pass

        # 3. SentOnBehalfOfName (erfordert Delegate-Berechtigung „Senden als" oder „Senden im Auftrag von")
        if not absender_gesetzt:
            try:
                mail.SentOnBehalfOfName = ABSENDER
                absender_gesetzt = True
                print(f"  → Absender via SentOnBehalfOfName: {ABSENDER}")
            except Exception:
                pass

        if not absender_gesetzt:
            print(f"  [WARN] Absender konnte nicht auf {ABSENDER} gesetzt werden – "
                  f"Outlook verwendet Standardkonto. "
                  f"Bitte im Entwurf das Von-Feld manuell prüfen.")

        for pfad in anhang_pfade:
            if os.path.exists(pfad):
                mail.Attachments.Add(os.path.abspath(pfad))
        mail.Display(False)  # False = nicht modal, kein Send
        print(f"  [OK] Outlook-Entwurf geöffnet für: {empfaenger}, CC: {CC}")
    except ImportError:
        print("  [WARN] win32com nicht verfügbar. Speichere Mail als .eml-Datei.")
        speichere_eml(empfaenger, betreff, body_html, anhang_pfade)
    except Exception as e:
        print(f"  [FEHLER] Outlook: {e}")
        speichere_eml(empfaenger, betreff, body_html, anhang_pfade)


def speichere_eml(empfaenger, betreff, body_html, anhang_pfade):
    """Fallback: .eml-Datei erstellen (öffnet sich in Outlook per Doppelklick)."""
    import email.mime.multipart
    import email.mime.text
    import email.mime.base
    import email.encoders

    msg = email.mime.multipart.MIMEMultipart("mixed")
    msg["To"] = empfaenger
    msg["CC"] = "edi.management@baywa.de"
    msg["Subject"] = betreff
    msg["From"] = "edi.management@baywa.de"

    alt = email.mime.multipart.MIMEMultipart("alternative")
    alt.attach(email.mime.text.MIMEText(body_html, "html", "utf-8"))
    msg.attach(alt)

    for pfad in anhang_pfade:
        if os.path.exists(pfad):
            with open(pfad, "rb") as f:
                teil = email.mime.base.MIMEBase("application", "octet-stream")
                teil.set_payload(f.read())
                email.encoders.encode_base64(teil)
                teil.add_header("Content-Disposition", "attachment",
                                filename=os.path.basename(pfad))
                msg.attach(teil)

    out = os.path.join(tempfile.gettempdir(), "erechnung_fehlermail.eml")
    with open(out, "wb") as f:
        f.write(msg.as_bytes())
    print(f"  [OK] .eml gespeichert: {out}")
    os.startfile(out)  # Windows: öffnet Outlook


def baue_mail_html(
    lieferant:      str,
    lieferant_nr:   str | None,
    fmt:            str,
    dateiname:      str,
    rechnungsnr:    str | None,
    fehler:         list[dict],
    fehler_baywa:   list[dict],
    fehler_brco:    list[dict],
    fehler_br:      list[dict],
    refuse:         bool = False,
) -> str:
    """Erstellt den HTML-Mailbody."""
    li_nr_text = f" (Lief.-Nr. {lieferant_nr})" if lieferant_nr else ""
    re_nr_text = f", Rechnungsnummer <strong>{rechnungsnr}</strong>" if rechnungsnr else ""

    # Prüfen ob Bestellnummer unter den BayWa-Fehlern
    bestellnr_fehlt = any(f["bt"] == "BT-13" for f in fehler_baywa)

    def tabellenzeilen(fehlerliste, start=1):
        zeilen = ""
        for i, f in enumerate(fehlerliste, start):
            xpath_html = f['xpath_anzeige'].replace("\n", "<br>")
            zeilen += f"""
        <tr>
          <td style="padding:4px 8px; border:1px solid #ccc;">{i}</td>
          <td style="padding:4px 8px; border:1px solid #ccc;">{f['bt']}</td>
          <td style="padding:4px 8px; border:1px solid #ccc;">{f['label']}</td>
          <td style="padding:4px 8px; border:1px solid #ccc; font-family:monospace; font-size:11px;">{xpath_html}</td>
        </tr>"""
        return zeilen

    fehler_zeilen       = tabellenzeilen(fehler, 1)
    fehler_baywa_zeilen = tabellenzeilen(fehler_baywa, 1)

    # Bedingter Hinweis zur Bestellnummer (als reiner <li>-Inhalt, ohne &bull; und <br>)
    if bestellnr_fehlt:
        hinweis_bestellnr_text = (
            "<strong>Bestellnummer (BT-13):</strong> "
            "Sofern bei der Bestellung eine Bestellnummer übermittelt wurde, ist diese zwingend "
            "in der Rechnung anzugeben. Sie muss im XML-Datenteil im Feld "
            "<code>BuyerOrderReferencedDocument/IssuerAssignedID</code> (CII) bzw. "
            "<code>OrderReference/ID</code> (UBL) eingetragen sein."
        )
    else:
        hinweis_bestellnr_text = (
            "Die <strong>Bestellnummer</strong> (BT-13) muss im Feld "
            "<code>BuyerOrderReferencedDocument/IssuerAssignedID</code> (CII) bzw. "
            "<code>OrderReference/ID</code> (UBL) eingetragen sein."
        )

    # Format-Label für Mailbody (gleiche Logik wie baue_betreff)
    FACTURX_LEVEL = {"minimum", "basicwl", "basic", "en16931", "extended", "factur-x", "zugferd"}
    fmt_lower = fmt.lower()
    if "zugferd" in fmt_lower or "factur-x" in fmt_lower or fmt_lower in FACTURX_LEVEL:
        fmt_label_body = "ZUGFeRD"
    elif fmt == "CII":
        fmt_label_body = "XRechnung (CII)"
    elif "ubl" in fmt_lower:
        fmt_label_body = "XRechnung (UBL)"
    elif fmt == "UNBEKANNT":
        fmt_label_body = "E-Rechnung"
    else:
        fmt_label_body = fmt
    if refuse:
        abweisungs_absatz = f"""<p style="color:#cc0000;">
Wir weisen Ihre Rechnung{(' (Rechnungsnummer ' + rechnungsnr + ')') if rechnungsnr else ''} daher ab und bitten Sie,
uns eine korrigierte Rechnung mit den oben genannten Pflichtangaben zuzusenden.
</p>"""
        schluss_hinweis = (
            "<p>Bitte geben Sie diese Anforderung an Ihre IT oder Ihren Dienstleister weiter.</p>"
            "<p>Um zeitnahe Rückmeldung wird gebeten.</p>"
            "<p>Für Rückfragen stehen wir gerne zur Verfügung.</p>"
        )
    else:
        abweisungs_absatz = ""
        schluss_hinweis = (
            "<p>Bitte geben Sie diese Anforderung an Ihre IT oder Ihren Dienstleister weiter "
            "und senden Sie diese Informationen "
            "<strong><u>in den zukünftigen Rechnungen</u></strong> mit. "
            "Ansonsten müssen wir Ihre Rechnungen leider in Zukunft abweisen.</p>"
            "<p>Um zeitnahe Rückmeldung wird gebeten.</p>"
            "<p>Für Rückfragen stehen wir gerne zur Verfügung.</p>"
        )

    # Einleitungstext je nach Fehlerart
    hat_ustg  = bool(fehler)
    hat_baywa = bool(fehler_baywa)
    hat_brco  = bool(fehler_brco)
    hat_br    = bool(fehler_br)

    teile = []
    if hat_ustg:  teile.append("Abweichungen von den Pflichtangaben gemäß <strong>§&nbsp;14&nbsp;UStG</strong>")
    if hat_baywa: teile.append("fehlende BayWa-Pflichtdaten")
    if hat_brco:  teile.append("rechnerische Fehler (BR-CO Geschäftsregeln)")
    if hat_br:    teile.append("Strukturverstöße (BR / BR-DE)")
    einleitung_fehler = " sowie ".join(teile) if teile else "Fehler"

    # Tabelle §14 UStG
    tabelle_ustg = ""
    if hat_ustg:
        tabelle_ustg = f"""
<p style="margin-top:12px;"><strong>Pflichtfelder gemäß §14 UStG</strong></p>
<table style="border-collapse:collapse; width:100%; table-layout:fixed; margin-bottom:16px;">
  <colgroup>
    <col style="width:28px">
    <col style="width:100px">
    <col style="width:220px">
    <col>
  </colgroup>
  <thead>
    <tr style="background:#018249; color:white;">
      <th style="padding:6px 8px; border:1px solid #018249;">#</th>
      <th style="padding:6px 8px; border:1px solid #018249;">BT-Nr.</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Pflichtfeld (§14 UStG)</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Erwarteter XML-Pfad</th>
    </tr>
  </thead>
  <tbody>{fehler_zeilen}
  </tbody>
</table>"""

    # Tabelle BayWa-Pflichtdaten
    tabelle_baywa = ""
    if hat_baywa:
        tabelle_baywa = f"""
<p style="margin-top:12px;"><strong>Pflichtdaten BayWa</strong></p>
<table style="border-collapse:collapse; width:100%; table-layout:fixed; margin-bottom:16px;">
  <colgroup>
    <col style="width:28px">
    <col style="width:100px">
    <col style="width:220px">
    <col>
  </colgroup>
  <thead>
    <tr style="background:#018249; color:white;">
      <th style="padding:6px 8px; border:1px solid #018249;">#</th>
      <th style="padding:6px 8px; border:1px solid #018249;">BT-Nr.</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Pflichtdaten BayWa</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Erwarteter XML-Pfad</th>
    </tr>
  </thead>
  <tbody>{fehler_baywa_zeilen}
  </tbody>
</table>"""

    # Tabelle BR-CO Geschäftsregeln
    tabelle_brco = ""
    if hat_brco:
        brco_zeilen = ""
        for i, v in enumerate(fehler_brco, 1):
            brco_zeilen += f"""
        <tr>
          <td style="padding:4px 8px; border:1px solid #ccc;">{i}</td>
          <td style="padding:4px 8px; border:1px solid #ccc;">{v['regel']}</td>
          <td style="padding:4px 8px; border:1px solid #ccc;">{v['beschreibung']}</td>
          <td style="padding:4px 8px; border:1px solid #ccc;">{v['ist_wert']}</td>
          <td style="padding:4px 8px; border:1px solid #ccc;">{v['soll_wert']}</td>
          <td style="padding:4px 8px; border:1px solid #ccc; font-family:monospace; font-size:11px;">{v['xpath_anzeige']}</td>
        </tr>"""
        tabelle_brco = f"""
<p style="margin-top:12px;"><strong>Rechnerische Fehler (BR-CO Geschäftsregeln, EN 16931)</strong></p>
<table style="border-collapse:collapse; width:100%; table-layout:fixed; margin-bottom:16px;">
  <colgroup>
    <col style="width:28px">
    <col style="width:100px">
    <col style="width:220px">
    <col style="width:80px">
    <col style="width:80px">
    <col>
  </colgroup>
  <thead>
    <tr style="background:#018249; color:white;">
      <th style="padding:6px 8px; border:1px solid #018249;">#</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Regel</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Beschreibung</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Ist-Wert</th>
      <th style="padding:6px 8px; border:1px solid #018249;">Soll-Wert</th>
      <th style="padding:6px 8px; border:1px solid #018249;">XML-Pfad</th>
    </tr>
  </thead>
  <tbody>{brco_zeilen}
  </tbody>
</table>"""

    html = f"""
<html><body style="font-family:Arial,sans-serif; font-size:13px;">
<p>Sehr geehrte Damen und Herren,</p>

<p>wir erhalten von Ihnen die Rechnungen als E-Rechnung und sind daher seit 01.01.2025 rechtlich verpflichtet den XML-Datenteil dieser Rechnungen zu verarbeiten.</p>

<p>Bei der Verarbeitung Ihrer Rechnung (<strong>{dateiname}</strong>, Format: <strong>{fmt_label_body}</strong>{re_nr_text})
haben wir {einleitung_fehler} festgestellt.</p>

{"<p>Bitte übermitteln Sie uns eine korrigierte Rechnung, die die nachfolgend aufgeführten Felder vollständig und korrekt enthält.</p>" if refuse else ""}

{tabelle_ustg}
{tabelle_baywa}
{tabelle_brco}
{("<p style='margin-top:12px;'><strong>Strukturregeln (BR / BR-DE, EN 16931)</strong></p><table style='border-collapse:collapse; width:100%; table-layout:fixed; margin-bottom:16px;'><colgroup><col style='width:28px'><col style='width:100px'><col style='width:220px'><col style='width:80px'><col style='width:80px'><col></colgroup><thead><tr style='background:#018249; color:white;'><th style='padding:6px 8px; border:1px solid #018249;'>#</th><th style='padding:6px 8px; border:1px solid #018249;'>Regel</th><th style='padding:6px 8px; border:1px solid #018249;'>Beschreibung</th><th style='padding:6px 8px; border:1px solid #018249;'>Ist-Wert</th><th style='padding:6px 8px; border:1px solid #018249;'>Soll-Wert</th><th style='padding:6px 8px; border:1px solid #018249;'>XML-Pfad</th></tr></thead><tbody>" + "".join(f"<tr><td style='padding:4px 8px; border:1px solid #ccc;'>{i}</td><td style='padding:4px 8px; border:1px solid #ccc;'>{v['regel']}</td><td style='padding:4px 8px; border:1px solid #ccc;'>{v['beschreibung']}</td><td style='padding:4px 8px; border:1px solid #ccc;'>{v['ist_wert']}</td><td style='padding:4px 8px; border:1px solid #ccc;'>{v['soll_wert']}</td><td style='padding:4px 8px; border:1px solid #ccc; font-family:monospace; font-size:11px;'>{v['xpath_anzeige']}</td></tr>" for i, v in enumerate(fehler_br, 1)) + "</tbody></table>") if hat_br else ""}

<p style="margin-top:16px;">
<strong>Bitte beachten Sie insbesondere:</strong>
</p>
<p style="margin-left:40px;">
Die XML-Daten müssen zwingend die Bestellnummer / BayWa-Bestellreferenz beinhalten, sofern in den Bestellungen enthalten.
Fehlt die Bestellnummer, ist die Angabe der GLN des Auftraggebers bzw. des Warenempfängers (bei BayWa-Betrieben) erforderlich.
Vorzugsweise sind Bestellnummer <strong><u>und</u></strong> GLN zu senden.
Die erwarteten XML-Pfade sind in obiger Tabelle angegeben.
</p>

{abweisungs_absatz}

<p>Im Anhang finden Sie die betreffende Rechnung zur Ansicht.</p>

{schluss_hinweis}

<p>Mit freundlichen Grüßen<br><br>
<strong>Armin Pösl</strong><br>
Leiter EDI Management<br>
<br>
BayWa CS GmbH<br>
Regensburger Str. 54<br>
92507 Nabburg<br>
<br>
Telefon &nbsp;+49 89 9222 5617<br>
E-Mail &nbsp;&nbsp;<a href="mailto:armin.poesl@baywa.de">armin.poesl@baywa.de</a><br>
Home &nbsp;&nbsp;&nbsp;<a href="https://www.baywa.de">www.baywa.de</a>
</p>
<p style="font-size:11px; color:#555555;">
Geschäftsführung: Johann Brunner<br>
Firmensitz München<br>
Registergericht München, HRB 186902
</p>
<p style="font-size:11px; color:#555555;">
Diese E-Mail-Mitteilung ist ausschließlich für den Empfänger bestimmt und kann vertrauliche Informationen enthalten.
Sollten Sie diese Nachricht irrtümlich erhalten, bitten wir Sie uns zu verständigen und diese Nachricht sofort zu vernichten.
</p>
<p style="color:#018249; font-size:11px;">
&#127794; <strong>Bitte denken Sie an die Umwelt, bevor Sie diese E-Mail drucken.</strong>
</p>
</body></html>
"""
    return html


def baue_betreff(fmt: str, lieferant: str, lieferant_nr: str | None, fehler: list[dict], refuse: bool = False) -> str:
    """Erstellt den Betreff der Mail.

    fmt-Werte und ihre Herkunft:
      "ZUGFeRD"        → PDF mit eingebettetem CII-XML (PyMuPDF-Extraktion)
      "ZUGFeRD-UBL"    → PDF mit eingebettetem UBL-XML (selten)
      "extended",
      "en16931",
      "basic", etc.    → Factur-X Level-Name aus facturx.get_facturx_level()
      "CII"            → reines XRechnung CII-XML (kein PDF)
      "UBL"            → reines XRechnung UBL-XML (kein PDF)
    """
    # Factur-X / ZUGFeRD Level-Namen (aus facturx.get_facturx_level())
    FACTURX_LEVEL = {"minimum", "basicwl", "basic", "en16931", "extended",
                     "factur-x", "zugferd"}

    fmt_lower = fmt.lower()

    if "zugferd" in fmt_lower or "factur-x" in fmt_lower or fmt_lower in FACTURX_LEVEL:
        fmt_label = "ZUGFeRD"
    elif fmt == "CII":
        fmt_label = "XRechnung (CII)"
    elif "ubl" in fmt_lower:
        fmt_label = "XRechnung (UBL)"
    else:
        fmt_label = "XRechnung"

    nr_teil = f" ({lieferant_nr})" if lieferant_nr else ""
    # 'label' bei Pflichtfeld-Fehlern, 'regel'+'beschreibung' bei BR-CO-Fehlern
    def fehler_kurzbez(f):
        if "label" in f:
            return f["label"].split("(")[0].strip()
        if "regel" in f:
            return f"{f['regel']}: {f['beschreibung'][:40]}"
        return str(f)

    fehler_kurz = ", ".join({fehler_kurzbez(f) for f in fehler[:3]})
    if len(fehler) > 3:
        fehler_kurz += f" +{len(fehler)-3} weitere"

    abweisung = "ABWEISUNG | " if refuse else ""
    return f"{abweisung}{fmt_label} | {lieferant}{nr_teil} | Fehlende/Falsche Informationen: {fehler_kurz}"


# ── Hauptprogramm ─────────────────────────────────────────────────────────────

def verarbeite_datei(dateipfad: str, lieferant_nr: str | None = None, refuse: bool = False):
    pfad = Path(dateipfad)
    if not pfad.exists():
        print(f"[FEHLER] Datei nicht gefunden: {dateipfad}")
        return

    print(f"\n{'='*60}")
    print(f"  Verarbeite: {pfad.name}")
    print(f"{'='*60}")

    xml_bytes = None
    pdf_pfad  = None
    profil    = None

    # 1. Datei einlesen
    suffix = pfad.suffix.lower()
    if suffix == ".pdf":
        print("  → ZUGFeRD-PDF erkannt, extrahiere XML ...")
        xml_bytes, profil = extract_xml_from_pdf(str(pfad))
        pdf_pfad = str(pfad)
        fmt = "CII"  # ZUGFeRD nutzt immer CII
    elif suffix == ".xml":
        with open(pfad, "rb") as f:
            xml_bytes = f.read()
        fmt = detect_format(xml_bytes)
        profil = fmt
        print(f"  → XML-Format erkannt: {fmt}")
    else:
        print(f"[FEHLER] Nicht unterstütztes Dateiformat: {suffix}")
        return

    # 2. XML parsen
    root = etree.fromstring(xml_bytes)

    # 3. Lieferantenname, E-Mail und Rechnungsnummer
    if fmt == "CII":
        lieferant  = get_lieferant_name_cii(root)
        email_adr  = extract_email_cii(root)
        rechnungsnr = txt(root, ".//rsm:ExchangedDocument/ram:ID", NS_CII)
    else:
        lieferant  = get_lieferant_name_ubl(root)
        email_adr  = extract_email_ubl(root)
        rechnungsnr = txt(root, ".//cbc:ID", NS_UBL)

    print(f"  Lieferant    : {lieferant}")
    print(f"  Rechnungs-Nr.: {rechnungsnr or '(nicht gefunden)'}")
    print(f"  E-Mail       : {email_adr or '(nicht gefunden)'}")

    # E-Mail-Qualität prüfen (fehlend oder noreply → BayWa-Pflichtdaten-Fehler)
    NOREPLY_MUSTER = ("noreply", "no-reply", "no_reply", "donotreply",
                      "do-not-reply", "do_not_reply", "nicht-antworten")
    xpath_email = (
        "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement"
        "/SellerTradeParty/DefinedTradeContact/EmailURIUniversalCommunication/URIID"
        if fmt == "CII" else
        "Invoice/AccountingSupplierParty/Party/Contact/ElectronicMail"
    )
    email_fehler = None
    if not email_adr:
        email_fehler = {
            "label":         "E-Mail-Adresse des Lieferanten",
            "bt":            "–",
            "xpath_anzeige": xpath_email,
            "wert":          None,
        }
        print("  [WARN] Keine E-Mail-Adresse im XML gefunden.")
        email_adr = input("  E-Mail-Adresse des Lieferanten (manuell eingeben): ").strip()
    elif any(m in email_adr.lower() for m in NOREPLY_MUSTER):
        email_fehler = {
            "label":         f"E-Mail-Adresse ist eine No-Reply-Adresse ({email_adr})",
            "bt":            "–",
            "xpath_anzeige": xpath_email,
            "wert":          None,
        }
        print(f"  [WARN] No-Reply-Adresse gefunden: {email_adr}")

    # 4. Pflichtfeldprüfung + Geschäftsregeln
    fehler, fehler_baywa = pruefe_pflichtfelder(root, fmt)
    if email_fehler:
        fehler_baywa.append(email_fehler)

    # 4a. BT-13 Formatprüfung: 10-stellig und beginnt mit "15"
    #     Gilt für alle gefundenen Bestellnummern (Kopf- und Positionsebene).
    #     Nur prüfen wenn BT-13 nicht bereits als "fehlend" gemeldet ist.
    bt13_bereits_fehlt = any(f.get("bt") == "BT-13" for f in fehler_baywa)
    if not bt13_bereits_fehlt:
        if fmt == "CII":
            bt13_xpaths = [
                ".//ram:BuyerOrderReferencedDocument/ram:IssuerAssignedID",
                ".//ram:IncludedSupplyChainTradeLineItem/ram:SpecifiedLineTradeAgreement/ram:BuyerOrderReferencedDocument/ram:IssuerAssignedID",
            ]
            disp_bt13 = (
                "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement"
                "/BuyerOrderReferencedDocument/IssuerAssignedID\n"
                "bzw. IncludedSupplyChainTradeLineItem/.../BuyerOrderReferencedDocument/IssuerAssignedID"
            )
        else:
            bt13_xpaths = [
                ".//cac:OrderReference/cbc:ID",
                ".//cac:InvoiceLine/cac:OrderLineReference/cbc:LineID",
            ]
            disp_bt13 = (
                "Invoice/OrderReference/ID\n"
                "bzw. Invoice/InvoiceLine/OrderLineReference/LineID"
            )

        bt13_werte = []
        for xp in bt13_xpaths:
            try:
                ns_map = NS_CII if fmt == "CII" else NS_UBL
                for el in root.xpath(xp, namespaces=ns_map):
                    val = (el.text or "").strip()
                    if val:
                        bt13_werte.append(val)
            except Exception:
                pass

        ungueltige = []
        for val in bt13_werte:
            if not (len(val) == 10 and val.startswith("15") and val.isdigit()):
                ungueltige.append(val)

        if bt13_werte and len(ungueltige) == len(bt13_werte):
            # Werte gefunden, aber keiner hat gültiges Format
            beispiel = ungueltige[0] if ungueltige else "?"
            fehler_baywa.append({
                "label":         f"Bestellnummer ungültig (gefunden: '{beispiel}') – "
                                 f"muss genau 10 Stellen haben und mit '15' beginnen",
                "bt":            "BT-13",
                "xpath_anzeige": disp_bt13,
                "wert":          None,
            })
            print(f"  [WARN] BT-13 Formatfehler: {ungueltige}")
        elif bt13_werte:
            # Mindestens ein Wert hat gültiges Format
            gueltige = [v for v in bt13_werte if len(v) == 10 and v.startswith("15") and v.isdigit()]
            print(f"  BT-13 Format OK: {gueltige}")

    # 4b. BT-46 GLN-Prüfung: 13-stellig, nur Ziffern, GS1-Prüfziffer korrekt
    def gln_pruefsumme_ok(gln: str) -> bool:
        """GS1-Prüfziffer-Algorithmus: Summe aus alternierend ×1/×3, dann (10 - sum%10) % 10."""
        if len(gln) != 13 or not gln.isdigit():
            return False
        summe = sum(
            int(gln[i]) * (1 if i % 2 == 0 else 3)
            for i in range(12)
        )
        pruefziffer = (10 - (summe % 10)) % 10
        return pruefziffer == int(gln[12])

    bt46_bereits_fehlt = any(f.get("bt") == "BT-46" for f in fehler_baywa)
    if not bt46_bereits_fehlt:
        if fmt == "CII":
            bt46_xpaths = [".//ram:BuyerTradeParty/ram:GlobalID[@schemeID='0088']"]
            disp_bt46 = (
                "/CrossIndustryInvoice/SupplyChainTradeTransaction/ApplicableHeaderTradeAgreement"
                "/BuyerTradeParty/GlobalID[@schemeID='0088']"
            )
        else:
            bt46_xpaths = [
                ".//cac:AccountingCustomerParty/cac:Party/cac:PartyIdentification/cbc:ID[@schemeID='0088']"
            ]
            disp_bt46 = "Invoice/AccountingCustomerParty/Party/PartyIdentification/ID[@schemeID='0088']"

        ns_map = NS_CII if fmt == "CII" else NS_UBL
        bt46_werte = []
        for xp in bt46_xpaths:
            try:
                for el in root.xpath(xp, namespaces=ns_map):
                    val = (el.text or "").strip()
                    if val:
                        bt46_werte.append(val)
            except Exception:
                pass

        for val in bt46_werte:
            if not val.isdigit() or len(val) != 13:
                fehler_baywa.append({
                    "label":         f"GLN des Auftraggebers ungültig (gefunden: '{val}') – "
                                     f"muss genau 13 Ziffern enthalten",
                    "bt":            "BT-46",
                    "xpath_anzeige": disp_bt46,
                    "wert":          None,
                })
                print(f"  [WARN] BT-46 Formatfehler (Länge/Ziffern): '{val}'")
            elif not gln_pruefsumme_ok(val):
                pruef_erwartet = (10 - (sum(int(val[i]) * (1 if i % 2 == 0 else 3) for i in range(12)) % 10)) % 10
                fehler_baywa.append({
                    "label":         f"GLN des Auftraggebers ungültig (gefunden: '{val}') – "
                                     f"GS1-Prüfziffer falsch (Stelle 13 muss '{pruef_erwartet}' sein)",
                    "bt":            "BT-46",
                    "xpath_anzeige": disp_bt46,
                    "wert":          None,
                })
                print(f"  [WARN] BT-46 Prüfziffer falsch: '{val}', erwartet Stelle 13 = {pruef_erwartet}")
            else:
                print(f"  BT-46 GLN OK: '{val}'")

    fehler_brco = pruefe_br_co_regeln(root, fmt)
    fehler_br   = pruefe_br_regeln(root, fmt)
    alle_fehler = fehler + fehler_baywa + fehler_brco + fehler_br
    print(f"\n  Gefundene Fehler gesamt: {len(alle_fehler)} "
          f"(§14 UStG: {len(fehler)}, BayWa: {len(fehler_baywa)}, "
          f"BR-CO: {len(fehler_brco)}, BR/BR-DE: {len(fehler_br)})")

    if not alle_fehler:
        print("  ✓ Alle Pflichtfelder und Geschäftsregeln OK – keine Mail nötig.")
        return

    # 5. Anhänge zusammenstellen
    anhang_pfade = []

    # Originalrechnung anhängen: PDF bevorzugt, sonst XML
    if pdf_pfad:
        anhang_pfade.append(pdf_pfad)
        print(f"  → Originalrechnung (PDF) als Anhang: {pdf_pfad}")
    else:
        xml_anhang = os.path.join(tempfile.gettempdir(), pfad.name)
        with open(xml_anhang, "wb") as f_out:
            f_out.write(xml_bytes)
        anhang_pfade.append(xml_anhang)
        print(f"  → Originalrechnung (XML) als Anhang: {xml_anhang}")

    # 6. Mail aufbauen
    betreff   = baue_betreff(profil or fmt, lieferant, lieferant_nr, alle_fehler, refuse)
    body_html = baue_mail_html(lieferant, lieferant_nr, profil or fmt, pfad.name,
                               rechnungsnr, fehler, fehler_baywa, fehler_brco, fehler_br, refuse)

    print(f"\n  Betreff: {betreff}")

    # 7. Outlook-Entwurf öffnen
    erstelle_outlook_entwurf(email_adr, betreff, body_html, anhang_pfade)


def main():
    parser = argparse.ArgumentParser(
        description="E-Rechnung §14-UStG-Prüfung + Outlook-Fehlermail"
    )
    parser.add_argument("datei", help="ZUGFeRD-PDF oder XRechnung-XML")
    parser.add_argument(
        "--lieferant-nr", "-n",
        default=None,
        help="Lieferantennummer (optional, wird in Betreff eingefügt)"
    )
    parser.add_argument(
        "--refuse", "-r",
        action="store_true",
        default=False,
        help="Rechnung abweisen: Mail enthält Abweisungstext und fordert neue Rechnung an"
    )
    args = parser.parse_args()
    verarbeite_datei(args.datei, args.lieferant_nr, args.refuse)


if __name__ == "__main__":
    main()