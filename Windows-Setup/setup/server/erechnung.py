# -*- coding: utf-8 -*-
"""E-Rechnung im Format XRechnung 3.0 (UN/CEFACT CII-Syntax).

Erzeugt die XML-Datei zu einer Rechnung (TypeCode 380) oder Stornorechnung (381).
Kleinunternehmer müssen keine E-Rechnungen ausstellen – das Format ist für Kunden gedacht,
die eine E-Rechnung verlangen, und für die Zeit nach der Kleinunternehmerregelung.
"""
import re
from xml.sax.saxutils import escape

import kern

KU_HINWEIS = "Gemäß § 19 UStG wird keine Umsatzsteuer berechnet (Kleinunternehmerregelung)."


def _e(v):
    return escape(str(v if v is not None else ""))


def _betrag(v):
    return f"{kern.runde(v):.2f}"


def _datum(iso):
    return (iso or "").replace("-", "")


def _plz_ort(text):
    m = re.match(r"^\s*(\d{4,5})\s+(.+?)\s*$", text or "")
    return (m.group(1), m.group(2)) if m else ("", (text or "").strip())


def pruefe_voraussetzungen(e, k):
    """Liste fehlender Pflichtangaben (leer = alles da)."""
    fehlt = []
    for feld, name in [("firma", "Firmenname"), ("inhaber", "Inhaber/in"), ("strasse", "Straße"), ("plz_ort", "PLZ und Ort"),
                       ("telefon", "Telefon"), ("email", "E-Mail"), ("iban", "IBAN")]:
        if not (e.get(feld) or "").strip():
            fehlt.append(f"Einstellungen: {name}")
    if not (e.get("ust_idnr") or e.get("steuernr") or "").strip():
        fehlt.append("Einstellungen: Steuernummer oder USt-IdNr.")
    if not _plz_ort(e.get("plz_ort"))[0]:
        fehlt.append("Einstellungen: PLZ und Ort im Format „12345 Ort“")
    for feld, name in [("strasse", "Straße"), ("plz", "PLZ"), ("ort", "Ort"), ("email", "E-Mail")]:
        if not (k[feld] or "").strip():
            fehlt.append(f"Kunde: {name}")
    return fehlt


def erzeuge_xrechnung(db, rid, storno=False) -> tuple:
    """Gibt (Dateiname, XML-Text) zurück."""
    e = dict(db.einstellungen())
    e["email"] = kern.absender_mail(e, "Rechnung")
    r = db.rechnung(rid)
    if not r:
        raise ValueError("Unbekannte Rechnung.")
    # Auch für Entwürfe möglich (direkt vor dem Versand) – archiviert wird die XML erst beim Versenden.
    if storno and not r["storno_nr"]:
        raise ValueError("Die Rechnung ist nicht storniert.")
    k = db.kunde(r["kunde_id"])
    fehlt = pruefe_voraussetzungen(e, k)
    if fehlt:
        raise ValueError("Für die E-Rechnung fehlen noch Angaben:\n– " + "\n– ".join(fehlt))
    pos = db.positionen(rid)
    ku = bool(r["ku"])
    kat = "E" if ku else "S"
    satz = 0 if ku else r["ust_satz"]
    netto = kern.runde(sum(kern.runde(p["preis"] * p["menge"]) for p in pos))
    ust = 0 if ku else kern.runde(netto * satz / 100)
    nr = r["storno_nr"] if storno else r["nr"]
    datum = r["storno_am"] if storno else r["datum"]
    plz, ort = _plz_ort(e["plz_ort"])
    steuer_reg = (f'<ram:SpecifiedTaxRegistration><ram:ID schemeID="VA">{_e(e["ust_idnr"])}</ram:ID></ram:SpecifiedTaxRegistration>'
                  if (e.get("ust_idnr") or "").strip() else
                  f'<ram:SpecifiedTaxRegistration><ram:ID schemeID="FC">{_e(e["steuernr"])}</ram:ID></ram:SpecifiedTaxRegistration>')
    steuer_zeile = (f"<ram:ApplicableTradeTax><ram:TypeCode>VAT</ram:TypeCode><ram:CategoryCode>{kat}</ram:CategoryCode>"
                    f"<ram:RateApplicablePercent>{satz:g}</ram:RateApplicablePercent></ram:ApplicableTradeTax>")
    zeilen = []
    for p in pos:
        menge = p["menge"]
        if p["preis"] < 0:          # 3.42: Nachlass – Preis darf nicht negativ sein (BR-27), daher negative Menge
            p = dict(p, preis=-p["preis"])
            menge = -menge
        zeilen.append(f"""
    <ram:IncludedSupplyChainTradeLineItem>
      <ram:AssociatedDocumentLineDocument><ram:LineID>{p['pos']}</ram:LineID></ram:AssociatedDocumentLineDocument>
      <ram:SpecifiedTradeProduct><ram:Name>{_e(p['beschreibung'])}</ram:Name></ram:SpecifiedTradeProduct>
      <ram:SpecifiedLineTradeAgreement><ram:NetPriceProductTradePrice><ram:ChargeAmount>{_betrag(p['preis'])}</ram:ChargeAmount></ram:NetPriceProductTradePrice></ram:SpecifiedLineTradeAgreement>
      <ram:SpecifiedLineTradeDelivery><ram:BilledQuantity unitCode="C62">{menge:g}</ram:BilledQuantity></ram:SpecifiedLineTradeDelivery>
      <ram:SpecifiedLineTradeSettlement>
        {steuer_zeile}
        <ram:SpecifiedTradeSettlementLineMonetarySummation><ram:LineTotalAmount>{_betrag(p['preis'] * menge)}</ram:LineTotalAmount></ram:SpecifiedTradeSettlementLineMonetarySummation>
      </ram:SpecifiedLineTradeSettlement>
    </ram:IncludedSupplyChainTradeLineItem>""")
    befreiung = f"<ram:ExemptionReason>{_e(KU_HINWEIS)}</ram:ExemptionReason>" if ku else ""
    referenz = (f"<ram:InvoiceReferencedDocument><ram:IssuerAssignedID>{_e(r['nr'])}</ram:IssuerAssignedID>"
                f"<ram:FormattedIssueDateTime><qdt:DateTimeString format=\"102\">{_datum(r['datum'])}</qdt:DateTimeString>"
                f"</ram:FormattedIssueDateTime></ram:InvoiceReferencedDocument>") if storno else ""
    zahlungsbedingung = ("Rechnung storniert – keine Zahlung zu leisten." if storno else
                         f"Zahlbar ohne Abzug bis {kern.datum_de(r['faellig'])}.")
    faellig = "" if storno else (f"<ram:DueDateDateTime><udt:DateTimeString format=\"102\">{_datum(r['faellig'])}"
                                 f"</udt:DateTimeString></ram:DueDateDateTime>")
    notizen = f"<ram:IncludedNote><ram:Content>{_e(KU_HINWEIS)}</ram:Content></ram:IncludedNote>" if ku else ""
    if r["notiz"]:
        notizen += f"<ram:IncludedNote><ram:Content>{_e(r['notiz'])}</ram:Content></ram:IncludedNote>"
    if storno and r["storno_grund"]:
        notizen += f"<ram:IncludedNote><ram:Content>Grund der Stornierung: {_e(r['storno_grund'])}</ram:Content></ram:IncludedNote>"
    # Verkäuferkontakt (BT-41 ff.): der Ansprechpartner des Belegs, sonst der Inhaber; Telefon/E-Mail sonst die der Firma
    kontakt = kern.ansprechpartner_von(r) or {}
    xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
  xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
  xmlns:qdt="urn:un:unece:uncefact:data:standard:QualifiedDataType:100"
  xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
  <rsm:ExchangedDocumentContext>
    <ram:BusinessProcessSpecifiedDocumentContextParameter><ram:ID>urn:fdc:peppol.eu:2017:poacc:billing:01:1.0</ram:ID></ram:BusinessProcessSpecifiedDocumentContextParameter>
    <ram:GuidelineSpecifiedDocumentContextParameter><ram:ID>urn:cen.eu:en16931:2017#compliant#urn:xeinkauf.de:kosit:xrechnung_3.0</ram:ID></ram:GuidelineSpecifiedDocumentContextParameter>
  </rsm:ExchangedDocumentContext>
  <rsm:ExchangedDocument>
    <ram:ID>{_e(nr)}</ram:ID>
    <ram:TypeCode>{381 if storno else 380}</ram:TypeCode>
    <ram:IssueDateTime><udt:DateTimeString format="102">{_datum(datum)}</udt:DateTimeString></ram:IssueDateTime>
    {notizen}
  </rsm:ExchangedDocument>
  <rsm:SupplyChainTradeTransaction>{''.join(zeilen)}
    <ram:ApplicableHeaderTradeAgreement>
      <ram:BuyerReference>{_e(k['kdnr'])}</ram:BuyerReference>
      <ram:SellerTradeParty>
        <ram:Name>{_e(e['firma'])}</ram:Name>
        <ram:DefinedTradeContact>
          <ram:PersonName>{_e(kontakt.get('name') or e['inhaber'])}</ram:PersonName>
          <ram:TelephoneUniversalCommunication><ram:CompleteNumber>{_e(kontakt.get('telefon') or e['telefon'])}</ram:CompleteNumber></ram:TelephoneUniversalCommunication>
          <ram:EmailURIUniversalCommunication><ram:URIID>{_e(kontakt.get('email') or e['email'])}</ram:URIID></ram:EmailURIUniversalCommunication>
        </ram:DefinedTradeContact>
        <ram:PostalTradeAddress><ram:PostcodeCode>{_e(plz)}</ram:PostcodeCode><ram:LineOne>{_e(e['strasse'])}</ram:LineOne><ram:CityName>{_e(ort)}</ram:CityName><ram:CountryID>DE</ram:CountryID></ram:PostalTradeAddress>
        <ram:URIUniversalCommunication><ram:URIID schemeID="EM">{_e(e['email'])}</ram:URIID></ram:URIUniversalCommunication>
        {steuer_reg}
      </ram:SellerTradeParty>
      <ram:BuyerTradeParty>
        <ram:Name>{_e(k['name'])}</ram:Name>
        <ram:PostalTradeAddress><ram:PostcodeCode>{_e(k['plz'])}</ram:PostcodeCode><ram:LineOne>{_e(k['strasse'])}</ram:LineOne><ram:CityName>{_e(k['ort'])}</ram:CityName><ram:CountryID>DE</ram:CountryID></ram:PostalTradeAddress>
        <ram:URIUniversalCommunication><ram:URIID schemeID="EM">{_e(k['email'])}</ram:URIID></ram:URIUniversalCommunication>
      </ram:BuyerTradeParty>
    </ram:ApplicableHeaderTradeAgreement>
    <ram:ApplicableHeaderTradeDelivery>
      <ram:ActualDeliverySupplyChainEvent><ram:OccurrenceDateTime><udt:DateTimeString format="102">{_datum(r['leistungsdatum'] or r['datum'])}</udt:DateTimeString></ram:OccurrenceDateTime></ram:ActualDeliverySupplyChainEvent>
    </ram:ApplicableHeaderTradeDelivery>
    <ram:ApplicableHeaderTradeSettlement>
      <ram:InvoiceCurrencyCode>EUR</ram:InvoiceCurrencyCode>
      <ram:SpecifiedTradeSettlementPaymentMeans>
        <ram:TypeCode>58</ram:TypeCode>
        <ram:PayeePartyCreditorFinancialAccount><ram:IBANID>{_e(re.sub(r'\s', '', e['iban']))}</ram:IBANID></ram:PayeePartyCreditorFinancialAccount>
      </ram:SpecifiedTradeSettlementPaymentMeans>
      <ram:ApplicableTradeTax>
        <ram:CalculatedAmount>{_betrag(ust)}</ram:CalculatedAmount>
        <ram:TypeCode>VAT</ram:TypeCode>
        {befreiung}
        <ram:BasisAmount>{_betrag(netto)}</ram:BasisAmount>
        <ram:CategoryCode>{kat}</ram:CategoryCode>
        <ram:RateApplicablePercent>{satz:g}</ram:RateApplicablePercent>
      </ram:ApplicableTradeTax>
      <ram:SpecifiedTradePaymentTerms><ram:Description>{_e(zahlungsbedingung)}</ram:Description>{faellig}</ram:SpecifiedTradePaymentTerms>
      <ram:SpecifiedTradeSettlementHeaderMonetarySummation>
        <ram:LineTotalAmount>{_betrag(netto)}</ram:LineTotalAmount>
        <ram:TaxBasisTotalAmount>{_betrag(netto)}</ram:TaxBasisTotalAmount>
        <ram:TaxTotalAmount currencyID="EUR">{_betrag(ust)}</ram:TaxTotalAmount>
        <ram:GrandTotalAmount>{_betrag(netto + ust)}</ram:GrandTotalAmount>
        <ram:DuePayableAmount>{_betrag(netto + ust)}</ram:DuePayableAmount>
      </ram:SpecifiedTradeSettlementHeaderMonetarySummation>
      {referenz}
    </ram:ApplicableHeaderTradeSettlement>
  </rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>
"""
    xml = re.sub(r"\n\s*\n", "\n", xml)
    name = f"{'Stornorechnung' if storno else 'Rechnung'}_{re.sub(r'[^A-Za-z0-9_-]', '-', nr)}.xml"
    return name, xml
