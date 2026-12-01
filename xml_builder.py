"""Erzeugt das CII-XML (Profil EN 16931) der Rechnung. Reine Funktionen, ohne Excel/Windows."""
from __future__ import annotations

import datetime as dt
import re

from . import config


def esc(s) -> str:
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def betrag(x: float, n: int = 2) -> str:
    return f"{x:.{n}f}"


def _datum(d: dt.date) -> str:
    return f'<udt:DateTimeString format="102">{d.strftime("%Y%m%d")}</udt:DateTimeString>'


def empfaenger_zerlegen(empf: list[str]) -> tuple[str, str, str, str]:
    """Name, Straße, PLZ, Ort aus den Adresszeilen des Rechnungsblatts ableiten."""
    name = next((z for z in empf if z.lower().startswith("stadt ingolstadt")), empf[0] if empf else "Kunde")
    adr = next((z for z in empf if re.search(r"\d{5}\s+\w", z)), "")
    m = re.search(r"(.*?)(\d{5})\s+(.+)$", adr)
    strasse, plz, ort = (m.group(1).strip(" ,"), m.group(2), m.group(3).strip()) if m else ("", "", "Ingolstadt")
    if not strasse and len(empf) >= 2:
        strasse = empf[-2]
    return name, strasse, plz, ort


def xml_bauen(nr, datum: dt.date, kd_nr, empf, positionen, v=None, zeitraum=None, mwst_satz=None):
    """Liefert (xml_bytes, netto, steuer, brutto). zeitraum = (Start, Ende) oder None."""
    v = v or config.VERKAEUFER
    satz = config.MWST_SATZ if mwst_satz is None else mwst_satz
    name, strasse, plz, ort = empfaenger_zerlegen(empf)
    lines, netto = [], 0.0
    for i, p in enumerate(positionen, 1):
        ges = round(p["menge"] * p["preis"], 2)
        netto += ges
        lines.append(f"""
    <ram:IncludedSupplyChainTradeLineItem>
      <ram:AssociatedDocumentLineDocument><ram:LineID>{i}</ram:LineID></ram:AssociatedDocumentLineDocument>
      <ram:SpecifiedTradeProduct><ram:Name>{esc(p['text'])}</ram:Name></ram:SpecifiedTradeProduct>
      <ram:SpecifiedLineTradeAgreement><ram:NetPriceProductTradePrice><ram:ChargeAmount>{betrag(p['preis'], 4)}</ram:ChargeAmount></ram:NetPriceProductTradePrice></ram:SpecifiedLineTradeAgreement>
      <ram:SpecifiedLineTradeDelivery><ram:BilledQuantity unitCode="C62">{p['menge']:g}</ram:BilledQuantity></ram:SpecifiedLineTradeDelivery>
      <ram:SpecifiedLineTradeSettlement>
        <ram:ApplicableTradeTax><ram:TypeCode>VAT</ram:TypeCode><ram:CategoryCode>S</ram:CategoryCode><ram:RateApplicablePercent>{satz:.2f}</ram:RateApplicablePercent></ram:ApplicableTradeTax>
        <ram:SpecifiedTradeSettlementLineMonetarySummation><ram:LineTotalAmount>{betrag(ges)}</ram:LineTotalAmount></ram:SpecifiedTradeSettlementLineMonetarySummation>
      </ram:SpecifiedLineTradeSettlement>
    </ram:IncludedSupplyChainTradeLineItem>""")
    netto = round(netto, 2)
    steuer = round(netto * satz / 100, 2)
    brutto = round(netto + steuer, 2)
    periode = ""
    if zeitraum:
        periode = (f"\n      <ram:BillingSpecifiedPeriod><ram:StartDateTime>{_datum(zeitraum[0])}</ram:StartDateTime>"
                   f"<ram:EndDateTime>{_datum(zeitraum[1])}</ram:EndDateTime></ram:BillingSpecifiedPeriod>")
    xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
  xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
  xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
  <rsm:ExchangedDocumentContext>
    <ram:GuidelineSpecifiedDocumentContextParameter><ram:ID>urn:cen.eu:en16931:2017</ram:ID></ram:GuidelineSpecifiedDocumentContextParameter>
  </rsm:ExchangedDocumentContext>
  <rsm:ExchangedDocument>
    <ram:ID>{esc(nr)}</ram:ID><ram:TypeCode>380</ram:TypeCode>
    <ram:IssueDateTime>{_datum(datum)}</ram:IssueDateTime>
  </rsm:ExchangedDocument>
  <rsm:SupplyChainTradeTransaction>{''.join(lines)}
    <ram:ApplicableHeaderTradeAgreement>
      <ram:BuyerReference>{esc(kd_nr)}</ram:BuyerReference>
      <ram:SellerTradeParty>
        <ram:Name>{esc(v['name'])}</ram:Name>
        <ram:PostalTradeAddress><ram:PostcodeCode>{v['plz']}</ram:PostcodeCode><ram:LineOne>{esc(v['strasse'])}</ram:LineOne><ram:CityName>{v['ort']}</ram:CityName><ram:CountryID>{v['land']}</ram:CountryID></ram:PostalTradeAddress>
        <ram:SpecifiedTaxRegistration><ram:ID schemeID="VA">{v['ust_id']}</ram:ID></ram:SpecifiedTaxRegistration>
        <ram:SpecifiedTaxRegistration><ram:ID schemeID="FC">{v['steuernr']}</ram:ID></ram:SpecifiedTaxRegistration>
      </ram:SellerTradeParty>
      <ram:BuyerTradeParty>
        <ram:ID>{esc(kd_nr)}</ram:ID>
        <ram:Name>{esc(name)}</ram:Name>
        <ram:PostalTradeAddress><ram:PostcodeCode>{esc(plz)}</ram:PostcodeCode><ram:LineOne>{esc(strasse)}</ram:LineOne><ram:CityName>{esc(ort)}</ram:CityName><ram:CountryID>DE</ram:CountryID></ram:PostalTradeAddress>
      </ram:BuyerTradeParty>
    </ram:ApplicableHeaderTradeAgreement>
    <ram:ApplicableHeaderTradeDelivery/>
    <ram:ApplicableHeaderTradeSettlement>
      <ram:InvoiceCurrencyCode>EUR</ram:InvoiceCurrencyCode>
      <ram:SpecifiedTradeSettlementPaymentMeans>
        <ram:TypeCode>58</ram:TypeCode>
        <ram:PayeePartyCreditorFinancialAccount><ram:IBANID>{v['iban']}</ram:IBANID></ram:PayeePartyCreditorFinancialAccount>
        <ram:PayeeSpecifiedCreditorFinancialInstitution><ram:BICID>{v['bic']}</ram:BICID></ram:PayeeSpecifiedCreditorFinancialInstitution>
      </ram:SpecifiedTradeSettlementPaymentMeans>
      <ram:ApplicableTradeTax>
        <ram:CalculatedAmount>{betrag(steuer)}</ram:CalculatedAmount><ram:TypeCode>VAT</ram:TypeCode>
        <ram:BasisAmount>{betrag(netto)}</ram:BasisAmount><ram:CategoryCode>S</ram:CategoryCode>
        <ram:RateApplicablePercent>{satz:.2f}</ram:RateApplicablePercent>
      </ram:ApplicableTradeTax>{periode}
      <ram:SpecifiedTradePaymentTerms><ram:Description>{esc(config.ZAHLUNGSBEDINGUNG)}</ram:Description></ram:SpecifiedTradePaymentTerms>
      <ram:SpecifiedTradeSettlementHeaderMonetarySummation>
        <ram:LineTotalAmount>{betrag(netto)}</ram:LineTotalAmount>
        <ram:TaxBasisTotalAmount>{betrag(netto)}</ram:TaxBasisTotalAmount>
        <ram:TaxTotalAmount currencyID="EUR">{betrag(steuer)}</ram:TaxTotalAmount>
        <ram:GrandTotalAmount>{betrag(brutto)}</ram:GrandTotalAmount>
        <ram:DuePayableAmount>{betrag(brutto)}</ram:DuePayableAmount>
      </ram:SpecifiedTradeSettlementHeaderMonetarySummation>
    </ram:ApplicableHeaderTradeSettlement>
  </rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>"""
    return xml.encode("utf-8"), netto, steuer, brutto
