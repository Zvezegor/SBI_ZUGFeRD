import datetime as dt
import xml.etree.ElementTree as ET

import pytest

from rechnung_zugferd.xml_builder import empfaenger_zerlegen, xml_bauen

NS = {
    "rsm": "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100",
    "ram": "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100",
    "udt": "urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100",
}
EMPF = ["Stadt Ingolstadt", "Amt Beispiel", "Rathausplatz 4", "85049 Ingolstadt"]
POS = [dict(menge=2, preis=100.5, text="Beförderung A & B", excel_gesamt=201.0),
       dict(menge=1, preis=50.0, text="Pauschale", excel_gesamt=50.0)]
V = dict(name="Test GmbH", strasse="Teststr. 1", plz="85057", ort="Ingolstadt", land="DE",
         ust_id="DE123456789", steuernr="1/2/3", iban="DE00123456780000000000", bic="TESTDEM1XXX")


def bauen(**kw):
    return xml_bauen("12-270001", dt.date(2026, 11, 24), "1400628", EMPF, POS, v=V, **kw)


def test_summen_mit_7_prozent():
    _, netto, steuer, brutto = bauen()
    assert (netto, steuer, brutto) == (251.0, 17.57, 268.57)


def test_wohlgeformt_und_sonderzeichen_maskiert():
    xml, *_ = bauen()
    root = ET.fromstring(xml)
    namen = [e.text for e in root.iterfind(".//ram:SpecifiedTradeProduct/ram:Name", NS)]
    assert namen == ["Beförderung A & B", "Pauschale"]


def test_kopfdaten():
    xml, *_ = bauen()
    root = ET.fromstring(xml)
    assert root.find(".//rsm:ExchangedDocument/ram:ID", NS).text == "12-270001"
    assert root.find(".//ram:IssueDateTime/udt:DateTimeString", NS).text == "20261124"
    assert root.find(".//ram:GrandTotalAmount", NS).text == "268.57"


def test_leistungszeitraum_wird_ausgegeben():
    xml, *_ = bauen(zeitraum=(dt.date(2026, 10, 1), dt.date(2026, 10, 31)))
    root = ET.fromstring(xml)
    p = root.find(".//ram:BillingSpecifiedPeriod", NS)
    assert p.find("ram:StartDateTime/udt:DateTimeString", NS).text == "20261001"
    assert p.find("ram:EndDateTime/udt:DateTimeString", NS).text == "20261031"


def test_ohne_zeitraum_kein_element():
    xml, *_ = bauen()
    assert b"BillingSpecifiedPeriod" not in xml


def test_empfaenger_zerlegen():
    assert empfaenger_zerlegen(EMPF) == ("Stadt Ingolstadt", "Rathausplatz 4", "85049", "Ingolstadt")


def test_xsd_gueltig():
    facturx = pytest.importorskip("facturx")
    xml, *_ = bauen(zeitraum=(dt.date(2026, 10, 1), dt.date(2026, 10, 31)))
    facturx.xml_check_xsd(xml, flavor="factur-x", level="en16931")  # wirft Exception bei Fehlern
