from lxml import etree

from ooxml import ParagraphText, qn

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def paragraph(xml_runs: str):
    return etree.fromstring(f'<w:p xmlns:w="{W}">{xml_runs}</w:p>'.encode("utf-8"))


def test_text_concatenates_runs_and_special_elements():
    p = paragraph('<w:r><w:t>Now</w:t></w:r><w:r><w:t xml:space="preserve">ak Ma</w:t></w:r>'
                  '<w:r><w:t>rek</w:t><w:tab/><w:t>0:03</w:t></w:r>')
    assert ParagraphText(p).text == "Nowak Marek\t0:03"


def test_replacement_across_runs_keeps_formatting_of_first_run():
    p = paragraph('<w:r><w:rPr><w:b/></w:rPr><w:t>Now</w:t></w:r>'
                  '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">ak Ma</w:t></w:r>'
                  '<w:r><w:rPr><w:b/></w:rPr><w:t>rek</w:t></w:r>'
                  '<w:r><w:t xml:space="preserve">   0:03</w:t></w:r>')
    model = ParagraphText(p)
    model.apply([(0, len("Nowak Marek"), "Marek")])
    assert ParagraphText(p).text == "Marek   0:03"
    first_run = p.find(qn("w:r"))
    assert first_run.find(qn("w:rPr")).find(qn("w:b")) is not None
    assert first_run.find(qn("w:t")).text == "Marek"


def test_multiple_replacements_in_one_paragraph():
    p = paragraph('<w:r><w:t xml:space="preserve">Anna Kowalska i Marek Nowak oraz Kowalska</w:t></w:r>')
    model = ParagraphText(p)
    text = model.text
    reps = []
    for old, new in (("Anna Kowalska", "Anna"), ("Marek Nowak", "Marek")):
        start = text.index(old)
        reps.append((start, start + len(old), new))
    start = text.rindex("Kowalska")
    reps.append((start, start + len("Kowalska"), "Anna"))
    model.apply(reps)
    assert ParagraphText(p).text == "Anna i Marek oraz Anna"


def test_preserve_space_set_when_needed():
    p = paragraph('<w:r><w:t>Nowak</w:t></w:r><w:r><w:t>Marek</w:t></w:r>')
    model = ParagraphText(p)
    model.apply([(0, 5, "Marek ")])
    t = p.find(".//" + qn("w:t"))
    assert t.get("{http://www.w3.org/XML/1998/namespace}space") == "preserve"
