"""Проверка автономной программы на вымышленных записях."""
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from playwright.sync_api import sync_playwright

root = Path(__file__).resolve().parents[1]
with sync_playwright() as pw, TemporaryDirectory() as tmp:
    browser = pw.chromium.launch(executable_path=os.getenv("CHROMIUM"))
    page = browser.new_page(accept_downloads=True)
    page.set_default_timeout(12000)
    page.on("dialog", lambda d: d.accept())
    page.set_content((root / "Sverka-1.3.1.html").read_text(encoding="utf-8"))
    page.click("#tabIn")
    data = page.evaluate("""() => {
        const book = XLSX.utils.book_new()
        const sheet = XLSX.utils.aoa_to_sheet([
          ['№', 'Код', 'Название', 'Автор', 'Издательство', 'Страниц',
           'Жанр', 'Год', 'ФИО осуждённого', 'Дата получения'],
          [1, '', 'Первая книга'], [3, '', 'Третья книга']])
        XLSX.utils.book_append_sheet(book, sheet, 'КНИГИ')
        return Array.from(new Uint8Array(XLSX.write(book,{type:'array',bookType:'xlsx'})))
    }""")
    page.set_input_files("#library", dict(name="demo.xlsx", mimeType="application/octet-stream", buffer=bytes(data)))
    page.wait_for_selector("#choice")
    page.set_input_files("#list", dict(name="demo.csv", mimeType="text/csv",
                         buffer="№;Материал\n901;Книга «Учебный пример для проверки»".encode()))
    page.fill("#inReg", "1")
    page.fill("#inTitle", "Тетрадь наблюдений")
    page.click("#addEntry")
    assert "занят" in page.inner_text("#entryError")
    page.select_option("#gapNum", "2")
    page.fill("#inRecipient", "Тестовый получатель")
    page.click("#addEntry")
    for title in ["Учебный пример для проверки", "Атлас растений"]:
        page.fill("#inTitle", title)
        page.click("#addEntry")
    page.click("#checkBatch")
    page.wait_for_selector("#pending details")
    assert "901" in page.inner_text("#pending")
    assert page.inner_text("#registerBatch").endswith("(2)")
    with page.expect_download() as download:
        page.click("#registerBatch")
    path = Path(tmp) / "updated.xlsx"
    download.value.save_as(path)
    assert "2, 4" in page.inner_text("#addedSummary")
    with ZipFile(path) as book:
        xml = book.read("xl/worksheets/sheet1.xml").decode()
        assert "Атлас растений" in xml and "Учебный пример" not in xml
    page.click("#newLabels")
    assert page.input_value("#numbers") == "2, 4"
    assert not page.is_checked("#optrecipient")
    page.check("#optrecipient")
    page.click("#preview")
    assert "Тестовый получатель" in page.inner_text("#paper")
    for button, ext in [("word", "docx"), ("pdf", "pdf")]:
        with page.expect_download() as download:
            page.click("#" + button)
        path = Path(tmp) / ("labels." + ext)
        download.value.save_as(path)
        if ext == "docx":
            with ZipFile(path) as doc:
                xml = doc.read("word/document.xml").decode()
                assert "Тестовый получатель" in xml and "ФИО:" not in xml
        else:
            assert path.read_bytes().startswith(b"%PDF")
    browser.close()
    print("OK")
