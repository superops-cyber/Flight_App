from pathlib import Path
from playwright.sync_api import sync_playwright


ROOT = Path(__file__).resolve().parent.parent
source = (ROOT / "View_Tools.html").read_text(encoding="utf-8")
start = source.index("  function toolsAirportCoordinates_(")
end = source.index("  function toolsClearDbAddForm()", start)
script = source[start:end]

with sync_playwright() as playwright:
    browser = playwright.chromium.launch(
        executable_path=r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        headless=True,
    )
    page = browser.new_page(viewport={"width": 768, "height": 1024})
    page.set_content("""
        <div id="tools-dbadd-sub"></div><div id="tools-dbadd-airport-geo-row"></div>
        <div id="tools-dbadd-fields"></div><div id="tools-dbadd-preview-map"></div>
        <div id="tools-dbadd-preview-coords"></div><button id="tools-dbadd-save">SALVAR</button>
    """)
    page.evaluate("""() => {
        window.messages = [];
        window.toolsToast_ = (message) => messages.push(message);
        window.google = {script: {run: {
          withSuccessHandler(fn) { this.success = fn; return this; },
          withFailureHandler(fn) { this.failure = fn; return this; },
          registerDispatchAirport(payload) {
            window.savedPayload = payload;
            if (payload.infrastructure === 'LAND' && payload.runways.some(r => !r.surface)) {
              this.success({success:false, error:'Tipo de superfície inválido.'});
            } else {
              this.success({success:true, rowsCreated:4});
            }
          },
          getDropdownData() { this.success({airports:[]}); }
        }}};
    }""")
    page.add_script_tag(content=script)
    page.evaluate("toolsRenderAirportRegistration_()")
    page.locator("#tools-airport-code").fill("SBXX")
    page.locator("#tools-airport-name").fill("Localidade")
    page.locator("#tools-airport-coordinates").fill("3°30'00\"S, 60°15'00\"O")
    assert "-3.500000, -60.250000" in page.locator("#tools-airport-coordinates-preview").inner_text()
    page.locator("#tools-airport-infrastructure").select_option("LAND")
    page.locator("#tools-airport-elevation").fill("120")
    group = page.locator(".tools-airport-runway").first
    assert group.locator('[data-airport="surface"]').input_value() == ""
    assert group.locator('[data-airport="surface"] option').count() == 9
    group.locator('[data-airport="designations"]').fill("9, 27")
    group.locator('[data-airport="surface"]').select_option("Firm Turf")
    group.locator('[data-airport="length"]').fill("900")
    group.locator('[data-airport="width"]').fill("25")
    page.get_by_role("button", name="Adicionar outra pista").click()
    second = page.locator(".tools-airport-runway").nth(1)
    second.locator('[data-airport="designations"]').fill("09L, 27R")
    second.locator('[data-airport="surface"]').select_option("Rough")
    second.locator('[data-airport="length"]').fill("700")
    second.locator('[data-airport="width"]').fill("20")
    page.evaluate("toolsSaveAirportRegistration_()")
    saved = page.evaluate("savedPayload")
    assert saved["latitude"] == -3.5 and saved["longitude"] == -60.25
    assert [r["surface"] for r in saved["runways"]] == ["Firm Turf", "Rough"]
    assert "cadastrado" in page.evaluate("messages[0]")
    page.locator("#tools-airport-infrastructure").select_option("WATER")
    assert not page.locator(".tools-airport-surface").first.is_visible()
    page.locator("#tools-airport-infrastructure").select_option("LAND")
    assert page.locator(".tools-airport-surface").first.is_visible()
    page.locator("#tools-airport-coordinates").fill("-3.5, -60.25")
    page.evaluate("toolsSaveAirportRegistration_()")
    assert "superfície inválido" in page.evaluate("messages[messages.length - 1]")
    assert page.locator(".tools-airport-runway").first.locator('[data-airport="surface"]').input_value() == ""
    page.locator("#tools-airport-coordinates").fill("91, 0")
    assert "fora do intervalo" in page.locator("#tools-airport-coordinates-preview").inner_text()
    browser.close()

print("Airport registration browser test passed (local mocked backend).")
