import re
from pathlib import Path

from playwright.sync_api import sync_playwright


ROOT = Path(__file__).resolve().parent.parent


def render_portal():
    source = (ROOT / "Index.html").read_text(encoding="utf-8")

    def replace_tag(match):
        expression = match.group(1).strip()
        include = re.fullmatch(r"include\('([^']+)'\);?", expression)
        if include:
            return (ROOT / (include.group(1) + ".html")).read_text(encoding="utf-8")
        return ""

    return re.sub(r"<\?!=\s*(.*?)\s*\?>", replace_tag, source, flags=re.DOTALL)


html = render_portal()
assert "function flightCrewResolve(" in html
assert "<?!= include(" not in html
mock = """
<script>
window.google = {script: {run: new Proxy({}, {get: () => () => window.google.script.run})}};
window.M = {toast: () => {}, FormSelect: {init: () => {}},
  Modal: {init: () => ({})}, updateTextFields: () => {}};
</script>
"""
html = html.replace("<head>", "<head>" + mock, 1)

with sync_playwright() as playwright:
    browser = playwright.chromium.launch(
        executable_path=r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        headless=True,
    )
    page = browser.new_page()
    page.route("**/*", lambda route: route.abort())
    page.set_content(html, wait_until="domcontentloaded")
    assert page.evaluate("""() => ['flightCrewResolve', 'flightCrewIsName',
        'flightCrewPassengers', 'flightCrewPOB', 'calculateTotals']
        .every(name => typeof window[name] === 'function')""")
    page.evaluate("""() => {
      document.getElementById('view-home').classList.remove('view-active');
      document.getElementById('view-dispatch').classList.add('view-active');
      appData = {
        aircraft: [{reg:'TEST-1', mtow:1500, emptyWeight:800, burn:40, rate:100, maxFuel:200}],
        pilots: [{name:'Pilot', weight:80}, {name:'Copilot', weight:75},
                 {name:'Student', weight:60, personType:'STUDENT'}],
        airports: [{icao:'AAAA'}, {icao:'BBBB'}], fuelCaches: []
      };
      for (const [id, values] of Object.entries({
        aircraft:['TEST-1'], pilot:['Pilot'], copilot:['Copilot','Student']
      })) {
        const select = document.getElementById(id);
        for (const value of values) select.add(new Option(value, value));
      }
      document.getElementById('pilot').value = 'Pilot';
      document.getElementById('fDate').value = '2026-12-31';
      document.getElementById('seatsOnboard').value = '6';
      missionLegs = [{from:'AAAA', to:'BBBB', time:1, dist:100, fuel:40,
        payload:65, pax:[{name:'Passenger', weight:65}]}];
    }""")
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    for copilot, expected_weight, expected_count in [
        ("", 80, 2),
        ("Copilot", 155, 3),
        ("Student", 140, 3),
    ]:
        page.locator("#copilot").select_option(copilot)
        page.locator("#aircraft").select_option("TEST-1")
        result = page.evaluate("""() => ({
          crew: missionLegs[0].crew,
          payload: missionLegs[0].availPayload,
          fuel: missionLegs[0].takeoffFuel,
          pob: flightCrewPOB({pilot:'Pilot', copilot:document.getElementById('copilot').value},
            missionLegs[0]),
          dashTime: document.getElementById('dashTime').innerText
        })""")
        assert result["crew"]["pic"] == "Pilot"
        assert result["crew"]["copilot"] == copilot
        assert sum(person["plannedWeight"] for person in result["crew"]["members"]) == expected_weight
        assert result["pob"] == expected_count
        assert abs(result["payload"] - (1500 - 800 - expected_weight - 80 * 0.72)) < 0.001
        assert result["fuel"] == 80
        assert result["dashTime"] == "1.0 hr"
        if copilot == "Student":
            assert result["crew"]["members"][1]["student"] is True
        assert not errors, errors
    browser.close()

print("Assembled portal browser regression passed for solo, two-pilot, and student crews.")
