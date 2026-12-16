from playwright.sync_api import sync_playwright

URL = "https://corporate.rasiseeds.com/corporate/FarmerRegisteration/farmer_register.php?Eventcode=RS7698-1911307&nocache=1797323132065"

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    context = browser.new_context(
        geolocation={"latitude": 20.67339, "longitude": 77.06176},
        permissions=["geolocation"],
    )
    page = context.new_page()

    page.goto(URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(6000)  # allow nocache reload & geolocation lookup

    print("\n================ FORM FIELDS & BUTTONS ================\n")

    elements = page.locator("input, select, textarea, button")
    count = elements.count()

    print(f"Total elements: {count}\n")

    for i in range(count):
        el = elements.nth(i)

        print(f"========== ELEMENT {i + 1} ==========")
        print("TAG         :", el.evaluate("(e) => e.tagName"))
        print("TYPE        :", el.get_attribute("type"))
        print("ID          :", el.get_attribute("id"))
        print("NAME        :", el.get_attribute("name"))
        print("VALUE       :", el.input_value() if el.evaluate("(e) => ['INPUT','SELECT','TEXTAREA'].includes(e.tagName)") else el.inner_text().strip())
        print("READONLY    :", el.get_attribute("readonly"))
        print("DISABLED    :", el.get_attribute("disabled"))
        print("PLACEHOLDER :", el.get_attribute("placeholder"))
        print("CLASS       :", el.get_attribute("class"))

        try:
            print("VISIBLE     :", el.is_visible())
        except Exception:
            print("VISIBLE     : ERROR")

        print()

    print("\n================ SELECT OPTIONS ================\n")

    selects = page.locator("select")

    for i in range(selects.count()):
        sel = selects.nth(i)

        print(f"========== SELECT {i + 1} ==========")
        print("ID   :", sel.get_attribute("id"))
        print("NAME :", sel.get_attribute("name"))

        options = sel.locator("option")

        for j in range(options.count()):
            opt = options.nth(j)

            print(
                f"  OPTION {j + 1}: "
                f"text={opt.inner_text()!r}, "
                f"value={opt.get_attribute('value')!r}"
            )

        print()

    print("\n================ DONE ================\n")

    input("Press ENTER to close browser...")

    browser.close()