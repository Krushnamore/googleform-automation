from playwright.sync_api import sync_playwright

URL = "https://corporate.rasiseeds.com/corporate/FarmerRegisteration/farmer_register.php?Eventcode=RS7698-1911268"

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    page = browser.new_page()

    page.goto(URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(5000)

    print("\n================ FORM FIELDS ================\n")

    elements = page.locator("input, select, textarea")
    count = elements.count()

    print(f"Total fields: {count}\n")

    for i in range(count):
        el = elements.nth(i)

        print(f"========== FIELD {i + 1} ==========")
        print("TAG        :", el.evaluate("(e) => e.tagName"))
        print("TYPE       :", el.get_attribute("type"))
        print("ID         :", el.get_attribute("id"))
        print("NAME       :", el.get_attribute("name"))
        print("VALUE      :", el.get_attribute("value"))
        print("PLACEHOLDER :", el.get_attribute("placeholder"))
        print("ARIA-LABEL :", el.get_attribute("aria-label"))
        print("CLASS      :", el.get_attribute("class"))

        try:
            print("VISIBLE    :", el.is_visible())
        except:
            print("VISIBLE    : ERROR")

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
