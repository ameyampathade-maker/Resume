"""
Render resume_pm_v2.html to a PDF using Playwright.
Run: python generate_pm_v2.py
"""
import asyncio
import os
import sys
from playwright.async_api import async_playwright

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))


async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page    = await browser.new_page()
        url = "file:///" + os.path.join(HERE, "resume_pm_v2.html").replace("\\", "/")
        out = os.path.join(HERE, "Ameya_Pathade_Resume_PM_v2.pdf")
        await page.goto(url)
        await page.wait_for_load_state("domcontentloaded")
        await page.pdf(
            path=out,
            format="A4",
            print_background=True,
            margin={"top": "12mm", "bottom": "12mm", "left": "11mm", "right": "11mm"},
        )
        await browser.close()
        print(f"PDF created: {out}")


if __name__ == "__main__":
    asyncio.run(main())
