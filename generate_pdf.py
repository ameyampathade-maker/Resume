"""
Render resume HTMLs to PDFs using Playwright (no extra deps).
Run: python generate_pdf.py
"""
import asyncio
import os
import sys
from playwright.async_api import async_playwright

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))


async def render(page, html_file: str, pdf_file: str):
    url = "file:///" + os.path.join(HERE, html_file).replace("\\", "/")
    pdf_path = os.path.join(HERE, pdf_file)
    await page.goto(url)
    await page.wait_for_load_state("domcontentloaded")
    await page.pdf(
        path=pdf_path,
        format="A4",
        print_background=True,
        margin={"top": "12mm", "bottom": "12mm", "left": "11mm", "right": "11mm"},
    )
    print(f"PDF created: {pdf_path}")


async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page    = await browser.new_page()
        await render(page, "resume.html",       "Ameya_Pathade_Senior_PM_Resume.pdf")
        await render(page, "resume_1page.html", "Ameya_Pathade_Resume_1Page.pdf")
        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())
