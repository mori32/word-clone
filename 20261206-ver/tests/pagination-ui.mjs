export async function pageCount(page) {
  return Number(await page.locator("#pages").getAttribute("data-page-count"));
}

export async function scrollToPage(page, number) {
  await page.evaluate((target) => {
    const container = document.querySelector("#pages");
    const first = container.querySelector(".printed-page");
    const pitch = first.getBoundingClientRect().height + 16;
    const start = container.getBoundingClientRect().top + scrollY;
    window.scrollTo(0, start + (target - 1) * pitch);
  }, number);
  const locator = page.locator(`.printed-page[data-page-number="${number}"]`);
  await locator.waitFor();
  return locator;
}
