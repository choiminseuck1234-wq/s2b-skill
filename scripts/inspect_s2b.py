"""(구현용 보조 도구) S2B 페이지의 셀렉터를 확정하기 위한 DOM 덤프 스크립트.

실제 계정으로 로그인한 뒤 상품 상세/검색/장바구니 페이지의 input·button·a 요소를
나열해 셀렉터를 고르는 데 사용한다. 운영용이 아니라 개발 중 1회성 도구.

사용 예:
  python inspect_s2b.py --url https://www.s2b.kr/  --dump login
  python inspect_s2b.py --url "<상품상세 URL>"      --dump detail  --pause
"""
import argparse
import io
import sys
import time

from playwright.sync_api import sync_playwright

setattr(sys, "stdout", io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8"))

DUMP_JS = r"""
() => {
  const pick = (el) => ({
    tag: el.tagName.toLowerCase(),
    type: el.getAttribute('type') || '',
    id: el.id || '',
    name: el.getAttribute('name') || '',
    cls: (el.getAttribute('class') || '').slice(0, 60),
    ph: el.getAttribute('placeholder') || '',
    val: (el.value || '').slice(0, 30),
    txt: (el.innerText || el.value || '').replace(/\s+/g, ' ').trim().slice(0, 40),
    href: (el.getAttribute('href') || '').slice(0, 60),
  });
  const out = {inputs: [], buttons: [], links: [], frames: []};
  document.querySelectorAll('input,textarea,select').forEach(e => out.inputs.push(pick(e)));
  document.querySelectorAll('button,[role=button],input[type=button],input[type=submit],a.btn,span.btn')
    .forEach(e => out.buttons.push(pick(e)));
  document.querySelectorAll('a').forEach(e => { if ((e.innerText||'').trim()) out.links.push(pick(e)); });
  document.querySelectorAll('iframe,frame').forEach(e => out.frames.push({src: e.getAttribute('src')||'', name: e.getAttribute('name')||'', id: e.id||''}));
  return out;
}
"""


def show(title, items, limit=60):
    print(f"\n=== {title} ({len(items)}) ===")
    for it in items[:limit]:
        print("  " + " | ".join(f"{k}={v}" for k, v in it.items() if v))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", default="https://www.s2b.kr/")
    ap.add_argument("--dump", default="page", help="덤프 라벨(login/detail/search/cart 등)")
    ap.add_argument("--pause", action="store_true", help="덤프 전 수동 조작 대기(Enter)")
    ap.add_argument("--state", default=None, help="storage_state json 경로(로그인 세션 재사용)")
    ap.add_argument("--save-html", default=None, help="전체 HTML 저장 경로")
    a = ap.parse_args()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        ctx = browser.new_context(storage_state=a.state) if a.state else browser.new_context()
        page = ctx.new_page()
        page.goto(a.url, wait_until="domcontentloaded")
        print(f"[열림] {page.url}  title={page.title()!r}")

        if a.pause:
            try:
                input(">> 페이지를 원하는 상태로 만든 뒤 Enter (로그인/검색/상세 진입 등)...")
            except EOFError:
                time.sleep(20)

        print(f"\n현재 URL: {page.url}")
        for fr in page.frames:
            try:
                data = fr.evaluate(DUMP_JS)
            except Exception:
                continue
            tag = "(main)" if fr == page.main_frame else f"(frame:{fr.name or fr.url[:40]})"
            print(f"\n########## FRAME {tag} ##########")
            show("INPUTS", data["inputs"])
            show("BUTTONS", data["buttons"])
            show("LINKS", data["links"], limit=40)
            if data["frames"]:
                show("CHILD FRAMES", data["frames"])

        if a.save_html:
            with open(a.save_html, "w", encoding="utf-8") as f:
                f.write(page.content())
            print(f"\n[저장] HTML → {a.save_html}")

        try:
            input("\n>> 확인 끝났으면 Enter 로 브라우저 종료...")
        except EOFError:
            time.sleep(5)
        browser.close()


if __name__ == "__main__":
    main()
