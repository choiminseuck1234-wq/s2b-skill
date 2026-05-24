"""S2B(학교장터, s2b.kr) 자동 장바구니 담기.

구글시트(공유링크) 또는 로컬 xlsx/csv 의 상품 목록을 읽어,
자동 로그인 후 행마다 상품을 찾아 장바구니에 담는다.

  - 물품번호가 있으면 번호로 상세페이지 진입, 없으면 상품명으로 검색 후 첫 결과.
  - 수량은 시트 수량열 > --qty > (둘 다 없으면) 실행 전 CLI 질문 순으로 결정.
  - 자격증명은 keyring(Windows 자격증명 관리자)에 저장해 자동 로그인.

사용 예:
  python s2b_cart.py --sheet "<구글시트 링크 또는 파일경로>" --dry-run
  python s2b_cart.py --sheet products.xlsx --id myid --pw mypw --save-login
  python s2b_cart.py --sheet products.xlsx           # 저장된 자격증명으로 자동 로그인
"""
import argparse
import getpass
import io
import os
import re
import sys
import time

import keyring

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from sheet_loader import load_rows, setup_utf8_stdout  # noqa: E402

# ───────────────────────────────────────────────────────────────────────────
#  셀렉터 / URL 상수  ── 실제 사이트 확인 후 이 블록만 고치면 된다.
#  (텍스트·역할 기반 우선, 안 잡히면 CSS/이름 기반 fallback)
# ───────────────────────────────────────────────────────────────────────────
BASE_URL = "https://www.s2b.kr/S2BNCustomer/S2B/"   # 교육기관 구매자 포털 (게이트 뒤)
LOGIN_URL = "https://www.s2b.kr/S2BNCustomer/Login.do"

# 로그인 유형별 (폼 name, retrieveLogin2 두번째 인자). 사용자 기본값: 개인(personal).
LOGIN_FORMS = {
    "personal": ("personal_loginForm", 2),
    "school": ("school_loginForm", 1),
    "vendor": ("vendor_loginForm", 3),
}

# 물품 검색엔진 페이지 (로그인 필요)
SEARCH_URL = ("https://www.s2b.kr/S2BNCustomer/S2B/scrweb/remu/rema/searchengine/"
              "s2bCustomerSearch.jsp?setLocal=all&actionType=ONLY_CATEGORY")
# 장바구니(견적서 접수 목록) 페이지
CART_URL = "https://www.s2b.kr/S2BNCustomer/remc100.do?forwardName=estimateList"

SEL = {
    # 로그인: 폼 내부의 uid/pwd (폼 name으로 scope)
    "id_input_in_form": "input[name='uid']",
    "pw_input_in_form": "input[name='pwd']",
    "logged_in_text": ["로그아웃", "마이데스크"],
    # 물품 검색 (검색엔진 페이지)
    "search_input": "#searchQuery",
    # 검색결과/상세 진입: 상품 링크의 onclick = goViewPage('<물품번호>')
    # 상세페이지(rema100.do)
    "qty_input": "#qnt",
    # 장바구니 담기 = fnSave() (확인창 "물품견적서를 접수하시겠습니까?" → 수락)
}

KEYRING_SERVICE = "s2b-cart"
STATE_DIR = os.path.join(os.path.expanduser("~"), ".s2b")
STATE_PATH = os.path.join(STATE_DIR, "storage_state.json")


# ── 자격증명 ────────────────────────────────────────────────────────────────
def get_credentials(arg_id, arg_pw, save):
    sid = arg_id or keyring.get_password(KEYRING_SERVICE, "__id__")
    spw = arg_pw
    if sid and not spw:
        spw = keyring.get_password(KEYRING_SERVICE, sid)
    if not sid:
        sid = input("S2B 아이디: ").strip()
    if not spw:
        spw = getpass.getpass("S2B 비밀번호: ")
    if save:
        keyring.set_password(KEYRING_SERVICE, "__id__", sid)
        keyring.set_password(KEYRING_SERVICE, sid, spw)
        print(f"[저장] 자격증명을 Windows 자격증명 관리자에 저장했습니다 (id={sid}).")
    return sid, spw


# ── Playwright 헬퍼 ──────────────────────────────────────────────────────────
def first_visible(page, selectors, timeout=4000):
    """후보 CSS 셀렉터 중 먼저 보이는 로케이터 반환(없으면 None)."""
    deadline = time.time() + timeout / 1000
    while time.time() < deadline:
        for css in selectors:
            try:
                loc = page.locator(css).first
                if loc.count() > 0 and loc.is_visible():
                    return loc
            except Exception:
                continue
        page.wait_for_timeout(150)
    return None


def click_by_text(page, texts, timeout=4000):
    """role=button/링크/일반요소에서 텍스트로 클릭 시도."""
    for t in texts:
        for getter in (
            lambda t=t: page.get_by_role("button", name=t, exact=False),
            lambda t=t: page.get_by_role("link", name=t, exact=False),
            lambda t=t: page.locator(f"input[value*='{t}']"),
            lambda t=t: page.get_by_text(t, exact=False),
        ):
            try:
                loc = getter().first
                if loc.count() > 0 and loc.is_visible():
                    loc.click(timeout=timeout)
                    return True
            except Exception:
                continue
    return False


def page_has_text(page, texts):
    body = ""
    try:
        body = page.inner_text("body", timeout=2000)
    except Exception:
        pass
    return any(t in body for t in texts)


def login(page, sid, spw, login_type="personal"):
    # 이미 로그인된 세션이면 포털로 이동해 확인
    page.goto(BASE_URL, wait_until="domcontentloaded")
    page.wait_for_timeout(500)
    if page_has_text(page, ["로그아웃", "마이데스크"]) and not page_has_text(page, ["로그인"]):
        print("[로그인] 기존 세션 유효 — 자동 로그인됨.")
        return True

    form_name, login_idx = LOGIN_FORMS[login_type]
    page.goto(LOGIN_URL, wait_until="networkidle")
    page.wait_for_timeout(600)
    id_box = page.locator(f"form[name='{form_name}'] {SEL['id_input_in_form']}").first
    pw_box = page.locator(f"form[name='{form_name}'] {SEL['pw_input_in_form']}").first
    if id_box.count() == 0 or pw_box.count() == 0:
        raise RuntimeError(f"로그인 입력란을 찾지 못했습니다 (form={form_name}).")
    # 이미지 기반 입력란이라 fill 가시성 체크를 피해 JS로 값 주입
    page.eval_on_selector(f"form[name='{form_name}'] {SEL['id_input_in_form']}",
                          "(e,v)=>{e.value=v;}", sid)
    page.eval_on_selector(f"form[name='{form_name}'] {SEL['pw_input_in_form']}",
                          "(e,v)=>{e.value=v;}", spw)
    # S2B는 retrieveLogin2(폼명, 유형번호)로 제출
    try:
        page.evaluate(f"retrieveLogin2('{form_name}', {login_idx})")
    except Exception:
        pw_box.press("Enter")
    page.wait_for_timeout(2000)
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    # 로그인 직후 '비밀번호 주기적 변경 안내'(pwd_changeinfo) 등 인터스티셜로 갈 수 있으니
    # 포털로 이동해 로그인 상태를 확인한다.
    page.goto(BASE_URL, wait_until="networkidle")
    page.wait_for_timeout(800)
    ok = page_has_text(page, SEL["logged_in_text"]) and not page_has_text(page, ["비밀번호를 입력"])
    print("[로그인]", "성공" if ok else "실패(자격증명/추가 인증 확인 필요)")
    return ok


def do_search(page, query):
    """검색엔진 페이지에서 query(물품번호 또는 상품명)로 검색.
    검색 결과 건수를 반환한다(파싱 실패 시 None)."""
    page.goto(SEARCH_URL, wait_until="networkidle")
    page.wait_for_timeout(800)
    box = page.locator(SEL["search_input"]).first
    if box.count() == 0:
        raise RuntimeError("검색창(#searchQuery)을 찾지 못했습니다.")
    box.fill(str(query))
    box.press("Enter")
    page.wait_for_timeout(2500)
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    # "검색결과는 총N건 입니다." 파싱
    try:
        body = page.inner_text("body", timeout=3000)
    except Exception:
        return None
    m = re.search(r"검색결과[는은]?\s*총\s*([\d,]+)\s*건", body)
    return int(m.group(1).replace(",", "")) if m else None


def first_result_no(page):
    """검색결과 첫 상품의 물품번호 추출 (goViewPage('<번호>') 에서)."""
    try:
        nos = page.eval_on_selector_all(
            "a[href*='goViewPage']",
            r"els=>els.map(e=>{const m=(e.getAttribute('href')||'')"
            r".match(/goViewPage\('?(\d+)'?\)/);return m?m[1]:null;}).filter(Boolean)")
        return nos[0] if nos else None
    except Exception:
        return None


def open_detail(page, no):
    """goViewPage(no) 호출 → 상세페이지(rema100.do) 진입."""
    try:
        page.evaluate(f"goViewPage('{no}')")
    except Exception:
        return False
    page.wait_for_timeout(2500)
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    return "rema100" in page.url


def add_to_cart(page, qty, dialog_log):
    """상세페이지에서 수량 설정 후 장바구니(견적함)에 1건 담기.

    fnSave()는 'cartopen' 팝업창으로 폼을 제출해 담는다. 제출 완료 전 다음 상품으로
    넘어가면 누락(0건)이나 경쟁상태가 생기므로, expect_popup 으로 팝업이 열려 로딩
    (=서버 담기 처리)을 마칠 때까지 기다린 뒤 닫아 **행당 정확히 1건**만 담는다.
    팝업 본문에 '접수되었습니다'가 있을 때만 성공으로 인정한다(거짓 성공 방지).
    확인창('물품견적서를 접수하시겠습니까?')·알럿은 컨텍스트 dialog 핸들러가 수락한다.
    """
    qbox = page.locator(SEL["qty_input"]).first
    if qbox.count() == 0:
        return False, "수량 입력란(#qnt) 없음 — 상세페이지 아님"

    try:
        page.fill(SEL["qty_input"], str(qty or 1))
    except Exception:
        pass

    dialog_log.clear()
    popup = None
    try:
        # fnSave()는 'cartopen' 팝업으로 폼을 제출한다. 팝업이 열려 로딩(=서버 담기 처리)
        # 을 마칠 때까지 기다린 뒤에야 다음 상품으로 넘어가, 누락/중복 경쟁을 없앤다.
        with page.expect_popup(timeout=12000) as popup_info:
            page.evaluate("fnSave()")
        popup = popup_info.value
        try:
            popup.wait_for_load_state("networkidle", timeout=12000)
        except Exception:
            pass
        body = ""
        try:
            body = popup.inner_text("body", timeout=4000)
        except Exception:
            pass
        if "접수되었습니다" in body:
            return True, "장바구니 담기 완료"
        if "실패" in body:
            return False, f"담기 실패(사이트 응답: {body.strip()[:50]})"
        # 성공 문구가 없으면 성공으로 단정하지 않는다(거짓 성공 방지)
        return False, f"담기 미확인(응답: {body.strip()[:50] or '빈 응답'})"
    except Exception:
        # 팝업이 안 뜸 → 수량/배송불가/권한 알럿으로 fnSave가 중단된 경우
        reason = dialog_log[-1] if dialog_log else "장바구니 팝업이 열리지 않음"
        return False, f"담기 실패: {reason}"
    finally:
        if popup:
            try:
                popup.close()
            except Exception:
                pass


def process_row(page, row, default_qty, dialog_log, allow_name_search=False):
    """returns (status, msg) — status: True=성공, False=실패, None=건너뜀"""
    qty = row["qty"] or default_qty or 1
    label = row["no"] or row["name"]
    try:
        if row["no"]:
            cnt = do_search(page, row["no"])
            if cnt == 0:
                return False, f"물품번호 {row['no']}: 검색 결과 없음(존재하지 않거나 판매중지)"
            target_no = row["no"]
        else:
            if not allow_name_search:
                return None, "물품번호 없음 — 건너뜀(--allow-name-search 로 상품명 검색 허용)"
            cnt = do_search(page, row["name"])
            if cnt == 0:
                return False, f"'{row['name']}': 검색 결과 없음"
            target_no = first_result_no(page)
            if not target_no:
                return False, f"'{row['name']}': 검색 결과에서 상품을 찾지 못함"
        if not open_detail(page, target_no):
            return False, f"물품번호 {target_no}: 상세페이지 진입 실패"
        return add_to_cart(page, qty, dialog_log)
    except Exception as e:
        return False, f"오류: {e}"


# ── 메인 ─────────────────────────────────────────────────────────────────────
def main():
    setup_utf8_stdout()
    ap = argparse.ArgumentParser(description="S2B 자동 장바구니 담기")
    ap.add_argument("--sheet", required=True, help="구글시트 공유링크 또는 xlsx/csv 경로")
    ap.add_argument("--qty", type=int, default=None, help="수량열 없을 때 전체 적용 수량")
    ap.add_argument("--id", dest="sid", default=None)
    ap.add_argument("--pw", dest="spw", default=None)
    ap.add_argument("--login-type", choices=["personal", "school", "vendor"],
                    default="personal", help="로그인 유형 (기본: 개인)")
    ap.add_argument("--save-login", action="store_true", help="자격증명 저장(자동 로그인)")
    ap.add_argument("--allow-name-search", action="store_true",
                    help="물품번호 없는 행도 상품명으로 검색해 첫 결과를 담음(부정확 가능, 기본 건너뜀)")
    ap.add_argument("--headless", action="store_true", help="브라우저 숨김 실행")
    ap.add_argument("--dry-run", action="store_true", help="로그인/담기 없이 시트 파싱만")
    ap.add_argument("--start-row", type=int, default=2)
    ap.add_argument("--sheet-name", default=None)
    ap.add_argument("--col-no", default=None)
    ap.add_argument("--col-name", default=None)
    ap.add_argument("--col-qty", default=None)
    args = ap.parse_args()

    header, rows, meta = load_rows(args.sheet, args.sheet_name, args.start_row,
                                   args.col_no, args.col_name, args.col_qty)
    print("헤더:", header)
    print(f"총 {len(rows)}개 상품 / 수량열: {'있음' if meta['has_qty_col'] else '없음'}")
    for r in rows[:10]:
        print(f"  행{r['row']:>3}  번호={r['no']}  상품명={r['name']}  수량={r['qty']}")
    if len(rows) > 10:
        print(f"  ... 외 {len(rows) - 10}건")

    if not rows:
        print("담을 상품이 없습니다.")
        return

    # 같은 물품번호가 시트에 중복되면 한 번만 담는다(중복 주문 방지). 시트 순서 유지.
    seen_no = set()
    deduped = []
    dup_cnt = 0
    for r in rows:
        if r["no"] and r["no"] in seen_no:
            dup_cnt += 1
            continue
        if r["no"]:
            seen_no.add(r["no"])
        deduped.append(r)
    if dup_cnt:
        print(f"※ 물품번호 중복 {dup_cnt}건은 한 번만 담습니다.")
    rows = deduped

    # 수량 결정
    default_qty = args.qty
    if not meta["has_qty_col"] and default_qty is None:
        if args.dry_run:
            default_qty = 1
        else:
            ans = input("시트에 수량열이 없습니다. 모든 상품을 몇 개씩 담을까요? [1]: ").strip()
            default_qty = int(ans) if ans.isdigit() else 1

    if args.dry_run:
        print("\n[dry-run] 파싱만 수행하고 종료합니다.")
        return

    sid, spw = get_credentials(args.sid, args.spw, args.save_login)

    from playwright.sync_api import sync_playwright
    os.makedirs(STATE_DIR, exist_ok=True)
    results = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=args.headless)
        ctx_kwargs = {}
        if os.path.exists(STATE_PATH):
            ctx_kwargs["storage_state"] = STATE_PATH
        context = browser.new_context(**ctx_kwargs)
        page = context.new_page()
        # 로그인 실패 alert·장바구니 확인창("…접수하시겠습니까?") 자동 수락 + 메시지 기록
        dialog_log = []
        page.on("dialog", lambda d: (dialog_log.append(d.message), d.accept()))

        if not login(page, sid, spw, args.login_type):
            print("로그인에 실패해 중단합니다.")
            browser.close()
            sys.exit(1)
        context.storage_state(path=STATE_PATH)

        for i, row in enumerate(rows, 1):
            label = row["no"] or row["name"]
            print(f"[{i}/{len(rows)}] {label} (수량 {row['qty'] or default_qty or 1}) ...", end=" ")
            status, msg = process_row(page, row, default_qty, dialog_log,
                                       args.allow_name_search)
            tag = "OK" if status is True else ("건너뜀" if status is None else "실패")
            print(tag, "-", msg)
            results.append((row, status, msg))

        context.storage_state(path=STATE_PATH)
        browser.close()

    succ = [r for r in results if r[1] is True]
    skip = [r for r in results if r[1] is None]
    fail = [r for r in results if r[1] is False]
    print("\n" + "=" * 50)
    print(f"완료: 성공 {len(succ)}건 / 실패 {len(fail)}건 / 건너뜀 {len(skip)}건")
    if fail:
        print("\n[실패 목록]")
        for row, _, msg in fail:
            print(f"  행{row['row']}  {row['no'] or row['name']}  → {msg}")
    if skip:
        print("\n[건너뜀]")
        for row, _, msg in skip:
            print(f"  행{row['row']}  {row['name']}  → {msg}")
    print("S2B 장바구니(견적서 접수 목록)에서 결과를 확인하세요.")


if __name__ == "__main__":
    main()
