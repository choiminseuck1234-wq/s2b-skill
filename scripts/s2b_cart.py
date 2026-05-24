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


def cart_line_nos(page):
    """장바구니(견적서 접수 목록) 각 줄의 물품번호(15자리) 리스트(중복 포함).
    제품 줄 체크박스(value에 rc_estimate_code 포함)의 행에서 물품번호를 뽑는다."""
    try:
        page.goto(CART_URL, wait_until="networkidle")
        page.wait_for_timeout(2000)
        nos = page.eval_on_selector_all(
            "input[type=checkbox]",
            r"""els=>els.filter(e=>/rc_estimate_code/.test(e.value||''))
                 .map(e=>{var tr=e.closest('tr'); if(!tr) return null;
                          var m=(tr.innerHTML.match(/\d{15}/)||[null])[0]; return m;})
                 .filter(Boolean)""")
        return nos
    except Exception:
        return []


def cart_existing_nos(page):
    """현재 장바구니에 담긴 물품번호(15자리) 집합. 중복 방지 기준."""
    return set(cart_line_nos(page))


def cart_rows_with_values(page):
    """장바구니 각 줄의 (물품번호, 체크박스 value=JSON 문자열) 쌍 리스트.
    cart_delete_extras 에서 삭제 대상 식별/체크에 사용."""
    try:
        page.goto(CART_URL, wait_until="networkidle")
        page.wait_for_timeout(2000)
        return page.eval_on_selector_all(
            "input[type=checkbox]",
            r"""els=>els.filter(e=>/rc_estimate_code/.test(e.value||''))
                 .map(e=>{var tr=e.closest('tr'); if(!tr) return null;
                          var m=(tr.innerHTML.match(/\d{15}/)||[null])[0];
                          return m ? {no:m, value:e.value} : null;})
                 .filter(Boolean)""")
    except Exception:
        return []


def cart_delete_extras(page, rows):
    """시트 기대치보다 많이 담긴 항목(=중복 추가분)만 삭제. 보수적 정리.
    - 시트에 없는 장바구니 항목은 건드리지 않는다.
    - 같은 물품번호 줄이 기대치+N 이면 끝쪽 N건(가장 최근 추가분)을 삭제.
    estimateSelDelete() 를 사용해 사이트의 검증/확인창을 그대로 거친다.
    return: (삭제 시도 건수, {물품번호: 삭제 건수})"""
    from collections import Counter, defaultdict
    expected = Counter(r["no"] for r in rows if r["no"])
    if not expected:
        return 0, {}
    cart_rows = cart_rows_with_values(page)
    groups = defaultdict(list)
    for r in cart_rows:
        groups[r["no"]].append(r["value"])
    to_delete_values, breakdown = [], {}
    for no, vals in groups.items():
        exp = expected.get(no, 0)
        if exp > 0 and len(vals) > exp:
            extras = len(vals) - exp
            to_delete_values.extend(vals[-extras:])  # 끝(=최근 추가)부터
            breakdown[no] = extras
    if not to_delete_values:
        return 0, {}
    # 모든 체크 해제 후 삭제 대상만 체크
    page.evaluate(
        r"""(targets)=>{
              var set = new Set(targets);
              document.querySelectorAll("input[type=checkbox]").forEach(e=>{
                if(/rc_estimate_code/.test(e.value||'')) e.checked = set.has(e.value);
              });
            }""", to_delete_values)
    try:
        page.evaluate("estimateSelDelete()")
    except Exception as e:
        return 0, {"_error": str(e)}
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass
    page.wait_for_timeout(2500)
    return len(to_delete_values), breakdown


def _print_reconcile(rows, cart_counter):
    """시트 ↔ 장바구니 대조 결과를 표로 출력. (over: 시트보다 많이 담긴 종 수)
    return: (ok, missing, over, under) 종 수"""
    from collections import Counter
    expected = Counter(r["no"] for r in rows if r["no"])
    order, seen, name_of = [], set(), {}
    for r in rows:
        if r["no"]:
            name_of.setdefault(r["no"], r["name"])
            if r["no"] not in seen:
                seen.add(r["no"]); order.append(r["no"])
    ok = missing = over = under = 0
    for no in order:
        exp, got = expected[no], cart_counter.get(no, 0)
        name = (name_of.get(no) or "")[:24]
        if got == 0:
            mark, missing = "✗ 장바구니에 없음", missing + 1
        elif got == exp:
            mark, ok = (f"✓ 일치({got}건)", ok + 1)
        elif got > exp:
            mark, over = (f"⚠ 시트보다 많이 담김(시트 {exp}건 / 장바구니 {got}건)", over + 1)
        else:
            mark, under = (f"⚠ 시트보다 적게 담김(시트 {exp}건 / 장바구니 {got}건)", under + 1)
        print(f"  [{no}] {name} → {mark}")
    extra = [n for n in cart_counter if n not in expected]
    print(f"\n  결과: 일치 {ok}종 / 누락 {missing}종 / 초과 {over}종 / 부족 {under}종")
    if extra:
        print(f"  (참고) 시트에 없는 장바구니 물품번호 {len(extra)}건: {extra[:10]}")
    return ok, missing, over, under


def reconcile_sheet_cart(page, rows, auto_dedupe=True):
    """담은 뒤 장바구니를 다시 읽어 시트와 대조해 출력.
    auto_dedupe=True 일 때 시트보다 많이 담긴 항목(=중복 추가분)을 자동 삭제하고 재검증한다.
    시트에 없는 기존 장바구니 항목은 보존."""
    from collections import Counter
    print("\n" + "=" * 50)
    print("📋 최종 확인 — 시트 ↔ 장바구니 대조")
    cart = Counter(cart_line_nos(page))
    _, _, over, _ = _print_reconcile(rows, cart)

    if not auto_dedupe or over == 0:
        if over and not auto_dedupe:
            print("  ※ 시트보다 많이 담긴 항목은 '견적서 접수 목록'에서 삭제로 정리하세요.")
        return

    print(f"\n🧹 중복 자동 정리 — {over}종이 시트 기대치 초과. 초과분만 삭제 시도...")
    deleted, breakdown = cart_delete_extras(page, rows)
    if "_error" in breakdown:
        print(f"  ✗ 삭제 호출 실패: {breakdown['_error']}")
        return
    if deleted == 0:
        print("  (실제 삭제할 줄을 찾지 못함)")
        return
    print(f"  삭제 시도: 총 {deleted}건 — " +
          ", ".join(f"{k}×{v}" for k, v in breakdown.items() if k != "_error"))

    print("\n📋 재확인 — 삭제 후 시트 ↔ 장바구니 대조")
    cart2 = Counter(cart_line_nos(page))
    _, _, over2, _ = _print_reconcile(rows, cart2)
    if over2 == 0:
        print("  ✓ 시트 기대치와 일치하도록 정리됨.")
    else:
        print(f"  ⚠ {over2}종이 여전히 초과 — 사이트에서 차단되었거나(에듀파인 연계 등) "
              "수동 확인 필요.")


def merge_duplicate_rows(rows):
    """시트 내 동일 물품번호 행을 1줄로 통합(수량 합산).
    - 물품번호 없는 행(예: '배송비')은 통합하지 않고 그대로 보존.
    - return: (merged_rows, merged_groups)
        merged_groups = {물품번호: [원본 행번호들]} — 통합이 일어난 항목만 포함."""
    from collections import OrderedDict

    def _add_qty(a, b):
        if a is None and b is None:
            return None
        return (a or 0) + (b or 0)

    by_no = OrderedDict()   # 물품번호 → 통합된 row dict (입력 순서 보존)
    other = []              # 물품번호 없는 행
    groups = {}             # 물품번호 → [원본 행번호]
    for r in rows:
        if not r["no"]:
            other.append(r)
            continue
        no = r["no"]
        groups.setdefault(no, []).append(r["row"])
        if no in by_no:
            by_no[no]["qty"] = _add_qty(by_no[no]["qty"], r["qty"])
        else:
            by_no[no] = dict(r)
    merged_only = {no: src for no, src in groups.items() if len(src) > 1}
    return list(by_no.values()) + other, merged_only


def final_duplicate_check(page, rows):
    """모든 처리(자동 정리 포함)가 끝난 뒤 장바구니를 다시 읽어 시트와 1:1 대조하는
    **명시적 최종 검증**. 중복 추가(시트 기대치 초과)와 누락을 분리해 PASS/FAIL을 찍는다.
    auto_dedupe 가 실패해도 여기서 확실히 드러나도록 하기 위한 마지막 가드.
    return: True=통과(중복·누락 없음) / False=실패."""
    from collections import Counter
    print("\n" + "=" * 50)
    print("🔍 최종 검증 — 중복 추가 / 누락 오류 확인")
    cart = Counter(cart_line_nos(page))
    expected = Counter(r["no"] for r in rows if r["no"])
    name_of = {}
    for r in rows:
        if r["no"]:
            name_of.setdefault(r["no"], r["name"])

    if not expected:
        print("  (시트에 물품번호가 없어 검증할 대상이 없습니다.)")
        return True

    duplicates = {no: (exp, cart.get(no, 0)) for no, exp in expected.items()
                  if cart.get(no, 0) > exp}
    missing = {no: (exp, cart.get(no, 0)) for no, exp in expected.items()
               if cart.get(no, 0) < exp}

    if not duplicates and not missing:
        total = sum(expected.values())
        print(f"  ✅ 통과 — 시트 {total}건이 장바구니에 정확히 반영됨 "
              f"(중복 추가 / 누락 없음).")
        return True

    if duplicates:
        total_extras = sum(got - exp for exp, got in duplicates.values())
        print(f"  ❌ 중복 추가 감지 — {len(duplicates)}종 / 총 {total_extras}건 초과:")
        for no, (exp, got) in duplicates.items():
            nm = (name_of.get(no) or "")[:30]
            print(f"     [{no}] {nm}  →  시트 {exp}건 / 장바구니 {got}건 "
                  f"(초과 {got - exp}건)")
        print("     ※ S2B '견적서 접수 목록'에서 초과분을 직접 삭제하거나, "
              "장바구니를 비우고 --skip-existing 으로 재실행하세요.")
    if missing:
        total_short = sum(exp - got for exp, got in missing.values())
        print(f"  ⚠️ 누락 감지 — {len(missing)}종 / 총 {total_short}건 부족:")
        for no, (exp, got) in missing.items():
            nm = (name_of.get(no) or "")[:30]
            print(f"     [{no}] {nm}  →  시트 {exp}건 / 장바구니 {got}건")
    return False


def process_row(page, row, default_qty, dialog_log, existing_nos,
                allow_name_search=False, skip_existing=False):
    """returns (status, msg) — status: True=성공, False=실패, None=건너뜀
    skip_existing=True 일 때만 existing_nos(이미 담긴 물품번호)를 건너뛴다.
    기본(False)은 시트 내용을 그대로 반영(중복 행도 담음)."""
    qty = row["qty"] or default_qty or 1
    try:
        if row["no"]:
            if skip_existing and row["no"] in existing_nos:
                return None, f"이미 장바구니에 있음 — 건너뜀(--skip-existing). 물품번호 {row['no']}"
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
            if skip_existing and target_no in existing_nos:
                return None, f"이미 장바구니에 있음 — 건너뜀(--skip-existing). 물품번호 {target_no}"
        if not open_detail(page, target_no):
            return False, f"물품번호 {target_no}: 상세페이지 진입 실패"
        status, msg = add_to_cart(page, qty, dialog_log)
        if status is True:
            existing_nos.add(target_no)
        return status, msg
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
    ap.add_argument("--skip-existing", action=argparse.BooleanOptionalAction, default=True,
                    help="이미 장바구니에 있는 물품번호는 건너뜀 (기본 ON). "
                         "강제로 재담기를 원하면 --no-skip-existing.")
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
    print(f"원본 시트: 총 {len(rows)}행 / 수량열: {'있음' if meta['has_qty_col'] else '없음'}")

    # 시트 내 동일 물품번호 행 통합(수량 합산). 물품번호 없는 행은 보존.
    rows, merged_groups = merge_duplicate_rows(rows)
    if merged_groups:
        print(f"\n※ 동일 물품번호 행 통합: {len(merged_groups)}종을 1줄씩으로 합산했습니다.")
        for no, src_rows in merged_groups.items():
            r = next((x for x in rows if x["no"] == no), None)
            nm = (r["name"] if r else "")[:24]
            print(f"  [{no}] {nm} — 원본 행 {','.join(str(x) for x in src_rows)} → 합 수량 {r['qty']}")
        print(f"→ 통합 후 {len(rows)}개 항목으로 처리합니다.\n")

    for r in rows[:10]:
        print(f"  행{r['row']:>3}  번호={r['no']}  상품명={r['name']}  수량={r['qty']}")
    if len(rows) > 10:
        print(f"  ... 외 {len(rows) - 10}건")

    if not rows:
        print("담을 상품이 없습니다.")
        return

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

        # --skip-existing 일 때만 시작 전 장바구니 물품번호를 기준으로 건너뜀
        existing_nos = cart_existing_nos(page) if args.skip_existing else set()
        if args.skip_existing and existing_nos:
            print(f"※ --skip-existing: 장바구니에 이미 {len(existing_nos)}개 물품이 있어 건너뜁니다.")

        for i, row in enumerate(rows, 1):
            label = row["no"] or row["name"]
            print(f"[{i}/{len(rows)}] {label} (수량 {row['qty'] or default_qty or 1}) ...", end=" ")
            status, msg = process_row(page, row, default_qty, dialog_log,
                                       existing_nos, args.allow_name_search,
                                       args.skip_existing)
            tag = "OK" if status is True else ("건너뜀" if status is None else "실패")
            print(tag, "-", msg)
            results.append((row, status, msg))

        context.storage_state(path=STATE_PATH)
        # 최종 확인: 장바구니를 다시 읽어 시트와 1:1 대조 (auto-dedupe 포함)
        reconcile_sheet_cart(page, rows)
        # 최종 검증(가드): 자동 정리 후에도 중복/누락이 남아있는지 명시적으로 판정
        verification_passed = final_duplicate_check(page, rows)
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

    if not verification_passed:
        print("\n❌ 최종 검증 실패 — 위 '🔍 최종 검증' 블록의 중복/누락 내역을 확인하세요.")
        sys.exit(2)


if __name__ == "__main__":
    main()
