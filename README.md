# s2b — S2B(학교장터) 자동 장바구니 담기 스킬

구글시트(공유링크) 또는 로컬 엑셀/CSV의 상품 목록을 읽어 **S2B(학교장터, s2b.kr)** 에
자동 로그인한 뒤, 물품번호로 검색해 상품을 **장바구니(견적서 접수 목록)** 에 자동으로
담아주는 Claude Code 스킬 + CLI 도구입니다.

## 기능

- 구글시트 공유링크 / `.xlsx` / `.csv` 입력 지원 (헤더 자동 매핑)
- 개인/교육기관/공급업체 로그인, 자격증명 저장 후 자동 로그인(keyring)
- 물품번호 기반 검색 → 상세 진입 → 수량 설정 → 장바구니 담기
- 행별 성공/실패/건너뜀 요약

## 설치

1. 이 저장소를 Claude Code 스킬 폴더로 클론:
   ```bash
   git clone <레포 URL> ~/.claude/skills/s2b
   ```
   (Windows: `%USERPROFILE%\.claude\skills\s2b`)
2. 의존성 설치:
   ```bash
   pip install -r requirements.txt
   python -m playwright install chromium
   ```

## 사용

Claude Code에서 `/s2b` 또는 "S2B 장바구니 담아줘"처럼 부르면 스킬이 시트와 계정을
차례로 물어봅니다. 직접 CLI로 실행할 수도 있습니다:

```bash
# 파싱 미리보기 (브라우저 안 띄움)
python scripts/s2b_cart.py --sheet "<구글시트 링크 또는 파일경로>" --dry-run

# 최초 실행 (자격증명 저장 → 다음부터 자동 로그인)
python scripts/s2b_cart.py --sheet products.xlsx --id <ID> --pw <PW> --save-login

# 이후 실행
python scripts/s2b_cart.py --sheet products.xlsx
```

주요 옵션·시트 형식·주의사항은 [`SKILL.md`](./SKILL.md)를 참고하세요.

## 시트 형식

1행은 헤더. 인식 헤더명: 물품번호(`물품번호`/`물품등록번호`/`등록번호`/`상품번호`),
상품명(`상품명`/`품명`/`상품`/`물품명`), 수량(`수량`/`개수`/`qty`).
물품번호와 상품명 중 최소 하나는 있어야 하며, 둘 다 있으면 번호를 우선 사용합니다.

## 주의

- S2B "장바구니"는 일반 쇼핑몰 장바구니가 아니라 **"견적서 접수 목록(선택물품함)"** 입니다.
  담은 뒤 견적요청/계약은 사용자가 직접 진행하며, 잘못 담긴 항목은 목록에서 삭제할 수 있습니다.
- 셀렉터/URL은 사이트 개편 시 바뀔 수 있습니다 (`scripts/s2b_cart.py` 상단 상수에서 수정).
- 자격증명은 코드에 저장되지 않으며 OS 자격증명 관리자(keyring)에만 보관됩니다.
- 본 도구는 정당한 본인 계정의 구매 업무 자동화 용도로만 사용하세요.
