# hwp-to-pdf-batch

한글 문서(`.hwp`, `.hwpx`)를 폴더째 PDF로 일괄 변환합니다. 한컴오피스 한글의 COM 자동화를 씁니다.

수백~수천 개 한글 파일을 PDF로 돌려야 할 때 — 문서 아카이빙, 텍스트 추출 전처리, 배포용 변환 — 쓰라고 만들었습니다.

## 요구사항

- **Windows** + **한컴오피스 한글 설치** (COM 자동화이므로 둘 다 필수입니다)
- Python 3.7+
- `pip install pywin32`

리눅스·맥에서는 동작하지 않습니다. 한글이 없는 환경이라면 [hwp5](https://github.com/mete0r/pyhwp)나 LibreOffice 계열을 알아보세요.

## 사용법

```bash
# 스크립트가 있는 폴더를 재귀 변환
python hwp_to_pdf.py

# 특정 폴더
python hwp_to_pdf.py "D:\문서\규정"

# 특정 하위폴더 제외
python hwp_to_pdf.py "D:\문서" --skip 백업 _archive 임시
```

원본 옆에 같은 이름의 `.pdf`가 생깁니다.

```
D:\문서\규정\
  인사규정.hwp
  인사규정.pdf      ← 생성됨
  보수규정.hwpx
  보수규정.pdf      ← 생성됨
```

## 특징

**멱등합니다.** 이미 `.pdf`가 있는 파일은 건너뜁니다. 중간에 끊겨도 그냥 다시 실행하면 남은 것부터 이어서 합니다. 수천 건 변환에서 이게 제일 중요합니다.

**한글 버전 차이를 자동 처리합니다.** PDF 저장 API가 버전에 따라 다릅니다.

| 방식 | API |
|---|---|
| 1 | `FileSaveAs_S` + `HParameterSet.HFileOpenSave` (한글 2014~) |
| 2 | `XHwpDocuments.Item(0).XHwpPrint.RunToPDF()` |

첫 파일에서 두 방식을 순서대로 시도해 성공한 쪽을 기억하고, 이후 파일에는 그 방식만 씁니다.

**백그라운드로 돕니다.** `XHwpWindows.Item(0).Visible = False`라 창이 뜨지 않습니다.

**보안 모듈 경고를 미리 등록합니다.** `RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")` — 이게 없으면 파일마다 보안 승인 팝업이 떠서 배치가 멈춥니다.

## 알아둘 점

- **암호가 걸린 문서**는 실패합니다. `forceopen:true`로 열기는 시도하지만 암호는 뚫지 못합니다.
- **DRM이 적용된 문서**(`<DOCUMENTSAFER>`, `DRMO` 시그니처)도 실패합니다. 정상입니다.
- 실패한 파일은 `FAIL` 로 출력되고 나머지는 계속 진행합니다. 전체가 멈추지 않습니다.
- 변환 중에는 한글을 직접 쓰지 마세요. 같은 COM 인스턴스를 건드리면 꼬입니다.

## 출력 예시

```
변환 대상: 231개 파일

사용 방식: FileSaveAs_S (HFileOpenSave)

  [1/231] OK   인사규정(2025년도 10월 개정).hwp
  [2/231] OK   보수규정(2025년도 12월 개정).hwp
  [3/231] FAIL 개인정보보호세칙.hwp: 열 수 없는 문서입니다
  ...

==================================================
완료: 성공 228개, 실패 3개
소요 시간: 412.7초 (6.9분)
```

## 라이선스

MIT
