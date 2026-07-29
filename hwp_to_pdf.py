# -*- coding: utf-8 -*-
"""
한글 파일(.hwp, .hwpx)을 PDF로 일괄 변환한다.

  - 한글(한컴오피스 Hanword)이 설치된 Windows에서 COM 자동화로 동작
  - 하위 폴더까지 재귀 탐색, 원본 옆에 같은 이름의 .pdf 생성
  - 이미 PDF가 있으면 건너뜀 (멱등 — 중단 후 재실행 가능)
  - 한글 버전에 따라 저장 API가 달라서 두 가지 방식을 자동 판별

사용법
    python hwp_to_pdf.py                      # 스크립트가 있는 폴더
    python hwp_to_pdf.py "D:\\문서"            # 특정 폴더
    python hwp_to_pdf.py "D:\\문서" --skip 백업 임시   # 특정 하위폴더 제외

라이선스: MIT
"""

import argparse
import os
import sys
import time

# 변환할 최상위 폴더 (기본: 스크립트가 있는 폴더)
DEFAULT_FOLDER = os.path.dirname(os.path.abspath(__file__))

# 건너뛸 폴더명 (--skip 으로 지정)
SKIP_DIRS = set()


def collect_hwp_files(folder_path: str) -> list:
    """하위 폴더까지 재귀 탐색하여 변환 대상 HWP/HWPX 파일 목록을 반환합니다."""
    exts = (".hwp", ".hwpx")
    targets = []

    for root, dirs, files in os.walk(folder_path):
        # 건너뛸 폴더 제외
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]

        for f in sorted(files):
            if f.lower().endswith(exts) and not f.startswith("~$"):
                hwp_path = os.path.join(root, f)
                base, _ = os.path.splitext(f)
                pdf_path = os.path.join(root, base + ".pdf")

                # 이미 PDF가 있으면 건너뜀
                if os.path.exists(pdf_path):
                    continue

                targets.append((hwp_path, pdf_path))

    return targets


def convert_hwp_to_pdf(folder_path: str = DEFAULT_FOLDER) -> None:
    """
    폴더 내 모든 .hwp, .hwpx 파일을 PDF로 변환합니다.
    한글(HWP)이 COM으로 설치되어 있어야 합니다.
    """
    try:
        import win32com.client
    except ImportError:
        print("win32com이 필요합니다. 설치: pip install pywin32")
        sys.exit(1)

    folder_path = os.path.abspath(folder_path)
    if not os.path.isdir(folder_path):
        print(f"폴더를 찾을 수 없습니다: {folder_path}")
        return

    # 변환 대상 수집
    targets = collect_hwp_files(folder_path)

    if not targets:
        print("변환할 한글 파일이 없습니다. (이미 모두 PDF로 변환됨)")
        return

    print(f"변환 대상: {len(targets)}개 파일\n")

    # 한글 프로그램 실행
    hwp = None
    try:
        hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
        hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        hwp.XHwpWindows.Item(0).Visible = False  # 백그라운드 실행
    except Exception as e:
        print("한글(HWP)을 실행할 수 없습니다. 한글이 설치되어 있는지 확인하세요.")
        print(f"오류: {e}")
        return

    def save_as_pdf_filesaveas(hwp, pdf_path):
        """방법 1: FileSaveAs_S + HFileOpenSave (한글 2014~)"""
        ps = hwp.HParameterSet.HFileOpenSave.HSet
        hwp.HAction.GetDefault("FileSaveAs_S", ps)
        hwp.HParameterSet.HFileOpenSave.filename = pdf_path
        hwp.HParameterSet.HFileOpenSave.Format = "PDF"
        hwp.HAction.Execute("FileSaveAs_S", ps)

    def save_as_pdf_runtopdf(hwp, pdf_path):
        """방법 2: XHwpPrint.RunToPDF (다른 한글 버전)"""
        hwp.XHwpDocuments.Item(0).XHwpPrint.filename = pdf_path
        hwp.XHwpDocuments.Item(0).XHwpPrint.RunToPDF()

    methods = [save_as_pdf_filesaveas, save_as_pdf_runtopdf]
    chosen_index = None  # None = 아직 미결정

    success = 0
    fail = 0
    start_time = time.time()

    for i, (hwp_path, pdf_path) in enumerate(targets, 1):
        filename = os.path.basename(hwp_path)
        rel_path = os.path.relpath(hwp_path, folder_path)

        try:
            hwp.Run("FileNew")
            hwp.Open(hwp_path, "HWP", "forceopen:true")

            if chosen_index is not None:
                methods[chosen_index](hwp, pdf_path)
            else:
                last_err = None
                for idx, fn in enumerate(methods):
                    try:
                        fn(hwp, pdf_path)
                        chosen_index = idx
                        if idx == 0:
                            print("사용 방식: FileSaveAs_S (HFileOpenSave)\n")
                        else:
                            print("사용 방식: XHwpPrint.RunToPDF\n")
                        break
                    except Exception as e:
                        last_err = e
                else:
                    raise last_err

            hwp.Clear(1)  # 문서 닫기 (저장 여부 무시)
            success += 1
            print(f"  [{i}/{len(targets)}] OK  {rel_path}")
        except Exception as e:
            fail += 1
            print(f"  [{i}/{len(targets)}] FAIL {rel_path}: {e}")
            try:
                hwp.Clear(1)
            except Exception:
                pass

    try:
        hwp.Quit()
    except Exception:
        pass

    elapsed = time.time() - start_time
    print(f"\n{'='*50}")
    print(f"완료: 성공 {success}개, 실패 {fail}개")
    print(f"소요 시간: {elapsed:.1f}초 ({elapsed/60:.1f}분)")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="한글(.hwp/.hwpx) 파일을 PDF로 일괄 변환")
    ap.add_argument("folder", nargs="?", default=DEFAULT_FOLDER,
                    help="변환할 최상위 폴더 (기본: 스크립트 위치)")
    ap.add_argument("--skip", nargs="*", default=[], metavar="폴더명",
                    help="건너뛸 하위 폴더명 (예: --skip 백업 _archive)")
    args = ap.parse_args()
    SKIP_DIRS = set(args.skip)
    convert_hwp_to_pdf(args.folder)
