"""
알림 시연 — 고정된 가짜 문구로 토스트 + 팝업만 띄운다.

- 동기화·Outlook·Google·상태 파일(sync_status.json)·로그에 손대지 않는다.
- 팝업은 화면 오른쪽 아래에 맨 위로 뜨고 포커스를 가져가지 않는다. 클릭하거나 5분 뒤 닫힌다.

사용법 (Programs 폴더에서):  python demo_notify.py
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

import notify  # noqa: E402

if __name__ == "__main__":
    d = notify.show_demo(popup_seconds=300)
    print(f"토스트: {d['toast']} (알림 설정: {d['toast_setting']}) / 팝업: {d['popup']} / "
          f"사용자 화면 세션: {d['interactive_session']}")
    sys.exit(0 if d["shown"] else 1)
