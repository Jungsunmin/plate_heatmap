from __future__ import annotations
import sys
from pathlib import Path
from typing import List
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QLabel, QPushButton,
    QFileDialog, QTableWidget, QTableWidgetItem, QMessageBox, QHBoxLayout, QFrame,
    QStackedWidget, QListWidget, QListWidgetItem, QTextEdit, QSizePolicy, QDialog, QCheckBox,
    QComboBox, QLineEdit
)
from PySide6.QtCore import Qt, QMimeData
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from datetime import datetime
from PySide6.QtWidgets import QAbstractItemView
from read import read_excel_12x8, ExcelShapeError, ALLOWED_EXTS
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt


Heatmap = False
last_heatmap_nor = None

HEATMAP_CMAP = "coolwarm"      # 기본 히트맵 색상
HEATMAP_TEXT_COLOR = "black"   # 히트맵 숫자 글자 기본 색상

# 히트맵 축 라벨 생성에 사용할 최대값 (기본값은 1.0으로 시작)
ROW_LABEL_MAX = 150
COL_LABEL_MAX = 150
class PositionSelectDialog(QDialog):
    """Dialog for selecting positions (checkboxes for each position)."""
    def __init__(self, positions, parent=None):
        super().__init__(parent)
        self.setWindowTitle("정규화 영역 선택")
        self.positions = positions
        self.checkboxes = []
        vbox = QVBoxLayout(self)
        label = QLabel(f"{len(positions)} 의 데이터를 찾았습니다.\nDouble 즉 비교군이 4개인 데이터를 선택하세요:")
        vbox.addWidget(label)
        for i in range(1,len(positions)+1):
            cb = QCheckBox(f"{i}번 Double ")
            cb.setChecked(True)
            self.checkboxes.append(cb)
            vbox.addWidget(cb)
        btn_box = QHBoxLayout()
        btn_ok = QPushButton("확인")
        btn_cancel = QPushButton("취소")
        btn_ok.clicked.connect(self.accept)
        btn_cancel.clicked.connect(self.reject)
        btn_box.addStretch(1)
        btn_box.addWidget(btn_ok)
        btn_box.addWidget(btn_cancel)
        vbox.addLayout(btn_box)

    def selected_positions(self):
        """Return a list of (r, c) for checked positions."""
        return [pos for pos, cb in zip(self.positions, self.checkboxes) if cb.isChecked()]

    def selected_flags(self):
        """Return a list of booleans indicating which positions are checked."""
        return [cb.isChecked() for cb in self.checkboxes]
def save_heatmap(data, out_path: Path, row_labels=None, col_labels=None):

    arr = np.array(data)
    # 행(row) 순서를 거꾸로 뒤집어서 아래쪽이 원래 첫 행이 되도록 함
    arr = arr[::-1, :]

    n_rows, n_cols = arr.shape

    # 그림 크기를 약간 크게 잡아서 숫자/축 라벨이 잘 보이도록 함
    plt.figure(figsize=(6, 4))
    img = plt.imshow(arr, cmap=HEATMAP_CMAP)
    plt.colorbar(label="value")
    plt.title("Heatmap")

    # 축 라벨 설정: 행/열에 대한 정보가 주어지면 함께 표시
    # x축(열)
    if col_labels is not None and len(col_labels) == n_cols:
        plt.xticks(range(n_cols), col_labels)
    else:
        plt.xticks(range(n_cols))

    # y축(행) - 데이터가 뒤집혔으므로 라벨도 함께 뒤집어서 표시
    if row_labels is not None and len(row_labels) == n_rows:
        rl = list(row_labels)[::-1]
        plt.yticks(range(n_rows), rl)
    else:
        plt.yticks(range(n_rows))

    # 각 셀에 수치 값 표시 (NaN은 건너뜀)
    for i in range(n_rows):
        for j in range(n_cols):
            val = arr[i, j]
            # NaN인 경우는 스킵
            try:
                if np.isnan(val):
                    continue
            except TypeError:
                # 숫자가 아닐 경우에도 라벨을 찍지 않음
                continue
            # 표시용 텍스트 (소수점 2자리)
            text = f"{val:.2f}"
            # 도움말 페이지에서 설정한 전역 글자색 사용 (기본값은 검정색)
            text_color = HEATMAP_TEXT_COLOR

            plt.text(
                j, i, text,
                ha="center",
                va="center",
                fontsize=10,
                color=text_color,
            )

    plt.tight_layout()
    plt.savefig(out_path)   # 화면이 아니라 파일로 저장
    plt.close()


# 축 라벨 생성 함수
def make_labels(n: int, max_val: float) -> list[float]:
    """길이 n인 축 라벨 리스트를 생성한다.

    규칙:
      - 마지막 인덱스 값은 max_val
      - 바로 앞 인덱스부터 1번 인덱스까지는 한 칸씩 앞으로 갈 때마다 2로 나눈 값
      - 0번 인덱스 값은 항상 0
    """
    if n <= 0:
        return []
    if n == 1:
        # 첫 인덱스는 0으로 고정 (마지막과 첫 인덱스가 같아지는 특수 케이스)
        return [0.0]

    vals: list[float] = [0.0] * n
    vals[-1] = float(max_val)
    # n-2, n-3, ..., 1 인덱스에 대해 뒤에서 앞으로 오면서 /2 적용
    for i in range(n - 2, 0, -1):
        vals[i] = vals[i + 1] / 2.0
    # 0번 인덱스는 항상 0.0
    vals[0] = 0.0
    return vals

class DropArea(QFrame):
    def __init__(self, on_file_selected):
        super().__init__()
        self.on_file_selected = on_file_selected
        self.setFrameShape(QFrame.StyledPanel)
        self.setStyleSheet("QFrame { border: 2px dashed #aaa; padding: 24px; }")
        self.setAcceptDrops(True)

        self.label = QLabel("여기에 엑셀 파일(.xlsx/.xls)을 드래그하여 놓으세요")
        self.label.setAlignment(Qt.AlignCenter)

        layout = QVBoxLayout(self)
        layout.addWidget(self.label)

    def dragEnterEvent(self, event: QDragEnterEvent):
        md: QMimeData = event.mimeData()
        if md.hasUrls():
            for url in md.urls():
                if Path(url.toLocalFile()).suffix.lower() in ALLOWED_EXTS:
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event: QDropEvent):
        md: QMimeData = event.mimeData()
        for url in md.urls():
            path = Path(url.toLocalFile())
            if path.suffix.lower() in ALLOWED_EXTS:
                # Update the drop-area label to show the selected file name
                self.label.setText(f"선택된 파일: {path.name}")
                self.on_file_selected(str(path))
                event.acceptProposedAction()
                return
        event.ignore()

class StartPage(QWidget):
    def __init__(self, on_go_data, on_go_logs, on_go_options, on_go_help):
        super().__init__()
        self._target_ratio = 0.60   # 창 너비의 60%를 버튼 폭으로 사용
        self._min_btn_w = 260       # 버튼 최소 폭
        self._max_btn_w = 720       # 버튼 최대 폭

        layout = QVBoxLayout(self)
        layout.setSpacing(16)

        title = QLabel("BIN Heatmap 유틸리티")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("""
            font-size: 22px;
            font-weight: 700;
            margin: 12px 0 4px 0;
        """)

        subtitle = QLabel("원하는 기능을 선택하세요")
        subtitle.setAlignment(Qt.AlignCenter)
        subtitle.setStyleSheet("color: #666; margin-bottom: 4px;")

        # 버튼(멤버 보관: resizeEvent에서 폭 갱신)
        self.btn_data = QPushButton("1) 데이터 정규화 및 히트맵")
        self.btn_logs = QPushButton("2) 최근 로그")
        self.btn_options = QPushButton("3) 옵션")
        self.btn_help = QPushButton("4) 도움말")

        for b in (self.btn_data, self.btn_logs, self.btn_options, self.btn_help):
            b.setMinimumHeight(52)
            b.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            b.setStyleSheet("font-size: 16px; padding: 10px;")

        self.btn_data.clicked.connect(on_go_data)
        self.btn_logs.clicked.connect(on_go_logs)
        self.btn_options.clicked.connect(on_go_options)
        self.btn_help.clicked.connect(on_go_help)

        # 가운데 정렬용 컨테이너
        def centered(widget):
            h = QHBoxLayout()
            h.addStretch(1)
            h.addWidget(widget)
            h.addStretch(1)
            return h

        layout.addStretch(1)
        layout.addWidget(title)
        layout.addWidget(subtitle)
        layout.addStretch(1)

        layout.addLayout(centered(self.btn_data))
        layout.addLayout(centered(self.btn_logs))
        layout.addLayout(centered(self.btn_options))
        layout.addLayout(centered(self.btn_help))

        layout.addStretch(2)

        # 초기 적용
        self._apply_button_width()

    def resizeEvent(self, event):
        self._apply_button_width()
        super().resizeEvent(event)

    def _apply_button_width(self):
        w = int(self.width() * self._target_ratio)
        w = max(self._min_btn_w, min(self._max_btn_w, w))  # 최소/최대 한도
        for b in (self.btn_data, self.btn_logs, self.btn_options, self.btn_help):
            b.setMaximumWidth(w)

class DataPage(QWidget):
    def __init__(self, on_file_loaded_callback=None):
        super().__init__()
        self.on_file_loaded_callback = on_file_loaded_callback
        self.last_path: str | None = None

        vbox = QVBoxLayout(self)

        # 상단: 파일 상태 & 버튼
        top = QHBoxLayout()
        self.file_label = QLabel("첨부된 파일: (없음)")
        self.file_label.setStyleSheet("QLabel { font-weight: 600; }")

        self.btn_choose = QPushButton("파일 선택...")
        self.btn_choose.clicked.connect(self.choose_file_dialog)

        top.addWidget(self.file_label)
        top.addStretch(1)
        top.addWidget(self.btn_choose)

        # Preview button: save into logs folder and reload for preview
        self.btn_preview = QPushButton("정규화 및 미리보기")
        self.btn_preview.clicked.connect(self.preview_normalize)

        # 히트맵 출력 버튼 (전역 Heatmap 값에 따라 활성화)
        self.btn_heatmap = QPushButton("히트맵 출력")
        self.btn_heatmap.setEnabled(Heatmap)
        self.btn_heatmap.clicked.connect(self.on_heatmap_clicked)
        top.addWidget(self.btn_preview)
        top.addWidget(self.btn_heatmap)

        # 드롭영역
        self.drop = DropArea(self.load_excel)

        # 표
        self.table = QTableWidget(0, 0)

        vbox.addLayout(top)
        vbox.addWidget(self.drop)
        vbox.addWidget(self.table)
        # vbox.addLayout(btn_bar)

    def choose_file_dialog(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "엑셀 파일 선택", "", "Excel Files (*.xlsx *.xls)"
        )
        if path:
            self.load_excel(path)

    def load_excel(self, path: str):
        try:
            # Read with no header so that the very first row is treated as data, not column names.
            df = pd.read_excel(path, header=None)
        except Exception:
            # Fallback to legacy reader (may validate shape)
            try:
                df = read_excel_12x8(path)
            except ExcelShapeError as e:
                QMessageBox.warning(self, "형태 오류", str(e))
                return
            except Exception as e:
                QMessageBox.critical(self, "읽기 실패", f"파일을 읽을 수 없습니다.\n\n{e}")
                return

        # 경로/파일명 설정
        p = Path(path)
        self.last_path = path
        self.file_label.setText(f"첨부된 파일: {path}")
        # Show just the file name in the drop area for clarity
        self.drop.label.setText(f"선택된 파일: {p.name}")

        # 전역 상태 초기화/설정:
        # - 파일명이 "normalized"로 시작하면 이미 정규화된 파일로 간주하고
        #   last_heatmap_nor에 경로를 저장, Heatmap 버튼을 활성화한다.
        # - 그 외의 경우에는 기존과 같이 히트맵 관련 전역 변수를 초기화한다.
        global last_heatmap_nor, Heatmap
        if p.name.startswith("normalized"):
            last_heatmap_nor = p
            Heatmap = True
        else:
            last_heatmap_nor = None
            Heatmap = False
        self.btn_heatmap.setEnabled(Heatmap)

        # 선택한 파일 내용을 테이블에 표시
        self.render_df(df)

        # 로드 콜백(최근 로그 갱신 등)
        if self.on_file_loaded_callback:
            self.on_file_loaded_callback(path)

    def preview_normalize(self):
        if not self.last_path:
            QMessageBox.information(self, "안내", "먼저 엑셀 파일을 불러오세요.")
            return
        try:
            df = pd.read_excel(self.last_path, header=None)
            positions = []
            for r in range(df.shape[0]):
                for c in range(df.shape[1]):
                    if str(df.iat[r, c]).strip().lower() == "start":
                        positions.append((r, c))  # 1-based index for readability
            msg = ""
            df = df.apply(pd.to_numeric, errors="coerce")

            if positions:
                dlg = PositionSelectDialog(positions, parent=self)
                if not dlg.exec():
                    return
                if not positions:
                    QMessageBox.information(self, "안내", "선택된 'start' 영역이 없습니다.")
                    return
                double_state = dlg.selected_flags()
                for (r, c) in positions:
                    average = 0
                    if not pd_is_nan(df.iat[r+1, c]):
                        for i in range(0, 12):
                            average += df.iat[r+1, c+i]
                        for i in range(0, 8):
                            average += df.iat[r+1+i, c]
                        for i in range(0, 8):
                            average += df.iat[r+1+i, c+11]
                        for i in range(0, 12):
                            average += df.iat[r+8, c+i]
                        average -= (df.iat[r+1, c] + df.iat[r+1, c+11] + df.iat[r+8, c] + df.iat[r+8, c+11])
                        average /= 36
                    else:
                        average = 0.032
                    for i in range(0, 10):
                        for j in range(0, 6):
                            df.iat[r+2+j, c+1+i] -= average
                    bool_double = double_state.pop(0)
                    df.iat[r, c] =  999 if bool_double else 777
                    if bool_double:
                        for (i,j) in [(r+2,c+1),(r+5,c+1),(r+2,c+6),(r+5,c+6)]:
                            aver = df.iat[i,j] + df.iat[i+1,j] + df.iat[i+2,j]
                            aver /= 3
                            div = 1
                            for k in range(3):
                                for kk in range(5):
                                    df.iat[i+k,j+kk] /= aver
                                    if kk == 0:
                                        div = df.iat[i+k,j+kk]
                                    df.iat[i+k,j+kk] /= div
                    else:
                        for (i,j) in [(r+2,c+1),(r+5,c+1)]:
                            aver = df.iat[i,j] + df.iat[i+1,j] + df.iat[i+2,j]
                            aver /= 3
                            div = 1
                            for k in range(3):
                                for kk in range(10):
                                    df.iat[i+k,j+kk] /= aver
                                    if kk == 0:
                                        div = df.iat[i+k,j+kk]
                                    df.iat[i+k,j+kk] /= div


                msg = "정규화가 완료되었습니다."
            else:
                msg = "'start' 문자열을 찾을 수 없습니다."
            logs_dir = Path.cwd() / "logs"
            logs_dir.mkdir(parents=True, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = logs_dir / f"normalized_{ts}.xlsx"
            df.to_excel(out_path, index=False, header=False)

            global last_heatmap_nor
            last_heatmap_nor = out_path
            # 정규화된 데이터를 화면 테이블에 바로 출력
            self.render_df(df)

            # 파일 선택 상태 초기화
            self.last_path = None
            self.file_label.setText("첨부된 파일: (없음)")
            self.drop.label.setText("여기에 엑셀 파일(.xlsx/.xls)을 드래그하여 놓으세요")
            
            global Heatmap
            Heatmap = True
            self.btn_heatmap.setEnabled(Heatmap)

            msg += f"\n\n저장 위치: {out_path}"
            QMessageBox.information(self, "정규화 결과", msg)
        except Exception as e:
            QMessageBox.critical(self, "오류", f"정규화 중 오류가 발생했습니다.\n\n{e}")

    def render_df(self, df):
        self.table.clear()
        self.table.setRowCount(df.shape[0])
        self.table.setColumnCount(df.shape[1])
        self.table.setHorizontalHeaderLabels([str(c) for c in df.columns])
        self.table.setVerticalHeaderLabels([str(i) for i in df.index])

        for r in range(df.shape[0]):
            for c in range(df.shape[1]):
                val = df.iat[r, c]
                item = QTableWidgetItem("" if pd_is_nan(val) else str(val))
                item.setFlags(item.flags() ^ Qt.ItemIsEditable)  # 읽기전용
                self.table.setItem(r, c, item)

    def on_heatmap_clicked(self):
        """히트맵 버튼 클릭 시: 마지막 정규화 파일에서 False 값을 가진 셀의 위치를 찾아 보여준다."""
        global last_heatmap_nor
        if not last_heatmap_nor:
            QMessageBox.information(self, "안내", "먼저 정규화를 수행한 후 히트맵을 생성할 수 있습니다.")
            return
        try:
            df = pd.read_excel(last_heatmap_nor, header=None)
        except Exception as e:
            QMessageBox.critical(self, "오류", f"정규화된 엑셀 파일을 읽는 중 오류가 발생했습니다.\n\n{e}")
            return
        false_positions = []
        for r in range(df.shape[0]):
            for c in range(df.shape[1]):
                val = df.iat[r, c]
                if val == 999:
                    false_positions.append((r,c))
        if not false_positions:
            QMessageBox.information(self, "결과", "\"Double\" 데이터를 찾지 못했습니다.")
            return
        df = df.apply(pd.to_numeric, errors="coerce")
        df_heat = pd.DataFrame(np.zeros((4,5), dtype=float))
        for (r,c) in false_positions:
            aver = 0
            for i in range(10):
                for j in range(3):
                    aver += df.iat[r+2+j,c+1+i]
                    if j ==2:
                        aver /= 3
                        df_heat.iat[i//5,i%5] = aver
                        aver = 0
            for i in range(10):
                for j in range(3):
                    aver += df.iat[r+5+j,c+1+i]
                    if j ==2:
                        aver /= 3
                        df_heat.iat[2+(i//5),i%5] = aver
                        aver = 0
            # log2 폴더에 히트맵 이미지 저장 (기존 파일은 모두 삭제하고 새로 저장)
            log2_dir = Path.cwd() / "log2"
            log2_dir.mkdir(parents=True, exist_ok=True)
            # 기존 log2 디렉토리 내 파일 삭제
            for f in log2_dir.iterdir():
                if f.is_file():
                    try:
                        f.unlink()
                    except Exception:
                        # 삭제 실패 시에도 전체 동작이 멈추지 않도록 무시
                        pass
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = log2_dir / f"heatmap_{ts}.png"

            # 전역에 저장된 최대값을 기준으로 행/열 라벨 생성
            # df_heat는 현재 4x5 행렬로 사용 중이므로 shape를 기준으로 길이를 계산한다.
            n_rows, n_cols = df_heat.shape
            row_labels = make_labels(n_rows, ROW_LABEL_MAX)
            col_labels = make_labels(n_cols, COL_LABEL_MAX)

            # 히트맵 저장 (값 + 축 라벨 포함)
            save_heatmap(df_heat.values, out_path, row_labels=row_labels, col_labels=col_labels)

            # DataPage 초기화: 파일 선택/상태/테이블 리셋 및 히트맵 버튼 비활성화
            self.last_path = None
            self.file_label.setText("첨부된 파일: (없음)")
            self.drop.label.setText("여기에 엑셀 파일(.xlsx/.xls)을 드래그하여 놓으세요")
            self.table.clear()
            self.table.setRowCount(0)
            self.table.setColumnCount(0)
            
            global Heatmap
            last_heatmap_nor = None
            Heatmap = False
            self.btn_heatmap.setEnabled(Heatmap)
            QMessageBox.information(self, "히트맵 저장 완료", f"히트맵 이미지를 저장했습니다.\n\n{out_path}")
class LogsPage(QWidget):
    def __init__(self):
        super().__init__()
        vbox = QVBoxLayout(self)

        title = QLabel("최근 로그")
        title.setStyleSheet("font-size: 18px; font-weight: 700;")
        vbox.addWidget(title)

        # Section: logs/
        section1 = QLabel("정규화 엑셀 (최신 수정 순)")
        section1.setStyleSheet("margin-top:8px; font-weight:600;")
        self.list_logs = QListWidget()
        self.list_logs.setSelectionMode(QAbstractItemView.SingleSelection)

        # Section: log2/
        section2 = QLabel("히트맵 (최신 수정 순)")
        section2.setStyleSheet("margin-top:12px; font-weight:600;")
        self.list_log2 = QListWidget()
        self.list_log2.setSelectionMode(QAbstractItemView.SingleSelection) 

        vbox.addWidget(section1)
        vbox.addWidget(self.list_logs)
        vbox.addWidget(section2)
        vbox.addWidget(self.list_log2)

        tip = QLabel("각 목록은 해당 폴더의 파일명을 수정 시간 기준(최근 우선)으로 표시합니다.")
        tip.setStyleSheet("color: #666; margin-top:6px;")
        vbox.addWidget(tip)

    def _scan_dir(self, dir_path: Path) -> list[tuple[str, float]]:
        """Return list of (name, mtime) for regular files in dir_path, sorted by mtime desc."""
        items: list[tuple[str, float]] = []
        try:
            if not dir_path.exists():
                return items
            for p in dir_path.iterdir():
                # 정규 파일만, 그리고 숨겨진 파일(이름이 .으로 시작하는 것)은 제외
                if not p.is_file():
                    continue
                if p.name.startswith("."):
                    continue
                try:
                    mt = p.stat().st_mtime
                except Exception:
                    mt = 0.0
                items.append((p.name, mt))
        except Exception:
            pass
        # newest first
        items.sort(key=lambda x: x[1], reverse=True)
        return items

    def refresh_from_folders(self, logs_dir: Path | None = None, log2_dir: Path | None = None):
        from datetime import datetime
        logs_dir = logs_dir or (Path.cwd() / "logs")
        log2_dir = log2_dir or (Path.cwd() / "log2")

        # logs/
        self.list_logs.clear()
        for name, mt in self._scan_dir(logs_dir):
            t = datetime.fromtimestamp(mt).strftime("%Y-%m-%d %H:%M:%S")
            item = QListWidgetItem(f"{name}    ({t})")
            self.list_logs.addItem(item)

        # log2/
        self.list_log2.clear()
        for name, mt in self._scan_dir(log2_dir):
            t = datetime.fromtimestamp(mt).strftime("%Y-%m-%d %H:%M:%S")
            item = QListWidgetItem(f"{name}    ({t})")
            self.list_log2.addItem(item)


class OptionPage(QWidget):
    def __init__(self):
        super().__init__()
        vbox = QVBoxLayout(self)

        # 옵션 전용 제목
        title = QLabel("옵션 설정")
        title.setStyleSheet("font-size: 18px; font-weight: 700;")
        vbox.addWidget(title)

        # 히트맵 색상(컬러맵) 선택 옵션 (레이블 + 콤보를 한 줄에 배치)
        cmap_label = QLabel("히트맵 색상(컬러맵) 선택")
        cmap_label.setStyleSheet("margin-top: 8px; font-weight: 600;")
        self.cmap_combo = QComboBox()
        self.cmap_combo.addItems(["coolwarm", "RdBu", "viridis", "inferno", "seismic"])

        # 전역 설정값(HEATMAP_CMAP)에 맞춰 초기 선택
        try:
            idx = self.cmap_combo.findText(HEATMAP_CMAP)
            if idx >= 0:
                self.cmap_combo.setCurrentIndex(idx)
        except NameError:
            pass

        self.cmap_combo.currentTextChanged.connect(self._on_cmap_changed)

        cmap_row = QHBoxLayout()
        cmap_row.addWidget(cmap_label)
        cmap_row.addStretch(1)
        cmap_row.addWidget(self.cmap_combo)
        vbox.addLayout(cmap_row)

        # 히트맵 숫자 글자 색상 선택 옵션 (레이블 + 콤보를 한 줄에 배치)
        text_color_label = QLabel("히트맵 숫자 글자 색상 선택")
        text_color_label.setStyleSheet("margin-top: 8px; font-weight: 600;")
        self.text_color_combo = QComboBox()
        self.text_color_combo.addItems(["black", "white", "red", "blue"])

        # 전역 설정값(HEATMAP_TEXT_COLOR)에 맞춰 초기 선택
        try:
            idx = self.text_color_combo.findText(HEATMAP_TEXT_COLOR)
            if idx >= 0:
                self.text_color_combo.setCurrentIndex(idx)
        except NameError:
            pass

        self.text_color_combo.currentTextChanged.connect(self._on_text_color_changed)

        text_color_row = QHBoxLayout()
        text_color_row.addWidget(text_color_label)
        text_color_row.addStretch(1)
        text_color_row.addWidget(self.text_color_combo)
        vbox.addLayout(text_color_row)

        # 행/열 라벨 최대값 설정 UI
        # 행 라벨 최대값
        row_max_row = QHBoxLayout()
        row_max_label = QLabel("행(row) 라벨 최대값")
        row_max_label.setStyleSheet("margin-top: 8px; font-weight: 600;")
        # 현재 저장된 최대값을 보여주는 라벨 (수정 불가)
        self.row_max_current = QLabel(f"현재: {ROW_LABEL_MAX}")
        self.row_max_current.setMinimumWidth(100)

        # 새 최대값을 입력하는 에디트
        self.row_max_edit = QLineEdit()
        self.row_max_edit.setFixedWidth(100)
        self.row_max_edit.setPlaceholderText("새 최대값")

        row_max_apply_btn = QPushButton("적용")
        row_max_apply_btn.setFixedWidth(60)
        row_max_apply_btn.clicked.connect(self._on_row_max_apply)

        row_max_row.addWidget(row_max_label)
        row_max_row.addWidget(self.row_max_current)
        row_max_row.addStretch(1)
        row_max_row.addWidget(self.row_max_edit)
        row_max_row.addWidget(row_max_apply_btn)
        vbox.addLayout(row_max_row)

        # 열 라벨 최대값
        col_max_row = QHBoxLayout()
        col_max_label = QLabel("열(column) 라벨 최대값")
        col_max_label.setStyleSheet("margin-top: 8px; font-weight: 600;")
        # 현재 저장된 최대값을 보여주는 라벨 (수정 불가)
        self.col_max_current = QLabel(f"현재: {COL_LABEL_MAX}")
        self.col_max_current.setMinimumWidth(100)

        # 새 최대값을 입력하는 에디트
        self.col_max_edit = QLineEdit()
        self.col_max_edit.setFixedWidth(100)
        self.col_max_edit.setPlaceholderText("새 최대값")

        col_max_apply_btn = QPushButton("적용")
        col_max_apply_btn.setFixedWidth(60)
        col_max_apply_btn.clicked.connect(self._on_col_max_apply)

        col_max_row.addWidget(col_max_label)
        col_max_row.addWidget(self.col_max_current)
        col_max_row.addStretch(1)
        col_max_row.addWidget(self.col_max_edit)
        col_max_row.addWidget(col_max_apply_btn)
        vbox.addLayout(col_max_row)

    def _on_cmap_changed(self, text: str):
        """히트맵에 사용할 전역 컬러맵 설정을 변경한다."""
        global HEATMAP_CMAP
        HEATMAP_CMAP = text

    def _on_text_color_changed(self, text: str):
        """히트맵 숫자 글자 색상을 변경한다."""
        global HEATMAP_TEXT_COLOR
        HEATMAP_TEXT_COLOR = text

    def _on_row_max_apply(self):
        """행(row) 라벨 최대값을 전역 변수에 저장한다."""
        from PySide6.QtWidgets import QMessageBox
        text = self.row_max_edit.text().strip()
        if not text:
            QMessageBox.information(self, "입력 오류", "행 라벨 최대값을 입력하세요.")
            return
        try:
            value = float(text)
        except ValueError:
            QMessageBox.warning(self, "입력 오류", "숫자 형식으로 입력하세요.")
            return
        global ROW_LABEL_MAX
        ROW_LABEL_MAX = value
        # 현재값 라벨을 갱신하고, 입력창은 비워서 '보기'와 '입력'을 명확히 구분
        self.row_max_current.setText(f"현재: {ROW_LABEL_MAX}")
        self.row_max_edit.clear()

    def _on_col_max_apply(self):
        """열(column) 라벨 최대값을 전역 변수에 저장한다."""
        from PySide6.QtWidgets import QMessageBox
        text = self.col_max_edit.text().strip()
        if not text:
            QMessageBox.information(self, "입력 오류", "열 라벨 최대값을 입력하세요.")
            return
        try:
            value = float(text)
        except ValueError:
            QMessageBox.warning(self, "입력 오류", "숫자 형식으로 입력하세요.")
            return
        global COL_LABEL_MAX
        COL_LABEL_MAX = value
        # 현재값 라벨을 갱신하고, 입력창은 비워서 '보기'와 '입력'을 명확히 구분
        self.col_max_current.setText(f"현재: {COL_LABEL_MAX}")
        self.col_max_edit.clear()

# HelpPage: only title and help text area (no option widgets)
class HelpPage(QWidget):
    """텍스트 기반 도움말만 보여주는 페이지."""
    def __init__(self):
        super().__init__()
        vbox = QVBoxLayout(self)

        title = QLabel("도움말")
        title.setStyleSheet("font-size: 18px; font-weight: 700;")

        text = QTextEdit()
        text.setReadOnly(True)
        text.setHtml(
            """
            <h3>사용 방법</h3>
            <ol>
              <li><b>시작화면</b>에서 <i>데이터 정규화 및 히트맵</i>을 선택합니다.</li>
              <li>엑셀 파일(.xlsx/.xls)을 드래그&드롭하거나 <b>파일 선택</b> 버튼으로 불러옵니다.</li>
              <li>프로그램은 12×8 형태인지 확인하고, 표로 미리보기를 보여줍니다.</li>
              <li><b>정규화 및 미리보기</b> 버튼으로 데이터를 정규화한 뒤, 결과를 확인합니다.</li>
              <li><b>히트맵 출력</b> 버튼으로 정규화된 데이터를 기반으로 히트맵 이미지를 생성합니다.</li>
              <li><b>최근 로그</b> 페이지에서 지금까지 생성한 정규화 엑셀 및 히트맵 파일 목록을 확인할 수 있습니다.</li>
              <li><b>옵션</b> 페이지에서 히트맵 색상, 숫자 글자 색상, 행/열 라벨 최대값 등을 변경할 수 있습니다.</li>
            </ol>
            <p style="color:#666">※ 옵션 변경 후에는 새로운 히트맵을 생성할 때부터 적용됩니다.</p>
            """
        )

        vbox.addWidget(title)
        vbox.addWidget(text)

def pd_is_nan(x):
    try:
        import math
        return x != x or (isinstance(x, float) and math.isnan(x))
    except Exception:
        return False

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("BIN Heatmap 유틸리티")
        self.resize(900, 600)

        # 최근 로그(간단 저장: 메모리 상위 10개)
        self.recent_logs: List[str] = []

        # 중앙: 스택드 페이지
        self.stack = QStackedWidget()
        self.setCentralWidget(self.stack)

        # 페이지들 생성
        self.page_data = DataPage(on_file_loaded_callback=self._on_file_loaded)
        self.page_logs = LogsPage()
        self.page_options = OptionPage()
        self.page_help = HelpPage()
        self.page_start = StartPage(
            on_go_data=lambda: self._go_page(self.page_data),
            on_go_logs=lambda: self._go_logs(),
            on_go_options=lambda: self._go_page(self.page_options),
            on_go_help=lambda: self._go_page(self.page_help),
        )

        # 스택에 추가 (보이는 순서는 자유)
        self.stack.addWidget(self.page_start)   # index 0
        self.stack.addWidget(self.page_data)    # index 1
        self.stack.addWidget(self.page_logs)    # index 2
        self.stack.addWidget(self.page_options) # index 3
        self.stack.addWidget(self.page_help)    # index 4

        # 시작은 스타트 페이지
        self.stack.setCurrentWidget(self.page_start)

        # 상단 네비(선택 사항): 뒤로가기 버튼
        self._setup_topbar()

    def _setup_topbar(self):
        # 간단한 상단 툴바 대체: 상태바에 뒤로가기 버튼 제공
        btn_back = QPushButton("← 시작화면")
        btn_back.clicked.connect(lambda: self._go_page(self.page_start))
        btn_back.setStyleSheet("padding:4px 8px;")
        self.statusBar().addPermanentWidget(btn_back)

    def _go_page(self, page: QWidget):
        self.stack.setCurrentWidget(page)

    def _go_logs(self):
        # logs/, log2/ 폴더에서 파일을 스캔하여 최신 수정 순으로 갱신
        self.page_logs.refresh_from_folders()
        self._go_page(self.page_logs)

    def _on_file_loaded(self, path: str):
        # 중복 제거 + 앞쪽 삽입
        if path in self.recent_logs:
            self.recent_logs.remove(path)
        self.recent_logs.insert(0, path)
        # 최대 10개 유지
        self.recent_logs = self.recent_logs[:10]
    

def run():
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


