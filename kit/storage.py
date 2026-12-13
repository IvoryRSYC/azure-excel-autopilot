"""입력 읽기 / 결과 저장 — 로컬 폴더(테스트·리허설) 또는 Azure Blob Storage(운영).

운영 구성 (기본값, 앱 설정으로 변경 가능)
  컨테이너 orders-in   : 고객이 주문서·재고표를 올리는 곳 (원본, 읽기만 함)
  컨테이너 orders-out  : 매일 생성되는 통합 엑셀  통합주문_YYYYMMDD.xlsx
고객이 Blob 에 직접 올리기 어렵다면 Logic Apps(OneDrive/SharePoint '파일 생성 시' → Blob 복사)로 연결.
"""
from __future__ import annotations

import os
from pathlib import Path
from typing import List, Tuple

SUPPORTED = (".csv", ".xlsx", ".xlsm")


class LocalFolder:
    def __init__(self, in_dir: str, out_dir: str):
        self.in_dir, self.out_dir = Path(in_dir), Path(out_dir)

    def list_inputs(self) -> List[Tuple[str, bytes]]:
        files = sorted(p for p in self.in_dir.iterdir()
                       if p.suffix.lower() in SUPPORTED and not p.name.startswith(("~$", ".")))
        return [(p.name, p.read_bytes()) for p in files]

    def save_output(self, name: str, data: bytes) -> str:
        self.out_dir.mkdir(parents=True, exist_ok=True)
        path = self.out_dir / name
        if self.in_dir.resolve() == self.out_dir.resolve():
            raise ValueError("입력 폴더와 출력 폴더가 같으면 원본을 덮어쓸 위험이 있어 중단")
        path.write_bytes(data)
        return str(path)


class BlobFolder:
    """azure-storage-blob 필요. 연결 문자열은 앱 설정(AzureWebJobsStorage 또는 ORDERS_STORAGE)."""

    def __init__(self, conn_str: str, in_container: str = "orders-in", out_container: str = "orders-out",
                 prefix: str = ""):
        from azure.storage.blob import BlobServiceClient  # 지연 import (로컬 테스트엔 불필요)
        self.svc = BlobServiceClient.from_connection_string(conn_str)
        self.cin = self.svc.get_container_client(in_container)
        self.cout = self.svc.get_container_client(out_container)
        self.prefix = prefix
        try:
            self.cout.create_container()
        except Exception:
            pass  # 이미 있음

    def list_inputs(self) -> List[Tuple[str, bytes]]:
        out = []
        for b in self.cin.list_blobs(name_starts_with=self.prefix or None):
            name = b.name
            base = name.split("/")[-1]
            if base.lower().endswith(SUPPORTED) and not base.startswith(("~$", ".")):
                out.append((name, self.cin.download_blob(name).readall()))
        return sorted(out)

    def save_output(self, name: str, data: bytes) -> str:
        from azure.storage.blob import ContentSettings
        self.cout.upload_blob(name, data, overwrite=True, content_settings=ContentSettings(
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
        return f"{self.cout.url}/{name}"


def from_env():
    """앱 설정으로 저장소 선택. ORDERS_SOURCE=local|blob"""
    mode = os.environ.get("ORDERS_SOURCE", "blob").lower()
    if mode == "local":
        return LocalFolder(os.environ.get("ORDERS_IN_DIR", "samples"), os.environ.get("ORDERS_OUT_DIR", "out"))
    conn = os.environ.get("ORDERS_STORAGE") or os.environ["AzureWebJobsStorage"]
    return BlobFolder(conn, os.environ.get("ORDERS_IN_CONTAINER", "orders-in"),
                      os.environ.get("ORDERS_OUT_CONTAINER", "orders-out"),
                      os.environ.get("ORDERS_IN_PREFIX", ""))
