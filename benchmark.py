#!/usr/bin/env python3
"""
benchmark.py

複数回ジョブを投入し、処理時間とステータスを計測して CSV/JSON に保存するスクリプト。
Azure/Gemini の詳細なタイミングがログに出力されている場合は --log-file オプションで抽出する。
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import time
from dataclasses import dataclass, asdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import requests


@dataclass
class JobSnapshot:
    timestamp_utc: str
    status: str
    detail: Optional[str]
    stage: Optional[str]
    processed_chunks: Optional[int]
    total_chunks: Optional[int]


@dataclass
class RunResult:
    run_index: int
    job_id: str
    pdf_path: str
    submit_utc: str
    started_at: float
    ended_at: float
    total_seconds: float
    status: str
    detail: Optional[str]
    result_files: int
    error: Optional[str]
    snapshots: List[JobSnapshot]
    timings: List[Dict[str, Any]]


class BenchmarkRunner:
    def __init__(
        self,
        server_url: str,
        pdf_path: Path,
        runs: int,
        output_dir: Path,
        poll_interval: float,
        timeout: float,
        document_type: Optional[str],
        date_format: str,
        log_file: Optional[Path],
    ) -> None:
        self.server_url = server_url.rstrip("/")
        self.pdf_path = pdf_path
        self.runs = runs
        self.output_dir = output_dir
        self.poll_interval = poll_interval
        self.timeout = timeout
        self.document_type = document_type
        self.date_format = date_format
        self.log_file = log_file

    def run(self) -> List[RunResult]:
        results: List[RunResult] = []
        self.output_dir.mkdir(parents=True, exist_ok=True)

        for run_idx in range(1, self.runs + 1):
            print(f"[RUN {run_idx}] submitting job…")
            job_id = self._submit_job()
            snapshots, started_at, ended_at, final_payload = self._poll_job(job_id)
            total_seconds = ended_at - started_at
            print(f"[RUN {run_idx}] job {job_id} finished with status {final_payload.get('status')} in {total_seconds:.2f}s")

            detail = final_payload.get("detail")
            status = final_payload.get("status", "unknown")
            error = None
            result_files_count = 0
            if status == "completed":
                try:
                    result_files = self._fetch_job_result(job_id)
                    result_files_count = len(result_files)
                except requests.HTTPError as exc:
                    error = f"result fetch failed: {exc}"
            else:
                error = detail or "job failed"

            timings = self._extract_timings(job_id, started_at, ended_at)

            result = RunResult(
                run_index=run_idx,
                job_id=job_id,
                pdf_path=str(self.pdf_path),
                submit_utc=datetime.fromtimestamp(started_at, tz=timezone.utc).isoformat(),
                started_at=started_at,
                ended_at=ended_at,
                total_seconds=total_seconds,
                status=status,
                detail=detail,
                result_files=result_files_count,
                error=error,
                snapshots=snapshots,
                timings=timings,
            )
            results.append(result)

        self._write_outputs(results)
        return results

    def _submit_job(self) -> str:
        url = f"{self.server_url}/api/jobs"
        files = {"file": self.pdf_path.open("rb")}
        data = {}
        if self.document_type:
            data["document_type"] = self.document_type
        if self.date_format:
            data["date_format"] = self.date_format
        response = requests.post(url, files=files, data=data, timeout=30)
        response.raise_for_status()
        payload = response.json()
        job_id = payload.get("job_id")
        if not job_id:
            raise RuntimeError(f"Job submission did not return job_id: {payload}")
        return job_id

    def _poll_job(self, job_id: str) -> Tuple[List[JobSnapshot], float, float, Dict[str, Any]]:
        url = f"{self.server_url}/api/jobs/{job_id}"
        snapshots: List[JobSnapshot] = []
        started_at = time.perf_counter()

        while True:
            response = requests.get(url, timeout=30)
            if response.status_code == 404:
                raise RuntimeError(f"Job {job_id} not found")
            response.raise_for_status()
            payload = response.json()

            snapshots.append(
                JobSnapshot(
                    timestamp_utc=datetime.now(timezone.utc).isoformat(),
                    status=payload.get("status", "unknown"),
                    detail=payload.get("detail"),
                    stage=payload.get("stage"),
                    processed_chunks=payload.get("processed_chunks"),
                    total_chunks=payload.get("total_chunks"),
                )
            )

            status = payload.get("status")
            if status in {"completed", "failed"}:
                ended_at = time.perf_counter()
                return snapshots, started_at, ended_at, payload

            elapsed = time.perf_counter() - started_at
            if elapsed > self.timeout:
                raise TimeoutError(f"Job {job_id} exceeded timeout ({self.timeout}s)")

            time.sleep(self.poll_interval)

    def _fetch_job_result(self, job_id: str) -> Dict[str, Any]:
        url = f"{self.server_url}/api/jobs/{job_id}/result"
        response = requests.get(url, timeout=30)
        response.raise_for_status()
        payload = response.json()
        return payload.get("files", {})

    def _extract_timings(self, job_id: str, start_ts: float, end_ts: float) -> List[Dict[str, Any]]:
        if not self.log_file or not self.log_file.exists():
            return []
        pattern = re.compile(
            r"TIMING\|(?P<job>[0-9a-f]+)\|(?P<component>[A-Z_]+)\|(?P<page>\d+)\|(?P<duration_ms>[\d.]+)"
        )
        timings: List[Dict[str, Any]] = []
        for line in self.log_file.read_text().splitlines():
            match = pattern.search(line)
            if not match:
                continue
            if match.group("job") != job_id:
                continue
            timings.append(
                {
                    "component": match.group("component"),
                    "page": int(match.group("page")),
                    "duration_ms": float(match.group("duration_ms")),
                    "raw": line.strip(),
                }
            )
        return timings

    def _write_outputs(self, results: List[RunResult]) -> None:
        summary_path = self.output_dir / "benchmark_summary.csv"
        detail_path = self.output_dir / "benchmark_detail.json"

        with summary_path.open("w", newline="") as csv_file:
            writer = csv.writer(csv_file)
            writer.writerow(
                [
                    "run_index",
                    "job_id",
                    "pdf_path",
                    "status",
                    "detail",
                    "result_files",
                    "error",
                    "total_seconds",
                    "started_at",
                    "ended_at",
                ]
            )
            for result in results:
                writer.writerow(
                    [
                        result.run_index,
                        result.job_id,
                        result.pdf_path,
                        result.status,
                        result.detail or "",
                        result.result_files,
                        result.error or "",
                        f"{result.total_seconds:.4f}",
                        result.started_at,
                        result.ended_at,
                    ]
                )

        with detail_path.open("w") as json_file:
            json.dump([asdict(result) for result in results], json_file, indent=2)

        print(f"wrote {summary_path} and {detail_path}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Benchmark FastAPI OCR pipeline.")
    parser.add_argument("--server-url", default="http://127.0.0.1:8000", help="FastAPI サーバURL")
    parser.add_argument("--pdf", required=True, type=Path, help="計測に使うPDFファイル")
    parser.add_argument("--runs", type=int, default=3, help="実行回数")
    parser.add_argument("--output-dir", type=Path, default=Path("benchmark_results"), help="結果を保存するディレクトリ")
    parser.add_argument("--poll-interval", type=float, default=2.0, help="ジョブ状況のポーリング間隔（秒）")
    parser.add_argument("--timeout", type=float, default=1800.0, help="1ジョブのタイムアウト（秒）")
    parser.add_argument("--document-type", default="transaction_history", help="document_type フォーム値")
    parser.add_argument("--date-format", default="auto", help="date_format フォーム値")
    parser.add_argument("--log-file", type=Path, help="TIMING ログを含むファイル（任意）")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    runner = BenchmarkRunner(
        server_url=args.server_url,
        pdf_path=args.pdf,
        runs=args.runs,
        output_dir=args.output_dir,
        poll_interval=args.poll_interval,
        timeout=args.timeout,
        document_type=args.document_type,
        date_format=args.date_format,
        log_file=args.log_file,
    )
    runner.run()


if __name__ == "__main__":
    main()
