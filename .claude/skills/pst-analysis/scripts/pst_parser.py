#!/usr/bin/env python3
"""
PST (Personal Storage Table) 파일 분석 도구

Microsoft Outlook PST 파일을 파싱하여 이메일, 연락처, 일정, 첨부파일 등을 추출하고 분석합니다.

사용법:
    python3 pst_parser.py <command> <pst_file> [options]

Commands:
    info        - PST 파일 기본 정보 표시
    folders     - 폴더 구조 표시
    list        - 이메일 목록 표시
    read        - 특정 이메일 내용 표시
    search      - 이메일 검색
    attachments - 첨부파일 추출
    report      - 종합 분석 리포트 생성
"""

import argparse
import json
import os
import subprocess
import sys
import tempfile
import email
import re
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

# pypff 라이브러리 사용 가능 여부
try:
    import pypff
    HAS_PYPFF = True
except ImportError:
    HAS_PYPFF = False

# readpst 명령어 사용 가능 여부
HAS_READPST = subprocess.run(
    ["which", "readpst"], capture_output=True
).returncode == 0


def check_dependencies():
    """사용 가능한 PST 파싱 도구를 확인합니다."""
    if not HAS_PYPFF and not HAS_READPST:
        print("오류: PST 파일을 파싱할 도구가 없습니다.", file=sys.stderr)
        print("다음 중 하나를 설치하세요:", file=sys.stderr)
        print("  pip install pypff", file=sys.stderr)
        print("  apt-get install pst-utils", file=sys.stderr)
        sys.exit(1)


def format_size(size_bytes):
    """바이트를 사람이 읽기 쉬운 형식으로 변환합니다."""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    elif size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    elif size_bytes < 1024 * 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.1f} MB"
    else:
        return f"{size_bytes / (1024 * 1024 * 1024):.1f} GB"


class PypffParser:
    """pypff 라이브러리를 사용한 PST 파서"""

    def __init__(self, pst_path):
        self.pst_path = pst_path
        self.pst = pypff.file()
        self.pst.open(pst_path)
        self.root = self.pst.get_root_folder()

    def close(self):
        self.pst.close()

    def get_info(self):
        """PST 파일 기본 정보를 반환합니다."""
        file_stat = os.stat(self.pst_path)
        info = {
            "파일명": os.path.basename(self.pst_path),
            "파일경로": os.path.abspath(self.pst_path),
            "파일크기": format_size(file_stat.st_size),
            "파일크기(bytes)": file_stat.st_size,
            "수정일시": datetime.fromtimestamp(file_stat.st_mtime).isoformat(),
        }
        # 전체 메시지 수 카운트
        total = self._count_messages(self.root)
        info["총 메시지 수"] = total
        return info

    def _count_messages(self, folder):
        """폴더 내 메시지 수를 재귀적으로 카운트합니다."""
        count = folder.get_number_of_sub_messages()
        for i in range(folder.get_number_of_sub_folders()):
            count += self._count_messages(folder.get_sub_folder(i))
        return count

    def get_folders(self, folder=None, depth=0):
        """폴더 구조를 반환합니다."""
        if folder is None:
            folder = self.root
        result = []
        for i in range(folder.get_number_of_sub_folders()):
            sub = folder.get_sub_folder(i)
            name = sub.get_name() or "(이름없음)"
            msg_count = sub.get_number_of_sub_messages()
            result.append({
                "이름": name,
                "깊이": depth,
                "메시지수": msg_count,
            })
            result.extend(self.get_folders(sub, depth + 1))
        return result

    def get_messages(self, folder=None, folder_name=None, limit=None):
        """이메일 목록을 반환합니다."""
        if folder is None:
            folder = self.root

        messages = []
        self._collect_messages(folder, messages, folder_name)

        if limit:
            messages = messages[:limit]
        return messages

    def _collect_messages(self, folder, messages, target_folder=None):
        """재귀적으로 메시지를 수집합니다."""
        folder_name = folder.get_name() or "(루트)"

        if target_folder and folder_name != target_folder:
            for i in range(folder.get_number_of_sub_folders()):
                self._collect_messages(folder.get_sub_folder(i), messages, target_folder)
            return

        for i in range(folder.get_number_of_sub_messages()):
            msg = folder.get_sub_message(i)
            messages.append({
                "인덱스": len(messages),
                "폴더": folder_name,
                "제목": msg.get_subject() or "(제목없음)",
                "발신자": msg.get_sender_name() or "(알수없음)",
                "날짜": self._get_message_date(msg),
                "_message": msg,
            })

        if not target_folder:
            for i in range(folder.get_number_of_sub_folders()):
                self._collect_messages(folder.get_sub_folder(i), messages, target_folder)

    def _get_message_date(self, msg):
        """메시지의 날짜를 추출합니다."""
        try:
            dt = msg.get_delivery_time()
            if dt:
                return dt.isoformat()
        except Exception:
            pass
        return "(날짜없음)"

    def read_message(self, index):
        """특정 인덱스의 메시지 상세 내용을 반환합니다."""
        messages = self.get_messages()
        if index < 0 or index >= len(messages):
            return {"오류": f"인덱스 {index}는 범위 밖입니다 (0~{len(messages)-1})"}

        msg_info = messages[index]
        msg = msg_info["_message"]

        result = {
            "인덱스": index,
            "폴더": msg_info["폴더"],
            "제목": msg.get_subject() or "(제목없음)",
            "발신자": msg.get_sender_name() or "(알수없음)",
            "날짜": msg_info["날짜"],
            "본문(텍스트)": "",
            "본문(HTML)": "",
            "첨부파일수": msg.get_number_of_attachments(),
            "첨부파일목록": [],
        }

        try:
            body = msg.get_plain_text_body()
            if body:
                result["본문(텍스트)"] = body.decode("utf-8", errors="replace")
        except Exception:
            pass

        try:
            html = msg.get_html_body()
            if html:
                result["본문(HTML)"] = html.decode("utf-8", errors="replace")
        except Exception:
            pass

        for j in range(msg.get_number_of_attachments()):
            att = msg.get_attachment(j)
            att_name = att.get_name() or f"attachment_{j}"
            try:
                att_size = att.get_size()
            except Exception:
                att_size = 0
            result["첨부파일목록"].append({
                "파일명": att_name,
                "크기": format_size(att_size),
            })

        return result

    def search_messages(self, query, case_sensitive=False):
        """이메일 제목/본문에서 키워드를 검색합니다."""
        messages = self.get_messages()
        results = []

        for msg_info in messages:
            msg = msg_info["_message"]
            subject = msg.get_subject() or ""
            body_text = ""
            try:
                body = msg.get_plain_text_body()
                if body:
                    body_text = body.decode("utf-8", errors="replace")
            except Exception:
                pass

            search_text = f"{subject} {body_text}"
            q = query if case_sensitive else query.lower()
            s = search_text if case_sensitive else search_text.lower()

            if q in s:
                # 매칭 컨텍스트 추출
                idx = s.find(q)
                start = max(0, idx - 50)
                end = min(len(search_text), idx + len(q) + 50)
                context = search_text[start:end].replace("\n", " ").strip()

                results.append({
                    "인덱스": msg_info["인덱스"],
                    "폴더": msg_info["폴더"],
                    "제목": msg_info["제목"],
                    "발신자": msg_info["발신자"],
                    "날짜": msg_info["날짜"],
                    "매칭컨텍스트": f"...{context}...",
                })

        return results

    def extract_attachments(self, output_dir):
        """모든 첨부파일을 추출합니다."""
        os.makedirs(output_dir, exist_ok=True)
        messages = self.get_messages()
        extracted = []

        for msg_info in messages:
            msg = msg_info["_message"]
            for j in range(msg.get_number_of_attachments()):
                att = msg.get_attachment(j)
                att_name = att.get_name() or f"attachment_{msg_info['인덱스']}_{j}"

                # 파일명 충돌 방지
                out_path = os.path.join(output_dir, att_name)
                counter = 1
                base, ext = os.path.splitext(att_name)
                while os.path.exists(out_path):
                    out_path = os.path.join(output_dir, f"{base}_{counter}{ext}")
                    counter += 1

                try:
                    data = att.read_buffer(att.get_size())
                    with open(out_path, "wb") as f:
                        f.write(data)
                    extracted.append({
                        "이메일제목": msg_info["제목"],
                        "파일명": os.path.basename(out_path),
                        "크기": format_size(att.get_size()),
                        "저장경로": out_path,
                    })
                except Exception as e:
                    extracted.append({
                        "이메일제목": msg_info["제목"],
                        "파일명": att_name,
                        "오류": str(e),
                    })

        return extracted

    def generate_report(self):
        """종합 분석 리포트를 생성합니다."""
        info = self.get_info()
        folders = self.get_folders()
        messages = self.get_messages()

        # 날짜 파싱
        dates = []
        senders = Counter()
        attachment_count = 0
        attachment_types = Counter()
        total_attachment_size = 0

        for msg_info in messages:
            # 발신자 통계
            senders[msg_info["발신자"]] += 1

            # 날짜 파싱
            date_str = msg_info["날짜"]
            if date_str != "(날짜없음)":
                try:
                    dt = datetime.fromisoformat(date_str.replace("Z", "+00:00"))
                    dates.append(dt)
                except Exception:
                    pass

            # 첨부파일 통계
            msg = msg_info["_message"]
            num_att = msg.get_number_of_attachments()
            attachment_count += num_att
            for j in range(num_att):
                att = msg.get_attachment(j)
                att_name = att.get_name() or "unknown"
                ext = os.path.splitext(att_name)[1].lower() or "(확장자없음)"
                attachment_types[ext] += 1
                try:
                    total_attachment_size += att.get_size()
                except Exception:
                    pass

        report = {
            "파일정보": info,
            "폴더구조": folders,
            "통계": {
                "총이메일수": len(messages),
                "폴더수": len(folders),
            },
        }

        if dates:
            dates.sort()
            report["통계"]["최초이메일"] = dates[0].isoformat()
            report["통계"]["최신이메일"] = dates[-1].isoformat()

            # 월별 통계
            monthly = Counter()
            for d in dates:
                monthly[d.strftime("%Y-%m")] += 1
            report["월별통계"] = dict(sorted(monthly.items()))

        # 상위 발신자
        report["상위발신자"] = [
            {"발신자": sender, "이메일수": count}
            for sender, count in senders.most_common(20)
        ]

        # 첨부파일 통계
        report["첨부파일통계"] = {
            "총첨부파일수": attachment_count,
            "총크기": format_size(total_attachment_size),
            "파일유형별": dict(attachment_types.most_common(20)),
        }

        return report


class ReadpstParser:
    """readpst 명령어를 사용한 PST 파서 (pypff 없을 때 폴백)"""

    def __init__(self, pst_path):
        self.pst_path = pst_path
        self.temp_dir = tempfile.mkdtemp(prefix="pst_analysis_")
        self._extracted = False
        self._messages = []

    def close(self):
        """임시 파일을 정리합니다."""
        import shutil
        if os.path.exists(self.temp_dir):
            shutil.rmtree(self.temp_dir)

    def _extract(self):
        """readpst로 PST 파일을 추출합니다."""
        if self._extracted:
            return

        result = subprocess.run(
            ["readpst", "-e", "-o", self.temp_dir, self.pst_path],
            capture_output=True, text=True
        )
        if result.returncode != 0:
            print(f"readpst 오류: {result.stderr}", file=sys.stderr)

        self._extracted = True
        self._parse_extracted()

    def _parse_extracted(self):
        """추출된 이메일 파일들을 파싱합니다."""
        self._messages = []
        idx = 0

        for root, dirs, files in os.walk(self.temp_dir):
            folder_name = os.path.relpath(root, self.temp_dir)
            if folder_name == ".":
                folder_name = "(루트)"

            for fname in sorted(files):
                fpath = os.path.join(root, fname)
                if fname.endswith(".eml"):
                    try:
                        with open(fpath, "rb") as f:
                            msg = email.message_from_bytes(f.read())
                        self._messages.append({
                            "인덱스": idx,
                            "폴더": folder_name,
                            "제목": msg.get("Subject", "(제목없음)"),
                            "발신자": msg.get("From", "(알수없음)"),
                            "수신자": msg.get("To", ""),
                            "날짜": msg.get("Date", "(날짜없음)"),
                            "_path": fpath,
                            "_email": msg,
                        })
                        idx += 1
                    except Exception:
                        pass

    def get_info(self):
        """PST 파일 기본 정보를 반환합니다."""
        self._extract()
        file_stat = os.stat(self.pst_path)
        return {
            "파일명": os.path.basename(self.pst_path),
            "파일경로": os.path.abspath(self.pst_path),
            "파일크기": format_size(file_stat.st_size),
            "파일크기(bytes)": file_stat.st_size,
            "수정일시": datetime.fromtimestamp(file_stat.st_mtime).isoformat(),
            "총 메시지 수": len(self._messages),
        }

    def get_folders(self):
        """폴더 구조를 반환합니다."""
        self._extract()
        folder_counts = Counter()
        for msg in self._messages:
            folder_counts[msg["폴더"]] += 1

        result = []
        for folder_name, count in sorted(folder_counts.items()):
            depth = folder_name.count(os.sep)
            result.append({
                "이름": folder_name,
                "깊이": depth,
                "메시지수": count,
            })
        return result

    def get_messages(self, folder_name=None, limit=None):
        """이메일 목록을 반환합니다."""
        self._extract()
        messages = self._messages

        if folder_name:
            messages = [m for m in messages if m["폴더"] == folder_name]

        if limit:
            messages = messages[:limit]

        return messages

    def read_message(self, index):
        """특정 인덱스의 메시지 상세 내용을 반환합니다."""
        self._extract()
        if index < 0 or index >= len(self._messages):
            return {"오류": f"인덱스 {index}는 범위 밖입니다 (0~{len(self._messages)-1})"}

        msg_info = self._messages[index]
        msg = msg_info["_email"]

        result = {
            "인덱스": index,
            "폴더": msg_info["폴더"],
            "제목": msg_info["제목"],
            "발신자": msg_info["발신자"],
            "수신자": msg_info.get("수신자", ""),
            "날짜": msg_info["날짜"],
            "본문(텍스트)": "",
            "본문(HTML)": "",
            "첨부파일목록": [],
        }

        # 본문 추출
        if msg.is_multipart():
            for part in msg.walk():
                content_type = part.get_content_type()
                disposition = str(part.get("Content-Disposition", ""))

                if "attachment" in disposition:
                    filename = part.get_filename() or "unknown"
                    result["첨부파일목록"].append({
                        "파일명": filename,
                        "크기": format_size(len(part.get_payload(decode=True) or b"")),
                    })
                elif content_type == "text/plain":
                    payload = part.get_payload(decode=True)
                    if payload:
                        result["본문(텍스트)"] = payload.decode("utf-8", errors="replace")
                elif content_type == "text/html":
                    payload = part.get_payload(decode=True)
                    if payload:
                        result["본문(HTML)"] = payload.decode("utf-8", errors="replace")
        else:
            payload = msg.get_payload(decode=True)
            if payload:
                result["본문(텍스트)"] = payload.decode("utf-8", errors="replace")

        result["첨부파일수"] = len(result["첨부파일목록"])
        return result

    def search_messages(self, query, case_sensitive=False):
        """이메일 제목/본문에서 키워드를 검색합니다."""
        self._extract()
        results = []

        for msg_info in self._messages:
            msg = msg_info["_email"]
            subject = msg_info["제목"] or ""

            # 본문 추출
            body_text = ""
            if msg.is_multipart():
                for part in msg.walk():
                    if part.get_content_type() == "text/plain":
                        payload = part.get_payload(decode=True)
                        if payload:
                            body_text = payload.decode("utf-8", errors="replace")
                            break
            else:
                payload = msg.get_payload(decode=True)
                if payload:
                    body_text = payload.decode("utf-8", errors="replace")

            search_text = f"{subject} {body_text}"
            q = query if case_sensitive else query.lower()
            s = search_text if case_sensitive else search_text.lower()

            if q in s:
                idx = s.find(q)
                start = max(0, idx - 50)
                end = min(len(search_text), idx + len(q) + 50)
                context = search_text[start:end].replace("\n", " ").strip()

                results.append({
                    "인덱스": msg_info["인덱스"],
                    "폴더": msg_info["폴더"],
                    "제목": msg_info["제목"],
                    "발신자": msg_info["발신자"],
                    "날짜": msg_info["날짜"],
                    "매칭컨텍스트": f"...{context}...",
                })

        return results

    def extract_attachments(self, output_dir):
        """모든 첨부파일을 추출합니다."""
        self._extract()
        os.makedirs(output_dir, exist_ok=True)
        extracted = []

        for msg_info in self._messages:
            msg = msg_info["_email"]
            if not msg.is_multipart():
                continue

            for part in msg.walk():
                disposition = str(part.get("Content-Disposition", ""))
                if "attachment" not in disposition:
                    continue

                filename = part.get_filename() or f"attachment_{msg_info['인덱스']}"
                out_path = os.path.join(output_dir, filename)
                counter = 1
                base, ext = os.path.splitext(filename)
                while os.path.exists(out_path):
                    out_path = os.path.join(output_dir, f"{base}_{counter}{ext}")
                    counter += 1

                try:
                    data = part.get_payload(decode=True)
                    if data:
                        with open(out_path, "wb") as f:
                            f.write(data)
                        extracted.append({
                            "이메일제목": msg_info["제목"],
                            "파일명": os.path.basename(out_path),
                            "크기": format_size(len(data)),
                            "저장경로": out_path,
                        })
                except Exception as e:
                    extracted.append({
                        "이메일제목": msg_info["제목"],
                        "파일명": filename,
                        "오류": str(e),
                    })

        return extracted

    def generate_report(self):
        """종합 분석 리포트를 생성합니다."""
        info = self.get_info()
        folders = self.get_folders()
        messages = self.get_messages()

        senders = Counter()
        dates = []
        attachment_count = 0
        attachment_types = Counter()
        total_attachment_size = 0

        for msg_info in messages:
            senders[msg_info["발신자"]] += 1

            # 날짜 파싱
            date_str = msg_info["날짜"]
            if date_str and date_str != "(날짜없음)":
                try:
                    dt = email.utils.parsedate_to_datetime(date_str)
                    dates.append(dt)
                except Exception:
                    pass

            # 첨부파일 통계
            msg = msg_info["_email"]
            if msg.is_multipart():
                for part in msg.walk():
                    disposition = str(part.get("Content-Disposition", ""))
                    if "attachment" in disposition:
                        attachment_count += 1
                        filename = part.get_filename() or "unknown"
                        ext = os.path.splitext(filename)[1].lower() or "(확장자없음)"
                        attachment_types[ext] += 1
                        data = part.get_payload(decode=True)
                        if data:
                            total_attachment_size += len(data)

        report = {
            "파일정보": info,
            "폴더구조": folders,
            "통계": {
                "총이메일수": len(messages),
                "폴더수": len(folders),
            },
        }

        if dates:
            dates.sort()
            report["통계"]["최초이메일"] = dates[0].isoformat()
            report["통계"]["최신이메일"] = dates[-1].isoformat()

            monthly = Counter()
            for d in dates:
                monthly[d.strftime("%Y-%m")] += 1
            report["월별통계"] = dict(sorted(monthly.items()))

        report["상위발신자"] = [
            {"발신자": sender, "이메일수": count}
            for sender, count in senders.most_common(20)
        ]

        report["첨부파일통계"] = {
            "총첨부파일수": attachment_count,
            "총크기": format_size(total_attachment_size),
            "파일유형별": dict(attachment_types.most_common(20)),
        }

        return report


def get_parser(pst_path):
    """사용 가능한 파서를 반환합니다."""
    if HAS_PYPFF:
        return PypffParser(pst_path)
    elif HAS_READPST:
        return ReadpstParser(pst_path)
    else:
        print("오류: PST 파싱 도구를 찾을 수 없습니다.", file=sys.stderr)
        print("  pip install pypff  또는  apt-get install pst-utils", file=sys.stderr)
        sys.exit(1)


def print_json(data):
    """데이터를 보기 좋은 JSON으로 출력합니다."""
    # _message, _email, _path 같은 내부 필드 제거
    def clean(obj):
        if isinstance(obj, dict):
            return {k: clean(v) for k, v in obj.items() if not k.startswith("_")}
        elif isinstance(obj, list):
            return [clean(item) for item in obj]
        return obj

    print(json.dumps(clean(data), ensure_ascii=False, indent=2, default=str))


def main():
    parser = argparse.ArgumentParser(description="PST 파일 분석 도구")
    parser.add_argument("command", choices=["info", "folders", "list", "read", "search", "attachments", "report"],
                        help="실행할 명령")
    parser.add_argument("pst_file", help="PST 파일 경로")
    parser.add_argument("--index", type=int, default=0, help="이메일 인덱스 (read 명령)")
    parser.add_argument("--query", "-q", type=str, help="검색어 (search 명령)")
    parser.add_argument("--folder", type=str, help="특정 폴더 필터")
    parser.add_argument("--limit", type=int, help="최대 표시 수")
    parser.add_argument("--output-dir", type=str, default="./pst_attachments", help="첨부파일 추출 디렉토리")
    parser.add_argument("--case-sensitive", action="store_true", help="대소문자 구분 검색")

    args = parser.parse_args()

    # PST 파일 존재 확인
    if not os.path.isfile(args.pst_file):
        print(f"오류: 파일을 찾을 수 없습니다: {args.pst_file}", file=sys.stderr)
        sys.exit(1)

    check_dependencies()

    pst_parser = get_parser(args.pst_file)

    try:
        if args.command == "info":
            result = pst_parser.get_info()
            print_json(result)

        elif args.command == "folders":
            folders = pst_parser.get_folders()
            print_json(folders)

        elif args.command == "list":
            if HAS_PYPFF:
                messages = pst_parser.get_messages(folder_name=args.folder, limit=args.limit)
            else:
                messages = pst_parser.get_messages(folder_name=args.folder, limit=args.limit)
            print_json(messages)

        elif args.command == "read":
            result = pst_parser.read_message(args.index)
            print_json(result)

        elif args.command == "search":
            if not args.query:
                print("오류: --query 옵션이 필요합니다.", file=sys.stderr)
                sys.exit(1)
            results = pst_parser.search_messages(args.query, args.case_sensitive)
            print(f"검색 결과: {len(results)}건")
            print_json(results)

        elif args.command == "attachments":
            extracted = pst_parser.extract_attachments(args.output_dir)
            print(f"추출된 첨부파일: {len(extracted)}개")
            print(f"저장 위치: {os.path.abspath(args.output_dir)}")
            print_json(extracted)

        elif args.command == "report":
            report = pst_parser.generate_report()
            print_json(report)

    finally:
        pst_parser.close()


if __name__ == "__main__":
    main()
