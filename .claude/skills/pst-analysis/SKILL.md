---
name: pst-analysis
description: PST(Outlook Personal Storage Table) 파일을 분석합니다. 사용자가 PST 파일 분석, 이메일 추출, 첨부파일 추출, 메일 검색, PST 메타데이터 조회를 요청할 때 사용합니다.
argument-hint: <pst-file-path> [--extract-attachments] [--search "keyword"]
---

# PST 파일 분석 스킬

Microsoft Outlook PST(Personal Storage Table) 파일을 파싱하여 이메일, 연락처, 일정, 첨부파일 등을 분석합니다.

## 사전 준비

분석을 시작하기 전에 필요한 도구가 설치되어 있는지 확인하고, 없으면 설치합니다.

```bash
# Python pypff(libpff) 및 readpst 설치 확인
which readpst || (apt-get update && apt-get install -y pst-utils)
pip install pypff 2>/dev/null || pip install libpff-python 2>/dev/null || true
pip install extract-msg 2>/dev/null || true
```

분석에 사용할 헬퍼 스크립트가 프로젝트에 포함되어 있습니다:
- `.claude/skills/pst-analysis/scripts/pst_parser.py` — PST 파일 파싱 및 분석 핵심 스크립트

## 워크플로우

할 일 목록(todo list)을 만들고 각 단계를 순서대로 수행하세요.

### 1. PST 파일 확인

사용자가 제공한 PST 파일 경로를 확인합니다.

```bash
# 파일 존재 여부 및 크기 확인
ls -lh "$ARGUMENTS"
file "$ARGUMENTS"
```

파일이 존재하지 않거나 PST 형식이 아닌 경우 사용자에게 알려주세요.

### 2. PST 메타데이터 추출

PST 파일의 기본 정보를 추출합니다.

```bash
# readpst를 이용한 기본 정보 확인
readpst -d "$ARGUMENTS" 2>&1 | head -50
```

또는 헬퍼 스크립트를 사용합니다:

```bash
python3 .claude/skills/pst-analysis/scripts/pst_parser.py info "$ARGUMENTS"
```

### 3. 폴더 구조 분석

PST 파일 내부의 폴더 구조(받은편지함, 보낸편지함, 지운편지함 등)를 파악합니다.

```bash
python3 .claude/skills/pst-analysis/scripts/pst_parser.py folders "$ARGUMENTS"
```

### 4. 이메일 목록 추출

각 폴더의 이메일 목록을 추출하고 요약합니다.

```bash
# 전체 이메일 목록 (발신자, 수신자, 제목, 날짜)
python3 .claude/skills/pst-analysis/scripts/pst_parser.py list "$ARGUMENTS"
```

옵션:
- `--folder "받은 편지함"` : 특정 폴더만 조회
- `--limit 100` : 최대 표시 수 제한
- `--sort date` : 날짜순 정렬

### 5. 이메일 내용 분석

특정 이메일의 상세 내용을 확인합니다.

```bash
# 인덱스 번호로 특정 이메일 조회
python3 .claude/skills/pst-analysis/scripts/pst_parser.py read "$ARGUMENTS" --index 0
```

### 6. 키워드 검색

이메일 제목/본문에서 키워드를 검색합니다.

```bash
python3 .claude/skills/pst-analysis/scripts/pst_parser.py search "$ARGUMENTS" --query "검색어"
```

### 7. 첨부파일 추출

이메일에 포함된 첨부파일을 추출합니다.

```bash
# 모든 첨부파일을 지정 디렉토리에 추출
python3 .claude/skills/pst-analysis/scripts/pst_parser.py attachments "$ARGUMENTS" --output-dir ./pst_attachments

# readpst를 이용한 전체 추출 (대안)
mkdir -p ./pst_output && readpst -o ./pst_output -e "$ARGUMENTS"
```

### 8. 통계 및 요약 리포트 생성

분석 결과를 요약합니다.

```bash
python3 .claude/skills/pst-analysis/scripts/pst_parser.py report "$ARGUMENTS"
```

리포트에 포함되는 항목:
- 총 이메일 수
- 폴더별 이메일 수
- 날짜 범위 (최초/최신 이메일)
- 상위 발신자/수신자
- 첨부파일 통계 (개수, 총 크기, 파일 유형별 분류)
- 이메일 빈도 분석 (월별/연도별)

## 사용자 요청별 대응

### "PST 파일 분석해줘"
→ 단계 1~4, 8 실행 (기본 분석 + 요약 리포트)

### "이메일 검색해줘"
→ 단계 1, 6 실행

### "첨부파일 추출해줘"
→ 단계 1, 7 실행

### "특정 이메일 내용 보여줘"
→ 단계 1, 4, 5 실행

### 인자 없이 호출된 경우
→ 사용자에게 PST 파일 경로를 요청하세요.

## readpst 대체 방법

`readpst`를 사용할 수 없는 환경에서는 Python 스크립트만으로 분석을 수행합니다.
헬퍼 스크립트(`pst_parser.py`)는 `pypff` 라이브러리가 없는 경우에도 `readpst` 명령어를 폴백으로 사용하도록 설계되어 있습니다.

둘 다 사용할 수 없는 경우:
1. `pip install pypff` 또는 `apt-get install pst-utils` 설치를 시도
2. 그래도 실패하면 사용자에게 환경 제약을 설명하고 대안을 제시

## 결과 출력

분석이 완료되면 사용자에게 다음 형식으로 결과를 제공하세요:

```
## PST 파일 분석 결과

**파일**: [파일명]
**크기**: [파일 크기]
**총 이메일 수**: [N]건
**날짜 범위**: [시작일] ~ [종료일]

### 폴더 구조
| 폴더명 | 이메일 수 |
|--------|----------|
| 받은편지함 | N |
| 보낸편지함 | N |
| ... | ... |

### 상위 발신자 (Top 10)
| 발신자 | 이메일 수 |
|--------|----------|
| ... | ... |

### 첨부파일 요약
- 총 첨부파일: N개
- 총 크기: X MB
- 주요 파일 유형: PDF(N), DOCX(N), XLSX(N), ...
```
