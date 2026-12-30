# local-draft

공모전 신청서나 기획서 양식(**docx, hwpx**)의 초안을 **내 로컬 모델**이 쓰게 하고, Claude는 요점 정리와 문제 있는 칸만 맡는 Claude Code 플러그인입니다. Claude 토큰을 아끼면서 양식의 모양은 그대로 둡니다.

> **EN**: A Claude Code plugin that fills Korean docx/hwpx forms with your own local LLM (Ollama, llama.cpp, or any OpenAI-compatible server that supports JSON schema output). Claude only writes a short memo and reviews flagged cells. Prompts and output are in Korean; source material can be in English.

## 설치

Claude Code에서 두 줄을 입력합니다.

```
/plugin marketplace add wooclik/local-draft
/plugin install local-draft@local-draft
```

파이썬 3.9 이상만 있으면 되고, 따로 설치할 패키지는 없습니다. macOS에서 시험했습니다.

## 모델 준비

플러그인에는 모델이 들어 있지 않습니다. 모델 서버를 하나 켜고 Claude에게 "local-draft 설정해 줘, Ollama에 gemma4:31b 있어"처럼 말하면 됩니다.

**Ollama를 쓴다면 문맥 길이를 꼭 늘려야 합니다.** 기본값이 짧으면 긴 자료를 잘라 읽습니다. 잘린 것이 보이면 플러그인이 멈추고 알려 줍니다.

```bash
OLLAMA_CONTEXT_LENGTH=32768 ollama serve
```

- 시험한 모델은 Gemma 4 31B(4bit, 약 19GB)입니다. 이 크기를 권합니다.
- 1.7B 모델로도 연결은 되지만 글이 어색해 쓰기 어렵습니다. 그 사이 크기는 시험하지 않았습니다.
- GPU 서버가 따로 있으면 필요할 때만 켜고 끌 수 있습니다: `setup --ssh 호스트 --start 'exec llama-server ...'`

## 쓰는 법

> 이 양식(신청서.hwpx)을 로컬 모델로 채워 줘. 자료는 보고서.docx랑 README.md야.

Claude가 양식을 살펴보고, 요점을 물어 메모를 만들고, 로컬 모델로 초안을 채운 뒤 문제 있는 칸을 알려 줍니다.

## 작동 방식

1. 코드가 양식에서 제목 아래의 빈칸, 네모 칸, 표를 찾습니다. 이미 적힌 글은 건드리지 않습니다.
2. 모델은 자료의 **줄 번호만** 고르고 원문은 코드가 옮깁니다. 그래서 근거 문장을 지어낼 수 없습니다.
3. 그 근거만 보고 항목마다 3번 씁니다. 표는 앞줄을 보며 한 줄씩 씁니다.
4. 근거에 없는 수치와 이름은 코드가, 근거와 어긋나는 문장은 모델이 찾아 문제가 가장 적은 글을 고릅니다.
5. 문서에 넣고 문제가 남은 칸만 Claude에게 알립니다.

자료와 초안은 내가 정한 모델 서버로만 보냅니다. 다만 Claude가 쓴 메모와 알림에 나온 문장은 Claude 대화에 남습니다.

## 얼마나 아끼나

같은 자료로 Claude가 글을 전부 쓰는 경우와 비교한 추정값입니다.

| | 28칸 양식 | 14칸 양식 |
|---|---:|---:|
| Claude 출력 토큰 | 74% 감소 | 44% 감소 |
| 가격 (Claude가 완성본을 읽는 비용 포함) | 59% 감소 | 18% 감소 |

초기 버전의 결과를 Gemma tokenizer로 센 값이며, 실제 Claude 사용량을 재서 비교한 것은 아닙니다. 생각하는 토큰과 초안을 고치는 비용은 뺐으므로 많이 고칠수록 덜 아낍니다. 짧은 양식은 Claude가 바로 쓰는 편이 간단합니다.

## 한계

- **뜻이 틀린 문장을 다 찾지 못합니다. 제출 전에 반드시 끝까지 읽으세요.**
- 생성형 AI 사용을 제한하거나 밝히게 하는 공모전이 있습니다. 요강을 먼저 확인하세요.
- hwp와 pdf는 안 됩니다. 한글에서 "다른 이름으로 저장 > HWPX"로 바꾸면 됩니다.
- 제목이 `1.`, `가.`, `1)`, `□`, `제1장` 같은 기호나 워드 제목 스타일로 되어 있어야 찾습니다.
- 성명, 연락처, 소속 같은 칸은 모델이 쓰지 않습니다.
- 자료는 합쳐 30,000자까지입니다.

## 명령으로 쓰기

```bash
python3 skills/local-draft/scripts/draft.py --help
python3 skills/local-draft/scripts/draft.py test     # 모델 없이 자체 점검
```

## 라이선스

MIT
