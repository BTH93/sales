from datetime import date

SYSTEM_ROLE = "한솔제지의 회계정보팀 담당자"
MAIL_FIRST_SENTENCE = "안녕하세요. 회계정보팀 배태휘 책임입니다."
MAIL_SUBJECT_PREFIX = "[요청] 미회수채권 및 선수금 확인 요청"


def generate_mail(
    manager_data: dict,
    api_key: str,
    model: str = "gpt-4o",
    signature: str = "",
    base_date: date | None = None,
) -> dict:
    from openai import OpenAI

    if base_date is None:
        base_date = date.today()

    client = OpenAI(api_key=api_key)

    name = str(manager_data.get("담당자명", "담당자")).strip()
    ar_count  = int(manager_data.get("채권_건수",          0) or 0)
    ar_amount = float(manager_data.get("채권_합계금액",     0) or 0)
    ar_max    = int(manager_data.get("채권_최대경과일수",   manager_data.get("최대_경과일수", 0)) or 0)
    adv_count  = int(manager_data.get("선수금_건수",        0) or 0)
    adv_amount = float(manager_data.get("선수금_합계금액",  0) or 0)
    adv_max    = int(manager_data.get("선수금_최대경과일수", manager_data.get("최대_경과일수", 0)) or 0)
    base_str  = base_date.strftime("%Y-%m-%d")

    data_lines = []
    if ar_count > 0:
        data_lines.append(
            f"- 미회수 매출채권: {ar_count}건, 합계 {ar_amount:,.0f}원 (최대 경과일수: {ar_max}일)"
        )
    if adv_count > 0:
        data_lines.append(
            f"- 미회수 선수금: {adv_count}건, 합계 {adv_amount:,.0f}원 (최대 경과일수: {adv_max}일)"
        )
    data_lines.append(f"- 메일 첫 문장 (고정): {MAIL_FIRST_SENTENCE}")
    data_lines.append("- 포함 내용: 회수 요청, 사유 확인, 계획 회신 요청, 담당자 변경 시 전달 요청")

    system_prompt = (
        f"당신은 {SYSTEM_ROLE}입니다.\n"
        "아래 정보를 바탕으로 미회수 채권 및 미회수 선수금 회수 요청 이메일 본문을 작성해주세요.\n"
        "어조는 정중하고 명확하게, 한국어 비즈니스 이메일 형식으로 작성하세요.\n"
        f"반드시 '{MAIL_FIRST_SENTENCE}'으로 시작하세요.\n"
        "서명은 포함하지 마세요 (별도로 추가됩니다)."
    )

    response = client.chat.completions.create(
        model=model,
        max_tokens=1024,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user",   "content": "\n".join(data_lines)},
        ],
    )

    body = response.choices[0].message.content.strip()
    if signature:
        body = body + "\n\n" + signature

    subject = f"{MAIL_SUBJECT_PREFIX} (기준일: {base_str})"
    return {"manager": name, "subject": subject, "body": body}


CLEARING_SUBJECT_PREFIX = "[요청] 미정리 전표 정리 요청"


def generate_clearing_mail(
    clearing_data: dict,
    api_key: str,
    model: str = "gpt-4o",
    signature: str = "",
    base_date: date | None = None,
) -> dict:
    """미정리채권(AR+선수금=0) 거래선에 대한 전표정리 요청 메일 생성."""
    from openai import OpenAI

    if base_date is None:
        base_date = date.today()

    client = OpenAI(api_key=api_key)

    name     = str(clearing_data.get("담당자명", "담당자")).strip()
    base_str = base_date.strftime("%Y-%m-%d")
    customers: list = clearing_data.get("거래선_목록", [])

    cust_lines = []
    for c in customers:
        cust_lines.append(
            f"- 거래선명: {c['거래선명']} | 채권: {c['채권금액']:,.0f}원 | 선수금: {c['선수금금액']:,.0f}원 | 순잔액: {c['순잔액']:,.0f}원"
        )

    data_lines = [
        f"- 메일 첫 문장 (고정): {MAIL_FIRST_SENTENCE}",
        f"- 기준일: {base_str}",
        "- 아래 거래선은 채권과 선수금 잔액이 상계되어 순잔액이 0원입니다. 전표 정리를 요청합니다.",
    ] + cust_lines + [
        "- 포함 내용: 전표 정리 요청, 담당자 변경 시 전달 요청",
    ]

    system_prompt = (
        f"당신은 {SYSTEM_ROLE}입니다.\n"
        "아래 정보를 바탕으로 미정리 전표 정리 요청 이메일 본문을 작성해주세요.\n"
        "어조는 정중하고 명확하게, 한국어 비즈니스 이메일 형식으로 작성하세요.\n"
        f"반드시 '{MAIL_FIRST_SENTENCE}'으로 시작하세요.\n"
        "서명은 포함하지 마세요 (별도로 추가됩니다)."
    )

    response = client.chat.completions.create(
        model=model,
        max_tokens=1024,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user",   "content": "\n".join(data_lines)},
        ],
    )

    body = response.choices[0].message.content.strip()
    if signature:
        body = body + "\n\n" + signature

    subject = f"{CLEARING_SUBJECT_PREFIX} (기준일: {base_str})"
    return {"manager": name, "subject": subject, "body": body}
