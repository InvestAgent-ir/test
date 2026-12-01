import requests
from dataclasses import dataclass

BASE_URL = "https://search.codal.ir/api/search/v2/q"

COMPANIES_URL = "https://search.codal.ir/api/search/v1/companies"


@dataclass
class CodalLetter:
    tracing_no: int
    symbol: str
    company_name: str
    title: str
    publish_date: str
    has_html: bool
    url: str
    attachment_url: str
    excel_url: str


_company_map = None


def load_companies():

    global _company_map

    if _company_map is not None:
        return _company_map

    response = requests.get(
        COMPANIES_URL,
        timeout=30,
        headers={
            "User-Agent": "Mozilla/5.0"
        }
    )

    response.raise_for_status()

    companies = response.json()

    _company_map = {}

    for company in companies:

        symbol = company["sy"].strip()

        if symbol:
            _company_map[symbol] = company

    print(f"Loaded {len(_company_map)} companies from Codal.")

    return _company_map


# def search_reports(
#     symbol,
#     letter_code,
#     from_jdate=None,
#     to_jdate=None,
#     page=1,
# ):
#     companies = load_companies()

#     company = companies.get(symbol)

#     if company is None:
#         raise ValueError(f"Company '{symbol}' not found.")

#     params = {
#         "Audited": "true",
#         "AuditorRef": -1,
#         "Category": -1,
#         "Childs": "false",
#         "CompanyState": 1,
#         "CompanyType": company["t"],
#         "Consolidatable": "true",
#         "IndustryGroup": company["IG"],
#         "IsNotAudited": "false",
#         "Length": -1,
#         "LetterCode": letter_code,
#         "LetterType": -1,
#         "Mains": "true",
#         "Name": company["n"],
#         "name": company["n"],
#         "NotAudited": "true",
#         "NotConsolidatable": "true",
#         "PageNumber": page,
#         "Publisher": "false",
#         "ReportingType": company["RT"],
#         "Symbol": symbol,
#         "TracingNo": -1,
#         "search": "true",
#         "FromDate": from_jdate,
#         "ToDate": to_jdate,
#     }

#     response = requests.get(
#         BASE_URL,
#         params=params,
#         timeout=30,
#         headers={"User-Agent": "Mozilla/5.0"},
#     )

#     response.raise_for_status()

#     return response.json()


def search_reports(
    symbol,
    letter_code,
    from_jdate=None,
    to_jdate=None,
    page=1,
):

    params = {
        "Audited": "true",
        "AuditorRef": -1,
        "Category": -1,
        "Childs": "false",
        "CompanyState": -1,
        "Consolidatable": "true",
        "IsNotAudited": "false",
        "Length": -1,
        "LetterCode": letter_code,
        "LetterType": -1,
        "Mains": "true",
        "NotAudited": "true",
        "NotConsolidatable": "true",
        "PageNumber": page,
        "Publisher": "false",
        "TracingNo": -1,
        "search": "true",
        "FromDate": from_jdate,
        "ToDate": to_jdate,
    }

    # فقط اگر نماد مشخص شده باشد
    if symbol is not None:

        companies = load_companies()

        company = companies.get(symbol)

        if company is None:
            raise ValueError(f"Company '{symbol}' not found.")

        params.update({
            "CompanyType": company["t"],
            "IndustryGroup": company["IG"],
            "ReportingType": company["RT"],
            "Name": company["n"],
            "name": company["n"],
            "Symbol": symbol,
        })

    response = requests.get(
        BASE_URL,
        params=params,
        timeout=30,
        headers={"User-Agent": "Mozilla/5.0"},
    )

    response.raise_for_status()

    return response.json()


def get_income_statements(
    symbol,
    from_jdate=None,
    to_jdate=None,
):

    data = search_reports(
        symbol,
        "ن-10",
        from_jdate,
        to_jdate,
    )

    letters = []

    for item in data["Letters"]:

        letters.append(
            CodalLetter(
                tracing_no=item["TracingNo"],
                symbol=item["Symbol"].strip(),
                company_name=item["CompanyName"],
                title=item["Title"],
                publish_date=item["PublishDateTime"],
                has_html=item["HasHtml"],
                url="https://www.codal.ir" + item["Url"],
                attachment_url="https://www.codal.ir" + item["AttachmentUrl"],
                excel_url=item["ExcelUrl"],
            )
        )

    return letters


def get_new_income_statements(from_date):
    page = 1
    reports = []

    while True:
        data = search_reports(
            symbol=None,
            letter_code="ن-10",
            from_jdate=from_date,
            page=page,
        )

        letters = data.get("Letters", [])

        if not letters:
            break

        for item in letters:
            reports.append(
                CodalLetter(
                    tracing_no=item["TracingNo"],
                    symbol=item["Symbol"].strip(),
                    company_name=item["CompanyName"],
                    title=item["Title"],
                    publish_date=item["PublishDateTime"],
                    has_html=item["HasHtml"],
                    url=item["Url"],
                    attachment_url=item["AttachmentUrl"],
                    excel_url=item["ExcelUrl"],
                )
            )
        page += 1

    reports.sort(key=lambda x: x.tracing_no)
    return reports


# def get_monthly_activity_reports(
#     symbol: str | None,
#     from_jdate=None,
#     to_jdate=None,
# ):
#     data = search_reports(
#         symbol,
#         "ن-30",
#         from_jdate,
#         to_jdate,
#     )

#     letters = []

#     for item in data["Letters"]:
#         letters.append(
#             CodalLetter(
#                 tracing_no=item["TracingNo"],
#                 symbol=item["Symbol"].strip(),
#                 company_name=item["CompanyName"],
#                 title=item["Title"],
#                 publish_date=item["PublishDateTime"],
#                 has_html=item["HasHtml"],
#                 url="https://www.codal.ir" + item["Url"],
#                 attachment_url="https://www.codal.ir" + item["AttachmentUrl"],
#                 excel_url=item["ExcelUrl"],
#             )
#         )

#     return letters


def get_monthly_activity_reports(
    symbol,
    from_jdate=None,
    to_jdate=None,
):
    page = 1
    letters = []

    while True:
        data = search_reports(
            symbol,
            "ن-30",
            from_jdate,
            to_jdate,
            page,
        )

        items = data["Letters"]

        if not items:
            break

        for item in items:

            letters.append(
                CodalLetter(
                    tracing_no=item["TracingNo"],
                    symbol=item["Symbol"].strip(),
                    company_name=item["CompanyName"],
                    title=item["Title"],
                    publish_date=item["PublishDateTime"],
                    has_html=item["HasHtml"],
                    url="https://www.codal.ir" + item["Url"],
                    attachment_url="https://www.codal.ir" + item["AttachmentUrl"],
                    excel_url=item["ExcelUrl"],
                )
            )

        page += 1

    return letters


def get_dividend_reports(
    symbol,
    from_jdate=None,
    to_jdate=None,
):

    page = 1
    letters = []

    while True:

        data = search_reports(
            symbol,
            "ن-52",
            from_jdate,
            to_jdate,
            page,
        )

        items = data["Letters"]

        if not items:
            break

        for item in items:

            letters.append(
                CodalLetter(
                    tracing_no=item["TracingNo"],
                    symbol=item["Symbol"].strip(),
                    company_name=item["CompanyName"],
                    title=item["Title"],
                    publish_date=item["PublishDateTime"],
                    has_html=item["HasHtml"],
                    url="https://www.codal.ir" + item["Url"],
                    attachment_url="https://www.codal.ir" + item["AttachmentUrl"],
                    excel_url=item["ExcelUrl"],
                )
            )

        page += 1

    return letters


def get_new_dividend_reports(from_date):
    page = 1
    reports = []

    while True:
        data = search_reports(
            symbol=None,
            letter_code="ن-52",
            from_jdate=from_date,
            page=page,
        )

        letters = data.get("Letters", [])

        if not letters:
            break

        for item in letters:
            reports.append(
                CodalLetter(
                    tracing_no=item["TracingNo"],
                    symbol=item["Symbol"].strip(),
                    company_name=item["CompanyName"],
                    title=item["Title"],
                    publish_date=item["PublishDateTime"],
                    has_html=item["HasHtml"],
                    url=item["Url"],
                    attachment_url=item["AttachmentUrl"],
                    excel_url=item["ExcelUrl"],
                )
            )

        page += 1

    reports.sort(key=lambda x: x.tracing_no)
    return reports


def print_result_summary(letter):
    print("-" * 70)
    print(f"TracingNo : {letter.tracing_no}")
    print(f"Title      : {letter.title}")
    print(f"Publish    : {letter.publish_date}")