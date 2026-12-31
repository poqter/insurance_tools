"""화랑 WORKSPACE 보험회사 원수사 전산 포털."""

from __future__ import annotations

import base64
import html
import json
from functools import lru_cache
from threading import Lock
from pathlib import Path
from urllib.parse import urlparse

import streamlit as st

try:
    from modules.ui_components import page_footer, page_header
except ImportError:  # 모듈 단독 미리보기용
    from ui_components import page_footer, page_header

APP_VERSION = "1.0.3"


PROJECT_ROOT = Path(__file__).resolve().parents[1]
LOGO_DIR = PROJECT_ROOT / "assets" / "insurer_logos"

HANWHA_LIFELAB_PORTAL = {
    "name": "한화라이프랩",
    "slug": "hanwha_lifelab",
    "url": "https://hlabportal.com/login.go",
    "badge": "기본 포털",
    "is_main_portal": True,
}

# 공식 협회·보험회사 안내에서 확인한 번호만 표시합니다.
# 번호가 바뀌면 이 목록만 수정하면 홈 검색과 포털 카드에 함께 반영됩니다.
CUSTOMER_CENTER_NUMBERS = {
    "한화생명": "1588-6363", "라이나생명": "1588-0058", "미래에셋생명": "1588-0220",
    "KB라이프생명": "1588-3374", "신한라이프": "1588-5580", "삼성생명": "1588-3114",
    "흥국생명": "1588-2288", "IBK연금보험": "02-2270-1600", "교보생명": "1588-1001",
    "동양생명": "1577-1004", "MetLife": "1588-9600", "ABL생명": "1588-6500",
    "DB생명": "1588-3131", "KDB생명": "1588-4040", "NH농협생명": "1544-4000",
    "BNP파리바 카디프생명": "1688-1118", "KB손해보험": "1544-0114", "흥국화재": "1688-1688",
    "한화손해보험": "1566-8000", "DB손해보험": "1588-0100", "롯데손해보험": "1588-3344",
    "메리츠화재": "1566-7711", "삼성화재": "1588-5114", "현대해상": "1588-5656",
    "하나손해보험": "1566-3000", "AIG손해보험": "1544-2792", "MG손해보험": "1588-5959",
}

LIFE_INSURERS = [
    {"name": "한화생명", "slug": "hanwha_life", "url": "https://hmp.hanwhalife.com/online/solutions/websquare/websquare.html?w2xPath=/online/ui/uv/pmn/uvpmn010mvw.xml"},
    {"name": "라이나생명", "slug": "lina_life", "url": "https://ga.lina.co.kr/"},    
    {"name": "미래에셋생명", "slug": "miraeasset_life", "url": "https://www.loveageplan.com/"},   
    {"name": "KB라이프생명", "slug": "kb_life", "url": "https://sfa.kblife.co.kr/"},
    {"name": "신한라이프", "slug": "shinhan_life", "url": "https://ga.shinhanlife.co.kr"},    
    {"name": "삼성생명", "slug": "samsung_life", "url": "https://ga.samsunglife.com/", "badge": "Edge 전용", "edge_only": True},
    {"name": "흥국생명", "slug": "heungkuk_life", "url": "https://sales.heungkuklife.co.kr/"},
    {"name": "IBK연금보험", "slug": "ibk_pension", "url": "https://sf.ibki.co.kr/"},
    {"name": "교보생명", "slug": "kyobo_life", "url": "https://sso.kyobo.com:5443/3rdParty/certLoginFormPage.jsp?"},
    {"name": "동양생명", "slug": "tongyang_life", "url": "https://1004.myangel.co.kr/colgnsf001m.wqv?bizCode=COE0051"},
    {"name": "MetLife", "slug": "metlife", "url": "https://metplus.metlife.co.kr/"},
    {"name": "ABL생명", "slug": "abl_life", "url": "https://ga.abllife.co.kr/"},
    {"name": "DB생명", "slug": "db_life", "url": "https://ga.idblife.com/"},
    {"name": "KDB생명", "slug": "kdb_life", "url": "https://sfa.kdblife.co.kr/"},
    {"name": "NH농협생명", "slug": "nh_life", "url": "https://sfa.nhlife.co.kr:8443/"},
    {"name": "BNP파리바 카디프생명", "slug": "bnp_cardif_life", "url": "https://ga.cardif.co.kr/"},
]

NON_LIFE_INSURERS = [
    {"name": "KB손해보험", "slug": "kb_insurance", "url": "https://nsales.kbinsure.co.kr/"},
    {"name": "흥국화재", "slug": "heungkuk_fire", "url": "https://salesup.heungkukfire.co.kr/"},
    {"name": "한화손해보험", "slug": "hanwha_general", "url": "https://portal.hwgeneralins.com/"},
    {"name": "DB손해보험", "slug": "db_insurance", "url": "https://www.mdbins.com/"},
    {"name": "롯데손해보험", "slug": "lotte_insurance", "url": "https://lottero.lotteins.co.kr/"},
    {"name": "메리츠화재", "slug": "meritz_fire", "url": "https://nsso.meritzfire.com/LoginServer/loginFormPageMulti.jsp"},
    {"name": "삼성화재", "slug": "samsung_fire", "url": "https://login.samsungfire.com/"},
    {"name": "현대해상", "slug": "hyundai_marine", "url": "https://sp.hi.co.kr/"},
    {"name": "하나손해보험", "slug": "hana_insurance", "url": "https://sfa.saleshana.com/"},
    {"name": "AIG손해보험", "slug": "aig_insurance", "url": "https://ga.aig.co.kr/"},
    {"name": "MG손해보험", "slug": "mg_insurance", "url": "https://ybanet.yebyeol.co.kr/", "badge": "예별손보 GA", "home_name": "MG손해보험 · 예별손보 GA"},

]

SEARCH_ALIASES = {
    "한화라이프랩": ("한화", "라이프랩", "라이프", "HLAB", "영업포털", "랩포탈", "랩포털"),
    "MetLife": ("메트라이프", "메트"),
    "NH농협생명": ("농협",),
    "BNP파리바 카디프생명": ("카디프", "비엔피"),
    "KB라이프생명": ("KB생명", "케이비라이프", "케이비생명"),
    "KB손해보험": ("KB손보", "케이비손해", "케이비손보"),
    "DB생명": ("디비생명",),
    "KDB생명": ("케이디비생명", "Smart K-Link", "Smart KLink", "스마트케이링크", "스마트K링크"),
    "DB손해보험": ("DB손보", "디비손해", "디비손보"),
    "IBK연금보험": ("아이비케이",),
    "ABL생명": ("에이비엘",),
    "AIG손해보험": ("에이아이지",),
    "MG손해보험": ("MG손보", "엠지손보", "엠지손해보험", "예별손보", "예별손해보험", "예별손보 GA", "예별 GA"),
}



# One offline-approved document is shared with both desktop clients. No web requests on rerun.
_CATALOG_KEY = "MIIBojANBgkqhkiG9w0BAQEFAAOCAY8AMIIBigKCAYEAl4XuVryqIBfXfxhblZLEmz+xIm/YiuBF/BKn1KrjCLZaroPl/SOzmp6d55AxWLo8AFiGfT+rcFrekcF7vE9WWvediltpj+jj9npN+s4MmlvyX/Ed7PqffIVgGPbCxpvYiil9kEYoZBL7LR1PaWGfeVe3WvW5xVDc6G7ZwXBNZJdwQCT5da5GUf3BR2uiofi26TyOVtWobopoL6WFfyDA/LCemq6CKCjexrACM2d8bfrJG/75VZTxm8cdxr2eFT5m3wUbluG74ocMcDlTB7f55BeJlKU624MTjrE/8ev2T4SIQ4nVF3v7FuXdWT/pU+IpkC7NlIMDjgeJ0zGBh7cjINemXZcNHJd6nKPbKuT2RPWYr3U/g8QaMn1xkkLAkS4diW0QMy4wTDnwv/PHdnJ5yg7fNf9j/YnTUL17oRHo4p1qecWqgUgkl8HaSdkMqlt8trekIU0fnUYXTbi6mzvtRC7WUDWdHspjJM3XBQ6v8hzjjcUSnmp4jpIcKFzk5iytAgMBAAE="
_CATALOG_FILE = Path(__file__).with_name("portals-v1.json")
_EMBEDDED = {item["slug"]: item["url"] for item in
             [HANWHA_LIFELAB_PORTAL, *LIFE_INSURERS, *NON_LIFE_INSURERS]}
_RETIRED = {"https://sales.heungkukfire.co.kr/", "https://mganet.mggeneralins.com/",
            "https://kss.kdblife.co.kr/"}
_last_approved = (0, _EMBEDDED)


@lru_cache(maxsize=3)
def _verify_catalog(raw: bytes) -> tuple[int, dict[str, str]]:
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import padding
    envelope = json.loads(raw)
    body = base64.b64decode(envelope["body"], validate=True)
    key = serialization.load_der_public_key(base64.b64decode(_CATALOG_KEY))
    key.verify(base64.b64decode(envelope["signature"], validate=True), body,
               padding.PKCS1v15(), hashes.SHA256())
    payload = json.loads(body)
    rev, links = payload["revision"], payload["links"]
    if (payload["format"] != "SEONWORKS-PORTALS-1" or type(rev) is not int or rev <= 0
            or set(links) != set(_EMBEDDED) or len(set(links.values())) != 28):
        raise ValueError("잘못된 포털 목록")
    for slug, url in links.items():
        uri = urlparse(url)
        host = uri.hostname or ""
        if (not url.startswith("https://") or uri.username is not None or uri.fragment
                or len(url) > 420 or any(c.isspace() or ord(c)<32 or c in '"\\' for c in url)
                or "%" in uri.netloc or "." not in host or host.endswith((".local", ".localhost"))
                or host.rsplit(".", 1)[-1].isdigit() or uri.port == 0 or url in _RETIRED
                or (url in _EMBEDDED.values() and _EMBEDDED[slug] != url)):
            raise ValueError(slug)
    return rev, links


def _active_links() -> dict[str, str]:
    global _last_approved
    try:
        with _CATALOG_FILE.open("rb") as source:
            raw = source.read(49153)
        if len(raw) <= 49152:
            candidate = _verify_catalog(raw)
            with _catalog_lock:
                if candidate[0] > _last_approved[0]:
                    _last_approved = candidate
    except Exception:
        # Keep the last verified list, or the built-in links on a fresh server.
        pass
    return _last_approved[1]


_catalog_lock = Lock()


def _current(insurer: dict[str, object], links: dict[str, str]) -> dict[str, object]:
    return {**insurer, "url": links[str(insurer["slug"])]}


def _safe_external_url(url: str) -> str:
    parsed = urlparse(url)
    if parsed.scheme != "https" or not parsed.netloc:
        raise ValueError(f"허용되지 않은 보험사 주소입니다: {url}")
    return html.escape(url, quote=True)


def _logo_data_uri(slug: str) -> str:
    logo_path = LOGO_DIR / f"{slug}.png"
    if not logo_path.is_file():
        return ""
    encoded = base64.b64encode(logo_path.read_bytes()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


def _card(insurer: dict[str, object]) -> str:
    name = html.escape(str(insurer["name"]))
    slug = str(insurer["slug"])
    badge = insurer.get("badge")
    badge_html = f'<span class="ip-badge">{html.escape(str(badge))}</span>' if badge else ""
    logo_uri = _logo_data_uri(slug)
    logo_html = (
        f'<img class="ip-logo" src="{logo_uri}" alt="{name} 로고">'
        if logo_uri
        else f'<span class="ip-logo ip-logo-fallback">{name[:1]}</span>'
    )
    phone = CUSTOMER_CENTER_NUMBERS.get(str(insurer["name"]), "")
    phone_html = f'<span class="ip-phone">{html.escape(phone)}</span>' if phone else ""

    if insurer.get("edge_only"):
        safe_url = _safe_external_url(str(insurer["url"]))
        href = f"microsoft-edge:{safe_url}"
        target = "_self"
        rel = ""
        card_class = "ip-card"

    elif insurer.get("notice"):
        href = _safe_external_url(str(insurer["url"]))
        target = "_blank"
        rel = ' rel="noopener noreferrer"'
        card_class = "ip-card ip-warning-card"

    else:
        href = _safe_external_url(str(insurer["url"]))
        target = "_blank"
        rel = ' rel="noopener noreferrer"'
        card_class = "ip-card"

    return (
        f'<article class="{card_class}">'
        f'<a class="ip-card-link" href="{href}" target="{target}"{rel} aria-label="{name} 전산 페이지 열기">'
        f'<span class="ip-logo-box">{logo_html}</span>'
        '<span class="ip-card-content">'
        f'<span class="ip-card-top"><strong title="{name}">{name}</strong>{phone_html}</span>'
        f'<span class="ip-card-bottom">{badge_html}<small>전산 열기 <i aria-hidden="true">↗</i></small></span>'
        '</span>'
        '</a></article>'
    )


def _section(title: str, count: int, insurers: list[dict[str, object]], section_class: str) -> str:
    cards = "".join(_card(insurer) for insurer in insurers)
    return (
        f'<section class="ip-panel {section_class}">'
        '<div class="ip-panel-head">'
        f'<div><span>INSURANCE NETWORK</span><div class="ip-panel-title">{html.escape(title)}</div></div>'
        f'<b>{count}개사</b>'
        '</div>'
        f'<div class="ip-card-grid">{cards}</div>'
        '</section>'
    )


def _main_portal_card(links=None) -> str:
    safe_url = _safe_external_url((links or _active_links())["hanwha_lifelab"])
    return (
        '<section class="ip-main-portal">'
        '<div class="ip-main-mark">H</div><div class="ip-main-copy">'
        '<span>DEFAULT SALES PORTAL</span><strong>한화라이프랩</strong>'
        '<small>영업 업무를 시작하는 기본 포털</small></div>'
        f'<a href="{safe_url}" target="_blank" rel="noopener noreferrer">영업 포털 열기 <i>↗</i></a>'
        '</section>'
    )


def _normalized_search_text(value: object) -> str:
    return "".join(str(value).lower().split())


def _home_search_result(insurer: dict[str, object]) -> str:
    name = html.escape(str(insurer.get("home_name", insurer["name"])))
    slug = str(insurer["slug"])
    if insurer.get("is_main_portal"):
        logo_html = '<span class="ip-home-hlab-mark" aria-label="한화라이프랩 H 마크">H</span>'
    else:
        logo_uri = _logo_data_uri(slug)
        logo_html = (
            f'<img class="ip-home-logo" src="{logo_uri}" alt="{name} 로고">'
            if logo_uri
            else f'<span class="ip-home-logo ip-home-logo-fallback">{name[:1]}</span>'
        )

    if insurer.get("edge_only"):
        href = f'microsoft-edge:{_safe_external_url(str(insurer["url"]))}'
        target = "_self"
        rel = ""
    else:
        href = _safe_external_url(str(insurer["url"]))
        target = "_blank"
        rel = ' rel="noopener noreferrer"'

    phone = CUSTOMER_CENTER_NUMBERS.get(str(insurer["name"]), "")
    info = '<span class="ip-home-badge">기본 포털</span>' if insurer.get("is_main_portal") else (
        f'<span class="ip-home-phone">{html.escape(phone)}</span>' if phone else ""
    )
    return (
        '<div class="ip-home-result">'
        f'<a class="ip-home-main" href="{href}" target="{target}"{rel} aria-label="{name} 전산 페이지 열기">'
        f'<span class="ip-home-logo-box">{logo_html}</span><strong title="{name}">{name}</strong></a>'
        f'{info}<a class="ip-home-arrow" href="{href}" target="{target}"{rel} aria-label="{name} 전산 페이지 열기">↗</a>'
        '</div>'
    )


def _clear_home_search() -> None:
    st.session_state["home_insurer_search"] = ""


def render_home_quick_search() -> None:
    """홈 화면에서 보험사를 검색하고 원수사 전산을 바로 엽니다."""
    search_col, clear_col = st.columns([20, 1], gap="small")
    with search_col:
        query = st.text_input(
            "보험사 검색",
            placeholder="보험사 이름 검색",
            label_visibility="collapsed",
            key="home_insurer_search",
        ).strip()
    with clear_col:
        if query:
            st.button(
                "×",
                key="clear_home_insurer_search",
                help="검색어 지우기",
                on_click=_clear_home_search,
                use_container_width=True,
            )

    st.markdown(
        """
        <style>
        [class*="st-key-clear_home_insurer_search"] button { min-height:2.55rem !important; height:2.55rem !important;
            padding:0 !important; border:1px solid #DCE6EE !important; border-radius:999px !important;
            background:#FFFFFF !important; color:#718697 !important; font-size:1.05rem !important;
            line-height:1 !important; box-shadow:none !important; }
        [class*="st-key-clear_home_insurer_search"] button:hover { border-color:#AFCBE2 !important;
            background:#F7FAFC !important; color:#1769DC !important; }
        .ip-home-results { display:flex; flex-direction:column; gap:.38rem; margin-top:.35rem; }
        .ip-home-result { min-height:3.15rem; display:flex; align-items:center; gap:.55rem; padding:.42rem .58rem;
            border:1px solid #DCE6EE; border-radius:12px; background:#FFFFFF; color:#18334A !important;
            box-shadow:0 5px 14px rgba(35,72,100,.035);
            transition:transform .18s ease,border-color .18s ease,box-shadow .18s ease; }
        .ip-home-result:hover { transform:translateY(-1px); border-color:#AFCBE2;
            box-shadow:0 8px 18px rgba(35,72,100,.08); }
        .ip-home-logo-box { flex:0 0 2.15rem; width:2.15rem; height:2.15rem; display:grid; place-items:center;
            border:1px solid #E3ECF3; border-radius:9px; background:linear-gradient(145deg,#FFF,#F5F9FC); overflow:hidden; }
        .ip-home-logo { display:block; width:1.72rem; height:1.72rem; object-fit:contain; }
        .ip-home-logo-fallback { color:#1769DC; font-size:.78rem; font-weight:850; }
        .ip-home-hlab-mark { width:100%; height:100%; display:grid; place-items:center; border-radius:8px;
            background:linear-gradient(145deg,#1769DC,#119B98); color:#FFF; font-size:.88rem; font-weight:900;
            box-shadow:0 5px 12px rgba(23,105,220,.16); }
        .ip-home-main { min-width:0; flex:1; display:flex; align-items:center; gap:.65rem; text-decoration:none !important; }
        .ip-home-result strong { min-width:0; flex:1; overflow:hidden; color:#18334A; font-size:.86rem;
            font-weight:780; letter-spacing:-.025em; text-overflow:ellipsis; white-space:nowrap; }
        .ip-home-phone { flex:0 0 auto; color:#667B8C; font-size:.80rem; font-weight:700;
            font-variant-numeric:tabular-nums; white-space:nowrap; user-select:text; }
        .ip-home-badge { flex:0 0 auto; padding:.18rem .42rem; border-radius:999px; background:#EAF3FF; color:#1769DC; font-size:.62rem; font-weight:800; white-space:nowrap; }
        .ip-home-arrow { flex:0 0 auto; color:#7290A7 !important; font-size:.86rem; text-decoration:none !important; }
        .ip-home-empty { margin-top:.4rem; padding:.65rem .75rem; border:1px dashed #C9D7E2; border-radius:11px;
            color:#718697; font-size:.8rem; text-align:center; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if not query:
        return

    normalized_query = _normalized_search_text(query)
    all_insurers = [HANWHA_LIFELAB_PORTAL] + LIFE_INSURERS + NON_LIFE_INSURERS
    matches = []
    for insurer in all_insurers:
        name = str(insurer["name"])
        search_values = (name, *SEARCH_ALIASES.get(name, ()))
        if any(normalized_query in _normalized_search_text(value) for value in search_values):
            matches.append(insurer)

    if not matches:
        st.markdown('<div class="ip-home-empty">일치하는 보험사가 없습니다.</div>', unsafe_allow_html=True)
        return

    links = _active_links()
    results = "".join(_home_search_result(_current(insurer, links)) for insurer in matches[:6])
    st.markdown(f'<div class="ip-home-results">{results}</div>', unsafe_allow_html=True)


def run() -> None:
    """보험사 전산 포털 화면을 렌더링합니다."""
    page_header(
        "업무 지원",
        "보험사 전산 포털",
        "생명보험사와 손해보험사 원수사 전산을 한 화면에서 빠르게 연결합니다.",
        "↗",
    )

    st.markdown(
        """
        <style>
        .ip-guide { display:flex; align-items:center; justify-content:space-between; gap:1rem; margin:-.45rem 0 1rem;
            padding:.75rem .95rem; border:1px solid rgba(190,207,222,.72); border-radius:14px;
            background:rgba(255,255,255,.68); color:#62788A; font-size:.82rem; backdrop-filter:blur(12px); }
        .ip-guide strong { color:#18334A; font-size:.86rem; }
        .ip-layout { display:grid; grid-template-columns:minmax(0,1.08fr) minmax(0,.92fr); gap:1rem; align-items:start; }
        .ip-main-portal { display:flex; align-items:center; gap:.9rem; margin:0 0 1rem; padding:1rem 1.1rem;
            border:1px solid #BDD6F1; border-radius:17px; background:linear-gradient(120deg,#F5F9FF,#EFFAF9);
            box-shadow:0 14px 34px rgba(23,105,220,.08); }
        .ip-main-mark { flex:0 0 2.8rem; width:2.8rem; height:2.8rem; display:grid; place-items:center; border-radius:12px;
            background:linear-gradient(145deg,#1769DC,#119B98); color:#FFF; font-size:1.15rem; font-weight:900; }
        .ip-main-copy { min-width:0; flex:1; display:flex; flex-direction:column; }
        .ip-main-copy span { color:#1769DC; font-size:.56rem; font-weight:850; letter-spacing:.12em; }
        .ip-main-copy strong { color:#18334A; font-size:1.05rem; letter-spacing:-.035em; }
        .ip-main-copy small { color:#718697; font-size:.7rem; }
        .ip-main-portal>a { flex:0 0 auto; padding:.68rem .9rem; border-radius:10px; background:#1769DC; color:#FFF !important;
            font-size:.75rem; font-weight:800; text-decoration:none !important; box-shadow:0 7px 18px rgba(23,105,220,.16); }
        .ip-main-portal>a i { font-style:normal; }
        .ip-panel { padding:1rem; border:1px solid rgba(193,211,225,.78); border-radius:20px;
            background:linear-gradient(145deg,rgba(255,255,255,.9),rgba(248,252,255,.76));
            box-shadow:0 18px 42px rgba(35,72,100,.075); backdrop-filter:blur(16px); }
        .ip-panel-head { display:flex; align-items:flex-end; justify-content:space-between; margin:0 .15rem .85rem; }
        .ip-panel-head span { color:#4B7DA2; font-size:.56rem; font-weight:850; letter-spacing:.13em; }
        .ip-panel-title { margin:.15rem 0 0; color:#4B7DA2; font-size:1.7rem; line-height:1.2; font-weight:500; letter-spacing:-.035em; }
        .ip-panel-head b { color:#718697; font-size:.7rem; font-weight:700; }
        .ip-card-grid { display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:.52rem; }
        .ip-card { min-width:0; min-height:4.35rem; display:block;
            border:1px solid rgba(207,220,231,.9); border-radius:13px; background:rgba(255,255,255,.88);
            color:#10283D !important; box-shadow:0 5px 14px rgba(35,72,100,.035);
            transition:transform .18s ease,border-color .18s ease,box-shadow .18s ease,background .18s ease; }
        .ip-card-link { min-height:4.35rem; display:flex; align-items:center; gap:.68rem; padding:.58rem .62rem;
            color:#10283D !important; text-decoration:none !important; }
        .ip-card:hover { transform:translateY(-2px); border-color:#AFCBE2; background:#FFFFFF;
            box-shadow:0 10px 22px rgba(35,72,100,.09); }
        .ip-logo-box { flex:0 0 2.55rem; width:2.55rem; height:2.55rem; display:grid; place-items:center;
            border:1px solid #E3ECF3; border-radius:11px; background:linear-gradient(145deg,#FFF,#F5F9FC); overflow:hidden; }
        .ip-logo { display:block; width:2rem; height:2rem; object-fit:contain; }
        .ip-logo-fallback { color:#1769DC; font-weight:850; }
        .ip-card-content { min-width:0; display:flex; flex:1; flex-direction:column; gap:.28rem; }
        .ip-card-top,.ip-card-bottom { min-width:0; display:flex; align-items:center; justify-content:space-between; gap:.55rem; }
        .ip-card-top strong { min-width:0; overflow:hidden; color:#18334A; font-size:.79rem; font-weight:780; letter-spacing:-.025em;
            text-overflow:ellipsis; white-space:nowrap; }
        .ip-card-bottom small { margin-left:auto; color:#8495A3; font-size:.61rem; white-space:nowrap; }
        .ip-card-bottom i { color:#7290A7; font-size:.8rem; font-style:normal; }
        .ip-phone { flex:0 0 auto; color:#667B8C; font-size:.76rem; font-weight:700;
            font-variant-numeric:tabular-nums; white-space:nowrap; user-select:text; }
        .ip-badge { padding:.16rem .32rem; border-radius:999px; background:#EEF5FB; color:#356D96; font-size:.5rem; font-weight:800; }
        .ip-warning-card { border-color:#E7D6B1; background:linear-gradient(145deg,#FFFDF8,#FFF9EC); }
        .ip-warning-card .ip-badge { background:#FFF0CE; color:#98641D; }
        @media(max-width:1050px){.ip-layout{grid-template-columns:1fr}.ip-card-grid{grid-template-columns:repeat(3,minmax(0,1fr))}}
        @media(max-width:760px){.ip-card-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.ip-guide{align-items:flex-start;flex-direction:column}.ip-main-portal{align-items:flex-start}.ip-main-copy small{display:none}.ip-phone{font-size:.72rem}}
        @media(max-width:480px){.ip-card-grid{grid-template-columns:1fr}.ip-panel{padding:.8rem}.ip-card{min-height:4rem}}
        </style>
        """,
        unsafe_allow_html=True,
    )

    links = _active_links()
    st.markdown(_main_portal_card(links), unsafe_allow_html=True)
    life_section = _section("생명보험", len(LIFE_INSURERS), [_current(site, links) for site in LIFE_INSURERS], "ip-life")
    non_life_section = _section("손해보험", len(NON_LIFE_INSURERS), [_current(site, links) for site in NON_LIFE_INSURERS], "ip-non-life")
    st.markdown(f'<div class="ip-layout">{life_section}{non_life_section}</div>', unsafe_allow_html=True)
    st.caption("각 보험사의 접속 정책과 보안 프로그램에 따라 로그인 방식이 달라질 수 있습니다. 고객센터 번호는 공식적으로 확인된 보험사만 표시됩니다.")
    page_footer("보험사 전산 포털", APP_VERSION)
