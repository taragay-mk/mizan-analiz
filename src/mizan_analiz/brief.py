"""LLM'de düşük token ile YMM yorumu almak için kompakt Markdown brifing üreticisi."""

from __future__ import annotations

import json
import re
import urllib.request
from pathlib import Path

from mizan_analiz.financials import FinancialReport
from mizan_analiz.reader import MizanData
from mizan_analiz.ymm import AuditFinding

DEFAULT_OLLAMA_URL = "http://127.0.0.1:11434/api/chat"
DEFAULT_OLLAMA_MODEL = "gemma4:e4b"

_YMM_SYSTEM_PROMPT = (
    "Sen kıdemli bir Türkiye Yeminli Mali Müşaviri (YMM) ve vergi denetçisisin. "
    "Yalnızca verilen brifingdeki doğrulanmış rakamlara dayan; yeni rakam veya hesap uydurma. "
    "Not: Pasif hesaplardaki (320, 335, 336, 340, 368) borç bakiyeleri ödenmemiş borç değil, "
    "fazla ödeme, verilen avans veya virman/kayıt hatası göstergesidir. "
    "Yanıtı kısa, net ve Türkçe olarak şu 4 başlıkta ver:\n"
    "1) Kritik Vergi / Denetim Riskleri (KVK m.12, adat, TTK 376 vb.)\n"
    "2) Mahsup / Virman & Onay Bekleyen Olası Eşleşmeler\n"
    "3) Ters Bakiye / Muhasebe Düzeltme Aksiyonları\n"
    "4) Öncelikli 3 Aksiyon"
)


def build_llm_brief(
    source_name: str,
    findings: list[AuditFinding],
    fin: FinancialReport,
    modes: set[str],
    *,
    mizan: MizanData | None = None,
) -> str:
    lines: list[str] = [
        f"# YMM Analitik Özet Brifingi ({source_name})",
        "",
        "Aşağıdaki rakamlar ve bulgular Python ile deterministik olarak doğrulanmıştır. "
        "Yalnızca vergi/YMM risk yorumu ve aksiyon önerisi üret.",
        "",
        "## 1. Temel Finansal KPI'lar",
        f"- **Net Satışlar:** {fin.net_satislar:,.2f} TL",
        f"- **Satışların Maliyeti:** {fin.satislarin_maliyeti:,.2f} TL",
        f"- **Faaliyet Giderleri:** {fin.faaliyet_giderleri:,.2f} TL",
        f"- **Dönem Net Kârı / Zararı:** {fin.donem_net_kari:,.2f} TL",
        f"- **KKEG (689):** {fin.kkeg_689:,.2f} TL",
    ]
    if fin.kkeg_950 != 0:
        lines.append(f"- **KKEG Nazım (950):** {fin.kkeg_950:,.2f} TL")
    if fin.proforma_gt_accounts:
        lines.append(
            f"- **Not (Yansıtılmamış 7xx):** {fin.unreflected_7_net:,.2f} TL tutarındaki "
            "açık 7'li hesaplar Gelir Tablosu ve Dönem Net Sonucuna dahil edilmiştir."
        )

    if mizan is not None and mizan.is_period_movement:
        lines.append(
            f"- **Dönem Kapsamı:** Aylık/ara dönem hareket mizanı "
            f"({mizan.tarih_araligi or 'devir bakiyeleri hariç'})."
        )

    if "kumulatif" in modes:
        lines.append(
            f"- **Aktif / Pasif:** {fin.aktif_toplam:,.2f} / {fin.pasif_toplam:,.2f} TL "
            f"(Fark: {fin.bilanco_fark:,.2f})"
        )
        if fin.ttk376 is not None:
            lines.append(
                f"- **TTK 376:** {fin.ttk376.durum} "
                f"(Net Özkaynak: {fin.ttk376.net_ozkaynak:,.2f} TL, "
                f"Kayıp: %{fin.ttk376.kayip_orani_yuzde:.2f})"
            )
        else:
            lines.append(
                "- **TTK 376:** Hesaplanamadı (aylık hareket mizanı veya 500 Sermaye bakiyesi yok)"
            )

    lines.append("")
    lines.append(f"## 2. Tespit Edilen Analitik Bulgular ({len(findings)} adet)")
    if not findings:
        lines.append("- Analitik kusur tespit edilmedi.")
    else:
        for f in findings:
            kod = f.hesap_kodu.replace("\n", ", ")
            acik = f.aciklama.replace("\n", "\n  ")
            lines.append(f"- **[{f.seviye}] {f.kategori}** (`{kod}`): {acik} — `{f.tutar:,.2f} TL`")

    return "\n".join(lines) + "\n"


def write_llm_brief(content: str, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def generate_llm_yorum(
    brief_md: str,
    *,
    model: str = DEFAULT_OLLAMA_MODEL,
    ollama_url: str = DEFAULT_OLLAMA_URL,
    timeout_sec: float = 90.0,
) -> str:
    """Yerel Ollama üzerinden token-dostu YMM brifingi için Türkçe risk yorumu üretir."""
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": _YMM_SYSTEM_PROMPT},
            {"role": "user", "content": brief_md},
        ],
        "stream": False,
        "think": False,
        "options": {"temperature": 0.1, "num_ctx": 8192},
    }
    req = urllib.request.Request(
        ollama_url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
    )
    with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    raw = str(data.get("message", {}).get("content", ""))
    return re.sub(r"<think>.*?</think>", "", raw, flags=re.DOTALL).strip()
