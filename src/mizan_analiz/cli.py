"""CLI giriş noktası."""

from __future__ import annotations

import argparse
from decimal import Decimal
from pathlib import Path

from rich import box
from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from mizan_analiz import __version__
from mizan_analiz.brief import (
    DEFAULT_OLLAMA_MODEL,
    DEFAULT_OLLAMA_URL,
    build_llm_brief,
    generate_llm_yorum,
    write_llm_brief,
)
from mizan_analiz.excel import write_analysis_excel
from mizan_analiz.financials import compute_financials
from mizan_analiz.reader import MizanData, filter_income_accounts, read_mizan, sanitize_ascii
from mizan_analiz.ymm import DEFAULT_KASA_ESIK, run_ymm_checks


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="mizan-analiz",
        description=(
            "TDHP mizanından YMM analitik kusur taraması, Kümülatif Bilanço/Gelir Tablosu/TTK 376, "
            "Aylık 6-8 (Gelir Tablosu) analizi ve token-dostu LLM YMM brifingi üretir."
        ),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument("input_file", type=Path, help="Mizan dosyası (.xlsx, .xls veya .csv).")
    parser.add_argument(
        "--mode",
        choices=("auto", "hepsi", "ymm", "kumulatif", "aylik"),
        default="auto",
        help=(
            "Çalışma modu (varsayılan: auto — aylık başlıkta/6-8 mizanda aylık, "
            "kümülatif tam mizanda hepsi)."
        ),
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Çıktı Excel dosya yolu (varsayılan: ABB_/YBB_<YYYYMM>_<Sirket_Adi>_Analiz.xlsx).",
    )
    parser.add_argument(
        "--kasa-esik",
        type=Decimal,
        default=DEFAULT_KASA_ESIK,
        help="Kasa (100) adat uyarı eşiği TL (varsayılan: 500000.00).",
    )
    parser.add_argument(
        "--fuzzy-esik",
        type=float,
        default=0.90,
        help="Olası cari eşleşme (onay uyarısı) benzerlik eşiği (varsayılan: 0.90).",
    )
    parser.add_argument(
        "--no-brief",
        action="store_true",
        help="Token-dostu LLM YMM Markdown brifing dosyasını üretme.",
    )
    parser.add_argument(
        "--yorum",
        action="store_true",
        help="Yerel Ollama modeli ile brifinge Türkçe YMM risk yorumu ekle.",
    )
    parser.add_argument(
        "--ollama-model",
        default=DEFAULT_OLLAMA_MODEL,
        help=f"Yerel Ollama modeli (varsayılan: {DEFAULT_OLLAMA_MODEL}).",
    )
    parser.add_argument(
        "--ollama-url",
        default=DEFAULT_OLLAMA_URL,
        help=f"Ollama API adresi (varsayılan: {DEFAULT_OLLAMA_URL}).",
    )
    return parser


def _resolve_modes(mode: str, mizan: MizanData) -> tuple[set[str], bool]:
    """Çalışma modlarını ve aylık (yalnızca 6-8 Gelir Tablosu) kapsamını belirler."""
    if mode == "hepsi":
        return {"ymm", "kumulatif", "aylik"}, False
    if mode == "aylik":
        return {"ymm", "aylik"}, True
    if mode == "auto":
        if mizan.is_period_movement or not mizan.has_balance_sheet:
            return {"ymm", "aylik"}, True
        return {"ymm", "kumulatif", "aylik"}, False
    return {mode}, False


def _build_output_stem(
    input_stem: str, mizan: MizanData, modes: set[str], income_only: bool
) -> str:
    is_monthly = income_only or ("aylik" in modes and "kumulatif" not in modes)
    tag = "ABB" if is_monthly else "YBB"
    company = (
        sanitize_ascii(mizan.company_name) if mizan.company_name else sanitize_ascii(input_stem)
    )
    parts = [tag]
    if mizan.period_yyyymm:
        parts.append(mizan.period_yyyymm)
    if company:
        parts.append(company)
    return "_".join(parts)


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    console = Console()

    input_path = args.input_file.resolve()
    if not input_path.is_file():
        console.print(f"[red]Dosya bulunamadı: {input_path}[/red]")
        return 1

    raw_mizan = read_mizan(input_path)
    modes, income_only = _resolve_modes(args.mode, raw_mizan)
    mizan = filter_income_accounts(raw_mizan) if income_only else raw_mizan
    scope_label = "Aylık 6-8 (Gelir Tablosu)" if income_only else "Tam Mizan (1-9)"
    console.print(
        f"[cyan]Algılanan format:[/cyan] {mizan.detected_mode} | "
        f"Kapsam: {scope_label} | Yaprak hesap: {len(mizan.leaf_rows)} | "
        f"Modlar: {', '.join(sorted(modes))}"
    )

    findings = (
        run_ymm_checks(
            mizan,
            kasa_esik=args.kasa_esik,
            income_only=income_only,
            fuzzy_threshold=args.fuzzy_esik,
        )
        if "ymm" in modes
        else []
    )
    fin = compute_financials(mizan)

    out_stem = _build_output_stem(input_path.stem, mizan, modes, income_only)
    output_xlsx = (
        args.output.resolve()
        if args.output is not None
        else input_path.with_name(f"{out_stem}_Analiz.xlsx")
    )
    write_analysis_excel(findings, fin, modes, output_xlsx, mizan=mizan, title_prefix=out_stem)

    yorum_text = ""
    if not args.no_brief or args.yorum:
        brief_md = build_llm_brief(input_path.name, findings, fin, modes, mizan=mizan)
        if args.yorum:
            try:
                yorum_text = generate_llm_yorum(
                    brief_md,
                    model=args.ollama_model,
                    ollama_url=args.ollama_url,
                )
                if yorum_text:
                    brief_md = (
                        f"{brief_md}\n---\n\n"
                        f"## 3. Yerel LLM YMM Risk Yorumu ({args.ollama_model})\n\n"
                        f"{yorum_text}\n"
                    )
            except Exception as exc:
                console.print(
                    f"[yellow]⚠ Yerel LLM yorumu üretilemedi ({type(exc).__name__}: {exc})[/yellow]"
                )
        if not args.no_brief or yorum_text:
            brief_path = output_xlsx.with_name(f"{out_stem}_LLM_YMM_Ozet.md")
            write_llm_brief(brief_md, brief_path)
            console.print(f"[bold cyan]✓ LLM YMM Özeti:[/bold cyan] {brief_path}")

    if "ymm" in modes:
        tbl = Table(title=f"YMM Analitik Bulgular ({len(findings)})", box=box.SIMPLE_HEAVY)
        tbl.add_column("Seviye", justify="center", no_wrap=True)
        tbl.add_column("Kategori")
        tbl.add_column("Hesap", no_wrap=True)
        tbl.add_column("Açıklama")
        tbl.add_column("Tutar", justify="right", no_wrap=True)
        for f in findings[:25]:
            color = "red" if f.seviye == "KRITIK" else ("yellow" if f.seviye == "UYARI" else "cyan")
            tbl.add_row(
                f"[{color}]{f.seviye}[/{color}]",
                f.kategori,
                f.hesap_kodu,
                f.aciklama,
                f"{f.tutar:,.2f}",
            )
        console.print(tbl)

    if "kumulatif" in modes:
        if fin.ttk376 is not None:
            console.print(
                f"[bold]TTK 376:[/bold] {fin.ttk376.durum} | "
                f"Aktif-Pasif Farkı: {fin.bilanco_fark:,.2f} TL"
            )
        else:
            console.print(
                f"[bold]Dönem Net Sonucu:[/bold] {fin.donem_net_kari:,.2f} TL | "
                f"Aktif-Pasif Farkı: {fin.bilanco_fark:,.2f} TL "
                "(TTK 376: Aylık hareket mizanı / 500 Sermaye yok)"
            )
    else:
        console.print(
            f"[bold]Aylık Gelir Tablosu Özeti:[/bold] Net Satışlar: {fin.net_satislar:,.2f} TL | "
            f"Dönem Net Sonucu: {fin.donem_net_kari:,.2f} TL"
        )

    if yorum_text:
        console.print(
            Panel(
                yorum_text,
                title=f"Yerel LLM YMM Yorumu ({args.ollama_model})",
                border_style="cyan",
            )
        )

    console.print(f"[bold green]✓ Excel Çıktısı:[/bold green] {output_xlsx}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
