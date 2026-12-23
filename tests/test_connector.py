"""oyu-mcp, the Claude / ChatGPT connector (oyu/connector.py): the tools run our code and hand back its numbers.

Expected values come from samples/expected.json (Larkspur Flats) and samples/wrenfield-commons/expected.json /
ANSWER_KEY.md (Wrenfield Commons), not from running the parser. The MCP calls go through the official SDK's client,
in-process, and once over real stdio, the way Claude Code starts the server."""

from __future__ import annotations

import asyncio
import io
import json
import shutil
import sys
from pathlib import Path

import pytest

pytest.importorskip("mcp")

from mcp import Client, StdioServerParameters  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

import oyu.connector as connector  # noqa: E402
from oyu.connector import Connector, build_server, fetch_attachment  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ROOT / "samples"
WREN = SAMPLES / "wrenfield-commons"
LARK = json.loads((SAMPLES / "expected.json").read_text())
WEXP = json.loads((WREN / "expected.json").read_text())
CLAIM = WEXP["t12"]["one_time_items"]["Insurance Claim Proceeds"]


@pytest.fixture
def deal_dir(tmp_path):
    for f in ("larkspur-flats-rent-roll.xlsx", "larkspur-flats-t12.xlsx", "larkspur-flats-t12.csv"):
        shutil.copy(SAMPLES / f, tmp_path / f)
    for f in ("rent-roll.xlsx", "t12.xlsx", "om.pdf", "ar-aging.xlsx"):
        shutil.copy(WREN / f"wrenfield-commons-{f}", tmp_path / f"wrenfield-commons-{f}")
    return tmp_path


def call(server, *calls):
    """Run tool calls through the MCP client; returns each result."""
    async def go():
        out = []
        async with Client(server) as c:
            for name, args in calls:
                out.append(await c.call_tool(name, args))
        return out
    return asyncio.run(go())


def metric(result, name):
    return next(m["value"] for m in result["metrics"] if m["name"] == name)


def test_tools_and_rules_are_listed():
    async def go():
        async with Client(build_server(Connector())) as c:
            return c.instructions, (await c.list_tools()).tools
    instructions, tools = asyncio.run(go())
    assert {t.name for t in tools} == {"underwrite_deal", "review_flags", "remap_lines", "save_mapping", "make_ic_memo"}
    assert "The math is never AI" in instructions and "errors" in instructions
    by = {t.name: t for t in tools}
    assert by["review_flags"].annotations.read_only_hint is True
    assert by["underwrite_deal"].annotations.read_only_hint is False  # writes a workbook
    # The Claude directory needs a title and read-only / destructive hints on every tool.
    for t in tools:
        assert t.title, t.name
        assert t.annotations.read_only_hint is not None and t.annotations.destructive_hint is not None, t.name


def test_larkspur_numbers_come_back_with_their_cells(deal_dir):
    (r,) = call(build_server(Connector()), ("underwrite_deal", {
        "rent_roll": str(deal_dir / "larkspur-flats-rent-roll.xlsx"), "t12": str(deal_dir / "larkspur-flats-t12.xlsx")}))
    assert not r.is_error
    d = r.structured_content
    assert d["error_count"] == 0 and d["errors"] == []
    assert metric(d, "Total units") == LARK["rent_roll"]["total_units"]
    assert metric(d, "NOI (T-12)") == pytest.approx(LARK["t12"]["noi"])
    assert metric(d, "NOI (T-3 annualized)") == pytest.approx(LARK["t12"]["noi_t3"])
    noi = next(m for m in d["headline"] if m["name"] == "NOI (T-12)")
    assert noi["text"] == "487,916" and noi["basis"]
    units = next(m for m in d["metrics"] if m["name"] == "Total units")
    assert "Rent Roll!A5" in units["basis"]  # the cells it came from
    assert any("ties to the file's own total" in t["check"] for t in d["tie_outs"])
    wb = Path(d["workbook"])
    assert wb.parent == deal_dir and wb.name == "Larkspur Flats (sample data) underwriting.xlsx"
    assert "Deal Summary" in load_workbook(wb, read_only=True).sheetnames


def test_never_overwrites_a_workbook(deal_dir):
    args = {"rent_roll": str(deal_dir / "larkspur-flats-rent-roll.xlsx")}
    (wb := deal_dir / "Larkspur Flats (sample data) underwriting.xlsx").write_bytes(b"my edited model")
    (r,) = call(build_server(Connector()), ("underwrite_deal", args))
    assert r.structured_content["workbook"].endswith("underwriting (2).xlsx")
    assert wb.read_bytes() == b"my edited model"


def test_a_tie_out_miss_is_an_error_listed_first(deal_dir):
    # Change the T-12's printed NOI total: our NOI no longer ties to it.
    p = deal_dir / "larkspur-flats-t12.csv"
    p.write_text(p.read_text().replace(",487916.18", ",487000.00"))
    (r,) = call(build_server(Connector()), ("underwrite_deal", {"t12": str(p)}))
    d = r.structured_content
    assert d["error_count"] >= 1 and any("NOI" in e["message"] for e in d["errors"])
    keys = list(d)
    assert keys.index("errors") < keys.index("warnings") < keys.index("headline") < keys.index("metrics")


def test_wrenfield_package_remap_and_saved_mapping(deal_dir):
    w = lambda f: str(deal_dir / f"wrenfield-commons-{f}")
    server = build_server(Connector())
    first, flags, bad_cat, bad_line, remap, saved = call(
        server,
        ("underwrite_deal", {"rent_roll": w("rent-roll.xlsx"), "t12": w("t12.xlsx"), "offering_memo": w("om.pdf"), "ar_aging": w("ar-aging.xlsx")}),
        ("review_flags", {"deal_id": "deal-1"}),
        ("remap_lines", {"deal_id": "deal-1", "lines": {"Insurance Claim Proceeds": "not_a_category"}}),
        ("remap_lines", {"deal_id": "deal-1", "lines": {"No Such Line": "one_time"}}),
        ("remap_lines", {"deal_id": "deal-1", "lines": {"Insurance Claim Proceeds": "one_time"}}),
        ("save_mapping", {"deal_id": "deal-1"}),
    )
    d = first.structured_content
    assert d["property"].startswith(WEXP["property"])  # printed as "Wrenfield Commons (wrnfld)": the Yardi code stays, as printed
    assert metric(d, "Total units") == WEXP["rent_roll"]["total_units"]
    assert metric(d, "NOI (T-12)") == pytest.approx(WEXP["t12"]["noi"])
    assert any(m["section"] == "A/R aging" for m in d["metrics"])
    assert {"Broker vs Actual", "AR Aging"} <= set(load_workbook(d["workbook"], read_only=True).sheetnames)
    assert any(c["key"] == "one_time" for c in flags.structured_content["categories"])
    assert bad_cat.is_error and "isn't a category" in bad_cat.content[0].text
    assert bad_line.is_error and "No T-12 line" in bad_line.content[0].text
    rm = remap.structured_content
    assert metric(rm, "NOI (T-12)") == pytest.approx(WEXP["t12"]["noi"] - CLAIM)
    noi = next(c for c in rm["changed"] if c["name"] == "NOI (T-12)")
    assert noi["before"] == pytest.approx(WEXP["t12"]["noi"]) and noi["after"] == pytest.approx(WEXP["t12"]["noi"] - CLAIM)
    assert rm["workbook"] == d["workbook"] and rm["lines_you_remapped"] == {"Insurance Claim Proceeds": "one_time"}
    csv = Path(saved.structured_content["mapping_file"])
    assert "Insurance Claim Proceeds,one_time" in csv.read_text().replace("insurance claim proceeds", "Insurance Claim Proceeds")
    # The saved mapping carries the choice to the next deal.
    (again,) = call(build_server(Connector()), ("underwrite_deal", {"t12": w("t12.xlsx"), "mapping_csv": str(csv)}))
    assert metric(again.structured_content, "NOI (T-12)") == pytest.approx(WEXP["t12"]["noi"] - CLAIM)


def test_review_flags_returns_every_t12_line_so_claude_can_suggest(tmp_path):
    # "Management Consultants" holds the keyword "management", so the rules file it under the management fee with no
    # warning. Claude can only catch that if it sees the line; "Exterminating" matches no rule and is marked.
    months = [f"{m} 2026" for m in "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()]
    rows = [["", *months, "Total"], ["Income"], ["Gross Potential Rent", *[10000] * 12, 120000], ["Total Income", *[10000] * 12, 120000],
            ["Expenses"], ["Management Consultants", *[200] * 12, 2400], ["Exterminating", *[100] * 12, 1200],
            ["Total Expenses", *[300] * 12, 3600], ["Net Operating Income", *[9700] * 12, 116400]]
    p = tmp_path / "t12.csv"
    p.write_text("\n".join(",".join(map(str, r)) for r in rows))
    c = Connector()
    c.underwrite_deal(t12=str(p))
    lines = {x["label"]: x for x in c.review_flags("deal-1")["t12_lines"]}
    assert list(lines) == ["Gross Potential Rent", "Management Consultants", "Exterminating"]
    assert lines["Exterminating"]["needs_check"] is True
    assert lines["Management Consultants"]["needs_check"] is False
    assert lines["Management Consultants"]["category"] == "management_fee" and lines["Management Consultants"]["cell"]
    # Looking changes nothing; approved suggestions go through remap_lines and NOI holds (both stay expenses).
    d = c.remap_lines("deal-1", {"Management Consultants": "general_admin", "Exterminating": "contract_services"})
    assert metric(d, "NOI (T-12)") == 116400
    after = {x["label"]: x["category"] for x in c.review_flags("deal-1")["t12_lines"]}
    assert after == {"Gross Potential Rent": "gpr", "Management Consultants": "general_admin", "Exterminating": "contract_services"}


def test_claude_is_told_to_suggest_and_to_wait_for_approval():
    for plugin in ("own-your-underwriting-mcp", "own-your-underwriting"):
        skill = (ROOT / "plugin" / plugin / "skills" / "underwrite-deal" / "SKILL.md").read_text()
        assert "your suggestion" in skill and "approve" in skill and "Don't decide for them" not in skill, plugin
    assert "suggest a category" in connector.INSTRUCTIONS and "after the user agrees" in connector.INSTRUCTIONS


def test_unit_status_change(deal_dir):
    c = Connector()
    d = c.underwrite_deal(rent_roll=str(deal_dir / "larkspur-flats-rent-roll.xlsx"))
    occ = metric(d, "Occupied units")
    vacant_unit = next(u.unit for u in c.deals["deal-1"].report.rent_roll.units if u.status == "vacant")
    after = c.remap_lines("deal-1", unit_status={vacant_unit: "occupied"})
    assert metric(after, "Occupied units") == occ + 1
    with pytest.raises(ValueError, match="one of"):
        c.remap_lines("deal-1", unit_status={vacant_unit: "rented"})


def test_ic_memo_from_the_deal(deal_dir):
    (_, r) = call(build_server(Connector()),
                  ("underwrite_deal", {"rent_roll": str(deal_dir / "larkspur-flats-rent-roll.xlsx"), "t12": str(deal_dir / "larkspur-flats-t12.xlsx")}),
                  ("make_ic_memo", {"deal_id": "deal-1"}))
    d = r.structured_content
    assert [Path(p).suffix for p in d["files_written"]] == [".docx", ".md", ".pptx"]
    assert all(Path(p).parent == deal_dir for p in d["files_written"])
    noi = next(f for f in d["headline_numbers"] if f["label"] == "NOI (T-12)")
    assert noi["value"] == pytest.approx(LARK["t12"]["noi"]) and noi["cell"].startswith("Deal Summary!")
    price = next(f for f in d["headline_numbers"] if f["label"] == "Purchase price")
    assert price["value"] is None and price["text"] == "\u2014"  # no price typed: a dash, never a guess


def test_paths_outside_allowed_folders_are_refused(deal_dir, tmp_path_factory):
    other = tmp_path_factory.mktemp("allowed")
    c = Connector(allow_dirs=[other], out_dir=other)
    with pytest.raises(ValueError, match="only reads files under"):
        c.underwrite_deal(rent_roll=str(deal_dir / "larkspur-flats-rent-roll.xlsx"))
    with pytest.raises(ValueError, match="only reads files under"):
        Connector(allow_dirs=[]).underwrite_deal(rent_roll=str(deal_dir / "larkspur-flats-rent-roll.xlsx"))
    shutil.copy(deal_dir / "larkspur-flats-rent-roll.xlsx", other / "rr.xlsx")
    assert Path(c.underwrite_deal(rent_roll=str(other / "rr.xlsx"))["workbook"]).parent == other


# ---------------------------------------------------------------------- ChatGPT


def test_chatgpt_file_params_follow_the_apps_sdk_shape():
    async def go():
        async with Client(build_server(Connector(allow_dirs=[]), chatgpt=True)) as c:
            return (await c.list_tools()).tools
    t = next(t for t in asyncio.run(go()) if t.name == "underwrite_attached")
    assert t.meta["openai/fileParams"] == ["rent_roll", "t12", "offering_memo", "ar_aging", "tax_bill", "insurance_quote", "loan_quote"]
    f = t.input_schema["$defs"]["OpenAIFile"]
    assert set(f["properties"]) == {"download_url", "file_id", "mime_type", "file_name"}
    assert sorted(f["required"]) == ["download_url", "file_id"] and f["additionalProperties"] is False


class _Resp(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def test_fetch_attachment_is_https_only_and_in_memory():
    data = (SAMPLES / "larkspur-flats-t12.csv").read_bytes()
    seen = []
    opener = lambda req, timeout: (seen.append(req.full_url), _Resp(data))[1]
    got = fetch_attachment({"download_url": "https://files.example/abc", "file_id": "f1", "file_name": "../../t12.csv"}, opener)
    assert got == (data, "t12.csv") and seen == ["https://files.example/abc"]
    assert fetch_attachment({"download_url": "https://x/y", "file_id": "f2", "mime_type": "application/pdf"}, opener)[1] == "f2.pdf"
    with pytest.raises(ValueError, match="https"):
        fetch_attachment({"download_url": "http://files.example/abc", "file_id": "f1"}, opener)
    with pytest.raises(ValueError, match="over"):
        fetch_attachment({"download_url": "https://x/y", "file_id": "f3"}, lambda req, timeout: _Resp(b"x" * (connector.MAX_DOWNLOAD + 1)))


def test_chatgpt_attachments_never_touch_disk(tmp_path, monkeypatch):
    files = {"rr": SAMPLES / "larkspur-flats-rent-roll.xlsx", "t12": SAMPLES / "larkspur-flats-t12.xlsx"}
    monkeypatch.setattr(connector, "fetch_attachment", lambda f: (files[f["file_id"]].read_bytes(), f["file_name"]))
    out = tmp_path / "out"
    (r,) = call(build_server(Connector(allow_dirs=[], out_dir=out), chatgpt=True), ("underwrite_attached", {
        "rent_roll": {"download_url": "https://x/1", "file_id": "rr", "file_name": "rr.xlsx"},
        "t12": {"download_url": "https://x/2", "file_id": "t12", "file_name": "t12.xlsx"}}))
    d = r.structured_content
    assert metric(d, "NOI (T-12)") == pytest.approx(LARK["t12"]["noi"])
    assert [p.name for p in out.iterdir()] == ["Larkspur Flats (sample data) underwriting.xlsx"]  # the workbook only
    # The memo can be made from that workbook: the output folder is readable even with no --allow-dir.
    memo = Connector(allow_dirs=[], out_dir=out).make_ic_memo(workbook=d["workbook"], memo=False, deck=False)
    assert [Path(p).name for p in memo["files_written"]] == ["Larkspur Flats (sample data) underwriting IC memo.md"]


def test_stdio_server_starts_like_claude_code_starts_it(deal_dir):
    """The real thing: `python -m oyu.connector` over stdio, as the plugin's .mcp.json runs it."""
    params = StdioServerParameters(command=sys.executable, args=["-m", "oyu.connector"], cwd=str(ROOT))

    async def go():
        async with Client(params) as c:
            names = {t.name for t in (await c.list_tools()).tools}
            r = await c.call_tool("underwrite_deal", {"t12": str(deal_dir / "larkspur-flats-t12.xlsx")})
            return names, r
    names, r = asyncio.run(go())
    assert "underwrite_attached" not in names  # the ChatGPT tool is for --http only
    assert metric(r.structured_content, "NOI (T-12)") == pytest.approx(LARK["t12"]["noi"])


def test_plugin_files_point_at_the_server():
    plugin = ROOT / "plugin" / "own-your-underwriting-mcp"
    manifest = json.loads((plugin / ".claude-plugin" / "plugin.json").read_text())
    assert manifest["name"] == "own-your-underwriting-mcp" and manifest["version"]
    servers = json.loads((plugin / ".mcp.json").read_text())["mcpServers"]
    assert servers["own-your-underwriting"]["command"] == "oyu-mcp"
    skill = (plugin / "skills" / "underwrite-deal" / "SKILL.md").read_text()
    assert skill.startswith("---\nname: underwrite-deal\ndescription:")
    for tool in ("underwrite_deal", "review_flags", "remap_lines", "save_mapping", "make_ic_memo"):
        assert tool in skill
    market = json.loads((ROOT / ".claude-plugin" / "marketplace.json").read_text())
    assert [(p["name"], p["source"]) for p in market["plugins"]] == [
        ("own-your-underwriting", "./plugin/own-your-underwriting"),
        ("own-your-underwriting-mcp", "./plugin/own-your-underwriting-mcp")]


def test_directory_plugin_is_skills_only_and_uses_real_cli_flags():
    """The Claude directory takes local MCP servers and command hooks only from Verified organizations,
    so the listed plugin is one skill that runs the oyu command. Its flags and category keys must exist."""
    import re
    from oyu import coa, cli
    plugin = ROOT / "plugin" / "own-your-underwriting"
    manifest = json.loads((plugin / ".claude-plugin" / "plugin.json").read_text())
    assert manifest["name"] == "own-your-underwriting" and manifest["license"]
    assert not (plugin / ".mcp.json").exists() and not (plugin / "hooks").exists()
    # Fields outside the directory's allowed list (e.g. "network") are accepted only from Verified organizations.
    assert set(manifest) <= {"name", "displayName", "version", "description", "author", "license", "keywords"}
    assert sorted(p.name for p in (plugin / "skills").iterdir()) == ["underwrite-deal"]
    assert (plugin / "LICENSE").exists() and len((plugin / "README.md").read_text().split()) >= 40
    skill = (plugin / "skills" / "underwrite-deal" / "SKILL.md").read_text()
    assert skill.startswith("---\nname: underwrite-deal\ndescription:")
    import contextlib, io
    help_text = io.StringIO()
    with contextlib.redirect_stdout(help_text), pytest.raises(SystemExit):
        cli.main(["--help"])
    for flag in set(re.findall(r"`?(--[a-z][a-z0-9-]*)", skill)) - {"--market-"}:
        assert flag in help_text.getvalue(), flag
    # The directory's policy check refuses a skill that installs the code itself or an unpinned install.
    assert "pip install" not in skill and "uvx" not in skill and "npx" not in skill
    readme = (plugin / "README.md").read_text()
    pins = re.findall(r'pip install "own-your-underwriting @ git\+https://github\.com/mlevine93/own-your-underwriting@([0-9a-f]+)"', readme)
    assert pins and all(len(p) == 40 for p in pins)
    keys = re.search(r"The category keys are: (.*)\.", skill).group(1)
    assert {k.strip("` ") for k in keys.split(",")} <= set(coa.CATEGORY_NAMES)
