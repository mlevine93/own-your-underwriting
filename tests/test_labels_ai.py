"""oyu/labels_ai.py: Claude sorts the words, our rules back it up, code does the numbers. No network: the fake client
gives the answers written in each test. Expected numbers are worked by hand from the little files below."""

from __future__ import annotations

import json
import re
from types import SimpleNamespace as NS

import pytest
from fastapi.testclient import TestClient

from oyu import labels_ai as ai
from oyu import web
from oyu.coa import DEFAULT_MAPPING, load_mapping
from oyu.pipeline import process, to_workbook
from oyu.review import review_payload

MONTHS = [f"{m} 2026" for m in ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")]


def t12(income, expense) -> tuple[bytes, str]:
    def row(name, month):
        return ",".join([name, *[str(month)] * 12, str(month * 12)])

    inc, exp = sum(v for _, v in income), sum(v for _, v in expense)
    lines = [",".join(["Account", *MONTHS, "Total"]), "INCOME", *[row(*x) for x in income], row("Total Income", inc),
             "EXPENSES", *[row(*x) for x in expense], row("Total Operating Expenses", exp), row("Net Operating Income", inc - exp)]
    return "\n".join(lines).encode(), "t12.csv"


T12 = t12([("Gross Potential Rent", 10000), ("Zorble Income", 200)], [("Payroll", 2000), ("Critter Control", 100), ("Quuxing", 50), ("Zorble Income", 10)])
RR = (b"Unit,Floorplan,SqFt,Market Rent,Lease Rent,Status,Tenant,Lease Start,Lease End\n"
      b"101,A1,700,1000,950,Occupied,Pat Example,1/1/2026,12/31/2026\n"
      b"102,A1,700,1000,900,In Place,Sam Example,1/1/2026,12/31/2026\n"
      b"103,A1,700,1000,,Turnkey,,,\n", "rr.csv")


class FakeClient:
    """Answers {word: (answer, sure)}; every other word gets the choice our rules gave ("agree")."""

    def __init__(self, answers, stop="end_turn", error=None):
        self.answers, self.stop, self.error, self.prompts = answers, stop, error, []
        self.beta = NS(messages=NS(create=self._create))

    def _create(self, **kw):
        if self.error:
            raise self.error
        prompt = kw["messages"][0]["content"]
        self.prompts.append(prompt)
        items = []
        for n, word in re.findall(r"^(\d+)\. (.*?)(?:  \[.*\])?$", prompt, re.M):
            answer, sure = self.answers.get(word, (AGREE.get(word, "none"), True))
            items.append({"number": int(n), "answer": answer, "sure": sure})
        return NS(stop_reason=self.stop, model="fake-model", content=[NS(type="text", text=json.dumps({"answers": items}))])


AGREE = {"Gross Potential Rent": "gpr", "Payroll": "payroll", "Occupied": "occupied", "In Place": "occupied", "Unit": "unit", "Floorplan": "floorplan",
         "SqFt": "sqft", "Market Rent": "market_rent", "Lease Rent": "rent", "Status": "status", "Tenant": "tenant", "Lease Start": "lease_start",
         "Lease End": "lease_end", "Critter Control": "contract_services", "Zorble Income": "other_income", "Quuxing": "general_admin", "Turnkey": "vacant",
         "Code": "charge_code", "Amount": "charge_amount"}


def metric(report, name):
    return next(m.value for _, m in report.metrics if m.name == name)


def cat(report, label, section):
    return next(i for i in report.t12.items if i.label == label and i.section == section)


def test_off_by_default_and_nothing_is_asked(monkeypatch):
    monkeypatch.setattr(ai, "make_client", lambda *a: pytest.fail("asked Claude without being told to"))
    r = process(rent_roll=RR, t12=T12)
    assert r.labels is None and "labels" not in review_payload(r)
    assert not any("Claude" in f.message for f in r.flags)


def test_sure_answers_are_used_flagged_and_never_change_the_total():
    fake = FakeClient({})
    before, r = process(rent_roll=RR, t12=T12), process(rent_roll=RR, t12=T12, labels_ai=True, ai_client=fake)
    assert next(u for u in before.rent_roll.units if u.unit == "102").status == "unknown"
    assert metric(r, "Physical occupancy") == pytest.approx(2 / 3)
    assert cat(before, "Quuxing", "expense").category == "unmapped_expense"
    q = cat(r, "Quuxing", "expense")
    assert (q.category, q.reason) == ("general_admin", "sorted by Claude (fake-model)")
    assert metric(r, "NOI (T-12)") == metric(before, "NOI (T-12)") == (10200 - 2160) * 12
    changed = [f for f in r.flags if f.severity == "warning" and f.message.startswith("Claude read the")]
    assert any("'Quuxing'" in f.message and f.ref for f in changed) and any("'In Place' (1 unit)" in f.message for f in changed)
    assert not any("'Payroll'" in f.message for f in changed)
    assert to_workbook(r)[:2] == b"PK"


def test_only_words_are_sent():
    fake = FakeClient({})
    process(rent_roll=RR, t12=T12, labels_ai=True, ai_client=fake)
    sent = "\n".join(p.split("Labels:")[1] for p in fake.prompts)
    words = set(re.findall(r"^\d+\. (.*)$", sent, re.M))
    assert words == {"Gross Potential Rent  [income]", "Zorble Income  [income]", "Payroll  [expense]", "Critter Control  [expense]", "Quuxing  [expense]",
                     "Zorble Income  [expense]", "Occupied", "In Place", "Turnkey", "Unit", "Floorplan", "SqFt", "Market Rent", "Lease Rent", "Status",
                     "Tenant", "Lease Start", "Lease End"}
    for private in ("Example", "101", "950", "10000", "2026", "rr.csv", "t12.csv"):
        assert private not in "\n".join(fake.prompts)


def test_unsure_answers_wait_for_you_unless_our_rules_agree():
    fake = FakeClient({"Quuxing": ("utilities", False), "Payroll": ("payroll", False), "Turnkey": ("vacant", False)})
    r = process(rent_roll=RR, t12=T12, labels_ai=True, ai_client=fake)
    assert cat(r, "Quuxing", "expense").category == "unmapped_expense"
    assert {a["label"] for a in r.labels if a["ask"]} == {"Quuxing", "Turnkey", "Zorble Income"}  # as an expense it would change NOI
    f = next(f for f in r.flags if "3 word(s) need you" in f.message)
    assert "'Quuxing' (its guess: Utilities)" in f.message
    shown = review_payload(r)["labels"]["ask"]
    assert {(w["label"], w["rules"], w["guess"]) for w in shown} == {("Quuxing", "no answer", "Utilities"), ("Turnkey", "no answer", "vacant"),
                                                                      ("Zorble Income", "no answer", "Other income")}


def test_your_pick_is_used_and_nothing_is_asked_twice():
    first = process(rent_roll=RR, t12=T12, labels_ai=True, ai_client=FakeClient({"Quuxing": ("utilities", False)}))
    answers = json.loads(json.dumps(first.labels))  # what the browser holds
    next(a for a in answers if a["label"] == "Quuxing").update(answer="marketing", by="you", ask=False)
    again = FakeClient({})
    r = process(rent_roll=RR, t12=T12, labels_ai=True, label_answers=ai.read_answers(answers), ai_client=again)
    assert again.prompts == [] and cat(r, "Quuxing", "expense").category == "marketing"


def test_answers_saved_in_the_mapping_file_are_not_asked_again():
    first = process(rent_roll=RR, t12=T12, labels_ai=True, ai_client=FakeClient({"Turnkey": ("vacant", False)}))
    saved = load_mapping(ai.learn(DEFAULT_MAPPING, first.labels).to_csv(), "mine.csv")
    assert saved.words["status"] == {"occupied": "occupied", "in place": "occupied"}
    assert saved.section_lines["income", "zorble income"] == "other_income"
    fake = FakeClient({})
    r = process(rent_roll=RR, t12=T12, mapping=saved, labels_ai=True, ai_client=fake)
    # Only the two words still waiting for a pick go out again.
    assert sorted(p.split("Labels:\n")[1] for p in fake.prompts) == ["0. Turnkey", "0. Zorble Income  [expense]"]
    alone = process(rent_roll=RR, t12=T12, mapping=saved)  # and the file works with AI off
    assert metric(alone, "Physical occupancy") == metric(r, "Physical occupancy") == pytest.approx(2 / 3)
    assert cat(alone, "Quuxing", "expense").category == "general_admin"


def test_one_name_can_mean_two_things_in_two_sections():
    r = process(t12=T12, labels_ai=True, ai_client=FakeClient({}))
    a = next(a for a in r.labels if a["label"] == "Zorble Income" and a["section"] == "expense")
    a.update(answer="general_admin", by="you", ask=False)
    r = process(t12=T12, label_answers=r.labels)
    assert cat(r, "Zorble Income", "income").category == "other_income" and cat(r, "Zorble Income", "expense").category == "general_admin"


def test_below_noi_lines_and_your_own_rules_are_never_sent():
    f = t12([("Rent", 1000)], [("Payroll", 100), ("Widget Fees", 10), ("Capital Improvements", 50), ("Zed", 5)])
    mine = load_mapping(DEFAULT_MAPPING.to_csv() + "keyword,widget,marketing\nline,Zed,utilities\n", "mine.csv")
    fake = FakeClient({"Rent": ("gpr", True)})
    process(t12=f, mapping=mine, labels_ai=True, ai_client=fake)
    assert re.findall(r"^\d+\. (.*)$", fake.prompts[0], re.M) == ["Rent  [income]", "Payroll  [expense]"]


@pytest.mark.parametrize("answer", ["one_time", "below_line", "other_income"])
def test_claude_never_changes_noi_on_its_own(answer):
    before, r = process(t12=T12), process(t12=T12, labels_ai=True, ai_client=FakeClient({"Payroll": (answer, True), "Critter Control": (answer, True)}))
    assert metric(r, "NOI (T-12)") == metric(before, "NOI (T-12)") and cat(r, "Payroll", "expense").category == "payroll"
    assert {"Payroll", "Critter Control"} <= {a["label"] for a in r.labels if a["ask"]}


CHARGES = (b"Unit,Floorplan,SqFt,Market Rent,Status,Code,Amount\n"
           b"101,A1,700,1000,Occupied,resapt,900\n,,,,,petz,25\n"
           b"102,A1,700,1000,Occupied,resapt,950\n", "rr.csv")


def test_a_charge_code_our_rules_miss_becomes_rent():
    before = process(rent_roll=CHARGES)
    assert [u.rent for u in before.rent_roll.units] == [None, None]
    fake = FakeClient({"resapt": ("rent", True), "petz": ("other", True)})
    r = process(rent_roll=CHARGES, labels_ai=True, ai_client=fake)
    assert [u.rent for u in r.rent_roll.units] == [900, 950] and [u.other_charges for u in r.rent_roll.units] == [25, 0]
    assert any("charge code 'resapt' as rent; our rules said other charge" in f.message for f in r.flags)


def test_a_column_our_rules_miss_and_two_columns_that_both_claim_rent():
    rr = (b"Unit,Floorplan,SqFt,Street Price,Lease Rent,Billed,Status\n101,A1,700,1000,950,975,Occupied\n102,A1,700,1100,980,990,Occupied\n", "rr.csv")
    assert process(rent_roll=rr).rent_roll.units[0].market_rent is None
    r = process(rent_roll=rr, labels_ai=True, ai_client=FakeClient({"Street Price": ("market_rent", True), "Billed": ("rent", True)}))
    assert [(u.market_rent, u.rent) for u in r.rent_roll.units] == [(1000, 950), (1100, 980)]
    billed = next(a for a in r.labels if a["label"] == "Billed")
    assert billed["ask"] and billed["guess"] == "rent"
    billed.update(answer="rent", by="you", ask=False)
    mine = process(rent_roll=rr, label_answers=r.labels)
    assert [u.rent for u in mine.rent_roll.units] == [975, 990]
    kept = process(rent_roll=rr, mapping=load_mapping(ai.learn(DEFAULT_MAPPING, r.labels).to_csv()))
    assert [(u.market_rent, u.rent) for u in kept.rent_roll.units] == [(1000, 975), (1100, 990)]


@pytest.mark.parametrize("client, why", [
    (FakeClient({}, stop="refusal"), "Claude declined"),
    (FakeClient({}, stop="max_tokens"), "cut off"),
    (FakeClient({}, error=TypeError("Could not resolve authentication method")), "no working API key"),
])
def test_when_claude_cant_run_our_rules_do_the_deal(client, why):
    plain, r = process(rent_roll=RR, t12=T12), process(rent_roll=RR, t12=T12, labels_ai=True, ai_client=client)
    assert [m.value for _, m in r.metrics] == [m.value for _, m in plain.metrics]
    assert any(f.severity == "warning" and why in f.message and "our rules alone" in f.message for f in r.flags)


def test_a_word_claude_skips_is_asked_not_guessed():
    fake = FakeClient({})
    real = fake._create

    def short(**kw):
        resp = real(**kw)
        got = [a for a in json.loads(resp.content[0].text)["answers"] if a["number"] != 0]
        resp.content[0].text = json.dumps({"answers": got + [{"number": 99, "answer": "gpr", "sure": True}]})
        return resp

    fake.beta.messages.create = short
    r = process(t12=T12, labels_ai=True, ai_client=fake)
    gpr = next(a for a in r.labels if a["label"] == "Gross Potential Rent")
    assert gpr["ask"] and gpr["guess"] is None and cat(r, "Gross Potential Rent", "income").category == "gpr"


# ---------------------------------------------------------------- the web page

def files():
    return {"rent_roll": (RR[1], RR[0]), "t12": (T12[1], T12[0])}


def test_web_page_asks_once_and_reuses_the_answers(monkeypatch):
    fake, keys = FakeClient({"Quuxing": ("utilities", False)}), []
    monkeypatch.setattr(ai, "make_client", lambda key=None: keys.append(key) or fake)
    c = TestClient(web.app)
    d = c.post("/api/review", files=files(), data={"overrides": json.dumps({"__labels__": {"ask": True, "key": "sk-test", "answers": []}})}).json()
    assert keys == ["sk-test"] and "sk-test" not in json.dumps(d) and len(fake.prompts) == 3
    words = d["labels"]["answers"]
    pick = next(w for w in d["labels"]["ask"] if w["label"] == "Quuxing")
    words[pick["i"]].update(answer="marketing", by="you", ask=False)
    ov = json.dumps({"__labels__": {"answers": words}, "__units__": {"103": "vacant"}})
    d2 = c.post("/api/review", files=files(), data={"overrides": ov}).json()
    assert next(x for x in d2["lines"] if x["label"] == "Quuxing")["category"] == "marketing"
    assert c.post("/process", files=files(), data={"overrides": ov}).content[:2] == b"PK"
    csv = c.post("/api/mapping", files=files(), data={"overrides": ov}).text
    assert "expense_line,quuxing,marketing" in csv and "status,in place,occupied" in csv
    assert len(fake.prompts) == 3  # nothing asked again


def test_web_says_what_is_sent_and_only_this_computer_can_ask(monkeypatch):
    page = TestClient(web.app).get("/").text
    assert "Let Claude sort the words" in page and "No dollar amounts" in page and "Anthropic" in page
    assert not re.search(r'id="labels-on"[^>]*checked', page)
    monkeypatch.setattr(ai, "make_client", lambda key=None: pytest.fail("asked from another computer"))
    away = TestClient(web.app, client=("10.0.0.9", 5000))
    assert "labels-on\"" not in away.get("/").text
    r = away.post("/api/review", files=files(), data={"overrides": json.dumps({"__labels__": {"ask": True}})})
    assert r.status_code == 403


def test_a_tampered_answer_is_refused():
    bad = [{"kind": "t12", "label": "Payroll", "section": "expense", "answer": "=HACK()", "by": "you"}]
    r = TestClient(web.app).post("/api/review", files=files(), data={"overrides": json.dumps({"__labels__": {"answers": bad}})})
    assert r.status_code == 422


def test_the_hosted_page_never_offers_it():
    page = web.render_page(scrub=False)
    assert 'id="labels-on"' not in page and 'id="words"' not in page


def test_command_line_writes_the_answers_to_a_mapping_file(tmp_path, monkeypatch, capsys):
    from oyu import cli

    monkeypatch.setattr(ai, "make_client", lambda *a: FakeClient({}))
    (tmp_path / "t12.csv").write_bytes(T12[0])
    out = tmp_path / "map.csv"
    cli.main(["--t12", str(tmp_path / "t12.csv"), "--labels-ai", "--export-mapping", str(out), "--out", str(tmp_path / "o.xlsx")])
    assert "No dollar amounts" in capsys.readouterr().err
    assert load_mapping(out.read_bytes()).section_lines["expense", "quuxing"] == "general_admin" and (tmp_path / "o.xlsx").exists()


def test_every_choice_is_one_the_mapping_file_takes():
    rows = [f"{k},some word,{a}" for k in ("status", "charge", "header") for a in ai.CHOICES[k]]
    load_mapping("type,match,category\n" + "\n".join(rows))
    with pytest.raises(ValueError, match="a status should be one of"):
        load_mapping("type,match,category\nstatus,foo,rent\n")
