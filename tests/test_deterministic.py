"""Tests for the parts that don't use AI. These should always pass, same input -> same output."""

import json

from m2s import REPO_ROOT
from m2s.lint import check_story
from m2s.match import StoryIndex
from m2s.parse import load_transcript, parse_plain, parse_vtt
from m2s.propose import validate
from m2s.stories import load_stories
from m2s.verify import check_quote, verify_items

DATA = REPO_ROOT / "data"
KEY = json.loads((DATA / "answer_key.json").read_text())


def utts():
    return load_transcript(DATA / "transcript.vtt", DATA / "attendees.json")


def test_parse_vtt_ids_speakers_and_sides():
    u = utts()
    assert len(u) == 56
    assert u[0].id == "C001" and u[0].speaker == "Jordan Lee" and u[0].side == "consultant"
    c7 = next(x for x in u if x.id == "C007")
    assert c7.speaker == "Maria Gonzalez" and c7.side == "customer"
    assert "hiring manager role" in c7.text


def test_parse_handles_multiline_cues_and_unknown_speakers():
    vtt = "WEBVTT\n\nabc/1-0\n00:00:01.000 --> 00:00:02.000\n<v Ana>first line\nsecond line</v>\n\n" \
          "abc/2-0\n00:00:03.000 --> 00:00:04.000\nno voice tag here\n"
    u = parse_vtt(vtt)
    assert u[0].text == "first line second line" and u[0].side == "unknown"
    assert u[1].speaker == "Unknown"


def test_parse_plain_text_notes():
    u = parse_plain("Maria Gonzalez: We need ten days.\nrandom line\nSam Okafor: Agreed.", {"Sam Okafor": {"side": "customer"}})
    assert [x.speaker for x in u] == ["Maria Gonzalez", "Sam Okafor"] and u[1].side == "customer"


def test_quote_check_accepts_exact_and_rejects_invented():
    line = "Yeah, that's not enough anymore. With imaging and the vendor delays we need ten business days."
    assert check_quote("we need ten business days", line)[0]
    assert check_quote("We need TEN business days.", line)[0]          # case/punctuation don't matter
    assert not check_quote("we need fifteen business days", line)[0]    # changed fact
    assert not check_quote("ten days", line)[0]                         # too short to mean anything


def test_verify_drops_bad_items_and_fixes_speaker():
    items = [
        {"quote": "we need ten business days", "quote_cue": "C018", "speaker": "Jordan Lee"},  # wrong speaker claimed
        {"quote": "we need a mobile app for new hires", "quote_cue": "C018"},                 # invented
        {"quote": "anything", "quote_cue": "C999"},                                            # line doesn't exist
    ]
    kept, dropped = verify_items(items, utts())
    assert len(kept) == 1 and kept[0]["speaker"] == "Sam Okafor" and kept[0]["side"] == "customer"
    assert len(dropped) == 2


def test_keyword_search_finds_most_stories_but_not_all():
    stories = load_stories(DATA / "stories.xlsx")
    assert len(stories) >= 140
    index = StoryIndex(stories)
    expected = {e["id"].replace("U_", ""): e["story"] for e in KEY["expected"] if e["action"] == "update"}
    found = {
        "laptop_lead": "laptop request lead time ten business days before the start date",
        "welcome_email": "welcome email to personal email three business days before start",
        "account_timing": "create network account two business days before start date disabled",
        "visibility": "only hiring manager role and HR onboarding team can see and submit the catalog item",
    }
    for name, q in found.items():
        top = [s["Number"] for s, _ in index.top(q, k=5)]
        assert expected[name] in top, f"{name}: {expected[name]} not in {top}"
    # Known limit: different wording. This is why shortlist.py exists.
    top = [s["Number"] for s, _ in index.top("department chair approval for faculty hires after the manager", k=5)]
    assert expected["approval"] not in top


def test_candidates_merge_shortlist_and_keyword_results():
    from m2s.propose import candidate_stories
    stories = load_stories(DATA / "stories.xlsx")
    index = StoryIndex(stories)
    item = {"summary": "department chair approval for faculty hires", "quote": "the department chair has to approve too"}
    approval = next(e["story"] for e in KEY["expected"] if e["id"] == "U_approval")
    nums = [s["Number"] for s, _ in candidate_stories(item, index, [approval, "STRY_NOT_REAL"])]
    assert nums[0] == approval and len(nums) == len(set(nums)) <= 7


def test_story_checker():
    good = {
        "short_description": "Offer a loaner laptop when the standard model is out of stock",
        "description": "As a hiring manager, I want to accept a loaner laptop, so that my new hire can work on day one.",
        "acceptance_criteria": ["The New Hire Onboarding catalog item has an 'Accept a loaner' checkbox variable.",
                                "When checked, a task is created for Desktop Support to issue a loaner."],
    }
    assert check_story(good) == []
    bad = {"short_description": "Make it better.", "description": "The system should be fast",
           "acceptance_criteria": ["Fast", "It should be easy and user-friendly for everyone"]}
    w = " | ".join(check_story(bad))
    for expected in ["period", "As a", "too short", "vague", "ServiceNow artifact"]:
        assert expected in w


def test_validate_rejects_targets_it_wasnt_shown_and_empty_updates():
    stories = load_stories(DATA / "stories.xlsx")
    cand = stories[:3]
    item = {"item_id": "I01", "quote": "q", "quote_cue": "C001", "speaker": "x", "side": "customer", "time": "", "summary": "s"}
    p, err = validate({"action": "update", "target_story": "STRY0099999", "changes": {"description": "x"}}, item, cand)
    assert p is None and "wasn't one of the stories" in err
    same = {"description": cand[0]["Description"]}
    p, err = validate({"action": "update", "target_story": cand[0]["Number"], "changes": same, "reason": "r"}, item, cand)
    assert p["action"] == "no_change"


def test_checker_flags_bare_days_and_duplicate_check_ignores_template_words():
    from m2s.lint import jaccard
    story = {"short_description": "At-risk onboarding dashboard",
             "description": "As an HR onboarding coordinator, I want a dashboard, so that I see risks early.",
             "acceptance_criteria": ["The report lists requests starting within 3 days.",
                                     "The dashboard is accessible to the HR team."]}
    w = check_story(story)
    assert any("business" in x for x in w) and any("accessible" in x for x in w)
    # the first live run flagged these as duplicates; they only share template words
    assert jaccard("Add rehire variable to the catalog item", "Add building variable to the catalog item") == 0.0
    assert jaccard("Reactivate the old account for rehires", "Rehire account reactivation branch") > 0
