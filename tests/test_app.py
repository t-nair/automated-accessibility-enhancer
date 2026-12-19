import io
import shutil
import os
import sys
import json
from datetime import datetime

import pytest
from werkzeug.datastructures import FileStorage

# make sure the tests can import the project files from the folder above
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app as app_module
import storage_local as storage_module

FIXTURE_FOLDER = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Error Test PPTX")

MY_OWNER_ID = "owner-doing-the-testing"
SOMEONE_ELSE = "a-different-visitor"
CSRF_TOKEN = "token-for-the-testing-browser"


@pytest.fixture
def client(tmp_path, monkeypatch):
    uploads = tmp_path / "uploads"
    processed = tmp_path / "processed"
    data = tmp_path / "data"
    uploads.mkdir()
    processed.mkdir()
    data.mkdir()

    monkeypatch.setattr(storage_module, "UPLOAD_FOLDER", str(uploads))
    monkeypatch.setattr(storage_module, "PROCESSED_FOLDER", str(processed))
    monkeypatch.setattr(storage_module, "DATABASE_FILE", str(data / "submissions.db"))

    # so a submissions.json sitting in the real data folder is never read into a test,
    # and no test writes a key into it
    monkeypatch.setattr(storage_module, "OLD_SUBMISSIONS_FILE", str(data / "submissions.json"))
    monkeypatch.setattr(storage_module, "SECRET_KEY_FILE", str(data / "secret_key.txt"))

    storage_module.setup()

    # the real pipeline is slow and needs a GPU, so tests only check that files get queued
    queued = []
    monkeypatch.setattr(app_module, "start_processing", lambda submission_id, saved_name: queued.append(submission_id))
    monkeypatch.setattr(app_module, "restart_processing", lambda submission_id, saved_name: queued.append(submission_id))

    app_module.app.config["TESTING"] = True
    test_client = app_module.app.test_client()
    test_client.queued = queued

    # pretend this browser has already been given an id
    with test_client.session_transaction() as browser_session:
        browser_session["owner_id"] = MY_OWNER_ID
        browser_session["csrf_token"] = CSRF_TOKEN

    # every real form sends the token, so tests do too unless they pass their own
    post_without_token = test_client.post

    def post_with_token(url, data=None, **kwargs):
        return post_without_token(url, data={"csrf_token": CSRF_TOKEN, **(data or {})}, **kwargs)

    test_client.post = post_with_token
    test_client.post_without_token = post_without_token

    return test_client


def make_upload(filename):
    path = os.path.join(FIXTURE_FOLDER, filename)

    with open(path, "rb") as f:
        contents = f.read()

    return (io.BytesIO(contents), filename)


def add_submission(submission_id="abc12345", owner_id=MY_OWNER_ID, status="done", **extras):
    submission = {
        "id": submission_id,
        "owner_id": owner_id,
        "original_filename": "Lecture.pptx",
        "saved_filename": submission_id + "_Lecture.pptx",
        "status": status,
        "alt_text_filename": submission_id + "_Lecture_alt_text",
        "error_message": None,
        "error_steps": None,
        "retry_count": 0,
        "submitted_at": "2026-08-20 10:00",
    }
    submission.update(extras)
    storage_module.add_submission(submission)

    return submission


def copy_into(source_name, target_path):
    with open(os.path.join(FIXTURE_FOLDER, source_name), "rb") as f:
        contents = f.read()

    with open(target_path, "wb") as f:
        f.write(contents)


def test_a_submission_can_be_read_back(client):
    add_submission("read0001")

    assert storage_module.get_submission("read0001")["original_filename"] == "Lecture.pptx"


def test_an_unknown_submission_is_none(client):
    assert storage_module.get_submission("nosuchid") is None


def test_error_steps_survive_being_stored(client):
    add_submission("step0001", error_steps=["First thing", "Second thing"])

    assert storage_module.get_submission("step0001")["error_steps"] == ["First thing", "Second thing"]


def test_updating_a_submission_changes_it(client):
    add_submission("edit0001", status="queued")
    storage_module.update_submission("edit0001", {"status": "done"})

    assert storage_module.get_submission("edit0001")["status"] == "done"


def test_completed_pdf_can_record_little_forest_score_without_changing_status(client):
    add_submission(
        "forest01",
        original_filename="Lecture.pdf",
        saved_filename="forest01_Lecture.pdf",
        status="done",
    )

    response = client.post(
        "/little-forest-score/forest01",
        data={"little_forest_score": "47"},
        follow_redirects=True,
    )

    saved = storage_module.get_submission("forest01")
    assert response.status_code == 200
    assert saved["little_forest_score"] == 47
    assert saved["little_forest_scored_at"]
    assert saved["status"] == "done"
    assert b"47/100" in response.data


@pytest.mark.parametrize("score", ["", "-1", "101", "45.5", "words"])
def test_little_forest_score_must_be_a_whole_percentage(client, score):
    add_submission(
        "forest02",
        original_filename="Lecture.pdf",
        saved_filename="forest02_Lecture.pdf",
        status="done",
    )

    response = client.post(
        "/little-forest-score/forest02",
        data={"little_forest_score": score},
        follow_redirects=True,
    )

    assert b"whole number from 0 to 100" in response.data
    assert storage_module.get_submission("forest02")["little_forest_score"] is None


def test_little_forest_grade_is_only_offered_after_pdf_finishes(client):
    add_submission(
        "forest03",
        original_filename="Lecture.pdf",
        saved_filename="forest03_Lecture.pdf",
        status="processing",
    )

    response = client.post(
        "/little-forest-score/forest03",
        data={"little_forest_score": "88"},
        follow_redirects=True,
    )

    assert b"only be recorded for a completed PDF" in response.data
    assert storage_module.get_submission("forest03")["little_forest_score"] is None


def test_only_my_submissions_are_listed(client):
    add_submission("mine0001", owner_id=MY_OWNER_ID)
    add_submission("their001", owner_id=SOMEONE_ELSE)

    mine = storage_module.get_submissions_for_owner(MY_OWNER_ID)
    ids = []

    for submission in mine:
        ids.append(submission["id"])

    assert ids == ["mine0001"]


def test_home_page_loads(client):
    response = client.get("/")

    assert response.status_code == 200
    assert b"Drag and drop" in response.data


def test_home_page_allows_more_than_one_file(client):
    response = client.get("/")

    assert b"multiple" in response.data


def test_status_page_loads_when_there_are_no_submissions(client):
    response = client.get("/status")

    assert response.status_code == 200
    assert b"not submitted any files" in response.data


def test_status_page_shows_my_files(client):
    add_submission("mine0002")

    response = client.get("/status")

    assert b"Lecture.pptx" in response.data


def test_status_page_hides_other_peoples_files(client):
    add_submission("their002", owner_id=SOMEONE_ELSE, original_filename="Secret.pptx")

    response = client.get("/status")

    assert b"Secret.pptx" not in response.data
    assert b"not submitted any files" in response.data


def test_uploading_nothing_is_rejected(client):
    response = client.post("/upload", data={}, follow_redirects=True)

    assert b"choose at least one file" in response.data


def test_uploading_a_wrong_file_type_is_rejected(client):
    data = {"presentation": (io.BytesIO(b"just some notes"), "notes.txt")}
    response = client.post("/upload", data=data, follow_redirects=True)

    assert b"only .pptx, .ppt and .pdf files are accepted" in response.data
    assert len(client.queued) == 0


def test_uploading_a_pptx_creates_a_submission(client):
    data = {"presentation": make_upload("control_no_issues.pptx")}
    response = client.post("/upload", data=data, follow_redirects=True)

    assert response.status_code == 200

    submissions = storage_module.get_submissions_for_owner(MY_OWNER_ID)

    assert len(submissions) == 1
    assert submissions[0]["original_filename"] == "control_no_issues.pptx"
    assert submissions[0]["status"] == "queued"


def test_an_upload_belongs_to_the_person_who_sent_it(client):
    data = {"presentation": make_upload("control_no_issues.pptx")}
    client.post("/upload", data=data)

    submissions = storage_module.get_submissions_for_owner(MY_OWNER_ID)

    assert submissions[0]["owner_id"] == MY_OWNER_ID


def test_an_uploaded_file_is_queued_for_processing(client):
    data = {"presentation": make_upload("control_no_issues.pptx")}
    client.post("/upload", data=data)

    assert len(client.queued) == 1


def test_uploading_several_files_at_once(client):
    data = {
        "presentation": [
            make_upload("control_no_issues.pptx"),
            make_upload("issue_no_title_shape.pptx"),
            make_upload("issue_missing_alt_text.pptx"),
        ]
    }
    response = client.post("/upload", data=data, follow_redirects=True)

    assert b"3 file(s) added to the queue" in response.data
    assert len(storage_module.get_submissions_for_owner(MY_OWNER_ID)) == 3
    assert len(client.queued) == 3


def test_a_bad_file_does_not_stop_the_good_ones(client):
    data = {
        "presentation": [
            (io.BytesIO(b"not a presentation"), "notes.txt"),
            make_upload("control_no_issues.pptx"),
        ]
    }
    response = client.post("/upload", data=data, follow_redirects=True)

    assert b"notes.txt" in response.data
    assert len(storage_module.get_submissions_for_owner(MY_OWNER_ID)) == 1
    assert len(client.queued) == 1


def test_a_file_that_is_too_big_is_rejected(client, monkeypatch):
    monkeypatch.setattr(app_module, "MAX_FILE_SIZE_MB", 0)

    data = {"presentation": make_upload("control_no_issues.pptx")}
    response = client.post("/upload", data=data, follow_redirects=True)

    assert b"too large" in response.data
    assert len(client.queued) == 0


def test_details_page_shows_a_submission(client):
    add_submission("abc12345")

    response = client.get("/details/abc12345")

    assert response.status_code == 200
    assert b"Lecture.pptx" in response.data


def test_details_page_for_an_unknown_id_goes_back_to_status(client):
    response = client.get("/details/nosuchid", follow_redirects=True)

    assert b"could not be found" in response.data


def test_details_page_refuses_someone_elses_submission(client):
    add_submission("their003", owner_id=SOMEONE_ELSE, original_filename="Secret.pptx")

    response = client.get("/details/their003", follow_redirects=True)

    assert b"Secret.pptx" not in response.data
    assert b"could not be found" in response.data


def test_details_page_shows_the_error_and_the_steps(client):
    add_submission(
        "err00001",
        status="error",
        alt_text_filename=None,
        error_message="This file is empty (0 bytes), so there's nothing to open.",
        error_steps=["Check the file on your computer.", "Upload it again."],
    )

    response = client.get("/details/err00001")

    assert b"nothing to open" in response.data
    assert b"Check the file on your computer." in response.data


def test_details_page_shows_a_progress_bar_while_queued(client):
    add_submission("wait0001", status="queued")

    response = client.get("/details/wait0001")

    assert b"progress-bar" in response.data


def test_progress_reports_the_status(client):
    add_submission("prog0001", status="queued")

    body = client.get("/progress/prog0001").get_json()

    assert body["status"] == "queued"
    assert body["done"] == 0


def test_progress_for_an_unknown_id_says_unknown(client):
    assert client.get("/progress/nosuchid").get_json()["status"] == "unknown"


def test_progress_for_someone_elses_submission_says_unknown(client):
    add_submission("their004", owner_id=SOMEONE_ELSE, status="queued")

    assert client.get("/progress/their004").get_json()["status"] == "unknown"


def test_downloading_a_file_that_is_not_ready_is_refused(client):
    add_submission("busy0001", status="queued")

    response = client.get("/download/busy0001", follow_redirects=True)

    # the page escapes apostrophes, so only match the plain part of the message
    assert b"ready to download" in response.data


def test_downloading_an_unknown_id_goes_back_to_status(client):
    response = client.get("/download/nosuchid", follow_redirects=True)

    assert b"could not be found" in response.data


def test_downloading_someone_elses_file_is_refused(client):
    add_submission("their005", owner_id=SOMEONE_ELSE)
    copy_into("control_no_issues.pptx", os.path.join(storage_module.PROCESSED_FOLDER, "their005_Lecture_updated.pptx"))

    response = client.get("/download/their005", follow_redirects=True)

    assert b"could not be found" in response.data


def test_downloading_when_the_processed_file_is_missing(client):
    add_submission("gone0001")

    response = client.get("/download/gone0001", follow_redirects=True)

    assert b"find the processed file" in response.data


def test_downloading_a_finished_file_sends_it(client):
    add_submission("good0001")
    copy_into("control_no_issues.pptx", os.path.join(storage_module.PROCESSED_FOLDER, "good0001_Lecture_updated.pptx"))

    response = client.get("/download/good0001")

    assert response.status_code == 200
    assert "accessible_Lecture.pptx" in response.headers["Content-Disposition"]


def test_a_report_for_an_awkward_file_name_still_downloads(client):
    add_submission("odd00001", original_filename='My "Déck"' + chr(13) + chr(10) + '.pptx', alt_text_filename="odd00001_alt_text")

    with open(os.path.join(storage_module.PROCESSED_FOLDER, "odd00001_alt_text"), "w", encoding="utf-8") as f:
        f.write("the report")

    response = client.get("/report/odd00001")

    assert response.status_code == 200
    assert response.get_data(as_text=True) == "the report"
    assert "_accessibility_report.txt" in response.headers["Content-Disposition"]
    assert "\n" not in response.headers["Content-Disposition"]


def test_retrying_a_finished_file_is_refused(client):
    add_submission("fine0001")

    response = client.post("/retry/fine0001", follow_redirects=True)

    assert b"Only submissions with an error" in response.data


def test_retrying_someone_elses_file_is_refused(client):
    add_submission("their006", owner_id=SOMEONE_ELSE, status="error")

    response = client.post("/retry/their006", follow_redirects=True)

    assert b"could not be found" in response.data
    assert len(client.queued) == 0


def test_retrying_without_the_original_upload_asks_for_it_again(client):
    add_submission("lost0001", status="error")

    response = client.post("/retry/lost0001", follow_redirects=True)

    assert b"need the original upload" in response.data


def test_retrying_queues_the_file_again(client):
    add_submission("redo0001", status="error")

    # the retry route needs the original upload to still be there
    copy_into("control_no_issues.pptx", os.path.join(storage_module.UPLOAD_FOLDER, "redo0001_Lecture.pptx"))

    client.post("/retry/redo0001", follow_redirects=True)

    submission = storage_module.get_submission("redo0001")

    assert submission["status"] == "queued"
    assert submission["retry_count"] == 1
    assert len(client.queued) == 1


def test_deleting_removes_the_submission(client):
    add_submission("del00001")

    response = client.post("/delete/del00001", follow_redirects=True)

    assert b"Deleted Lecture.pptx" in response.data
    assert storage_module.get_submission("del00001") is None


def test_deleting_also_removes_the_files(client):
    add_submission("del00002")

    upload_path = os.path.join(storage_module.UPLOAD_FOLDER, "del00002_Lecture.pptx")
    updated_path = os.path.join(storage_module.PROCESSED_FOLDER, "del00002_Lecture_updated.pptx")
    report_path = os.path.join(storage_module.PROCESSED_FOLDER, "del00002_Lecture_alt_text")

    copy_into("control_no_issues.pptx", upload_path)
    copy_into("control_no_issues.pptx", updated_path)

    with open(report_path, "w") as f:
        f.write("a report")

    client.post("/delete/del00002", follow_redirects=True)

    assert not os.path.exists(upload_path)
    assert not os.path.exists(updated_path)
    assert not os.path.exists(report_path)


def test_deleting_someone_elses_submission_is_refused(client):
    add_submission("their007", owner_id=SOMEONE_ELSE)

    response = client.post("/delete/their007", follow_redirects=True)

    assert b"could not be found" in response.data
    assert storage_module.get_submission("their007") is not None


def test_deleting_an_unknown_submission_is_refused(client):
    response = client.post("/delete/nosuchid", follow_redirects=True)

    assert b"could not be found" in response.data


def test_a_file_being_worked_on_cannot_be_deleted(client):
    add_submission("busy0002", status="processing")

    response = client.post("/delete/busy0002", follow_redirects=True)

    assert b"still being worked on" in response.data
    assert storage_module.get_submission("busy0002") is not None


def test_a_failed_submission_can_be_deleted(client):
    add_submission("bad00001", status="error")

    client.post("/delete/bad00001", follow_redirects=True)

    assert storage_module.get_submission("bad00001") is None


def test_the_details_page_offers_a_delete_button(client):
    add_submission("show0001")

    response = client.get("/details/show0001")

    assert b"/delete/show0001" in response.data


def test_the_details_page_hides_delete_while_a_file_is_queued(client):
    add_submission("hide0001", status="queued")

    response = client.get("/details/hide0001")

    assert b"/delete/hide0001" not in response.data


def test_old_submissions_are_deleted(client):
    add_submission("old00001", submitted_at="2020-01-01 09:00")
    add_submission("new00001", submitted_at=datetime.now().strftime("%Y-%m-%d %H:%M"))

    storage_module.delete_old_submissions()

    assert storage_module.get_submission("old00001") is None
    assert storage_module.get_submission("new00001") is not None


def test_deleting_an_old_submission_removes_its_files(client):
    add_submission("old00002", submitted_at="2020-01-01 09:00")
    upload_path = os.path.join(storage_module.UPLOAD_FOLDER, "old00002_Lecture.pptx")
    copy_into("control_no_issues.pptx", upload_path)

    storage_module.delete_old_submissions()

    assert not os.path.exists(upload_path)


def test_an_upload_bigger_than_the_request_limit_is_refused(client, monkeypatch):
    monkeypatch.setitem(app_module.app.config, "MAX_CONTENT_LENGTH", 2048)

    big = io.BytesIO(b"x" * 8000)
    response = client.post("/upload", data={"presentation": (big, "big.pptx")}, follow_redirects=True)

    assert b"too large" in response.data
    assert len(client.queued) == 0


def test_deleting_old_submissions_removes_their_files(client):
    add_submission("old00002", submitted_at="2020-01-01 09:00")
    updated = os.path.join(storage_module.PROCESSED_FOLDER, "old00002_Lecture_updated.pptx")
    copy_into("control_no_issues.pptx", updated)

    storage_module.delete_old_submissions()

    assert not os.path.exists(updated)


def test_a_submission_with_an_odd_date_is_left_alone(client):
    add_submission("weird001", submitted_at="not a real date")

    storage_module.delete_old_submissions()

    assert storage_module.get_submission("weird001") is not None


def test_a_new_visitor_gets_their_own_id(tmp_path, monkeypatch):
    data = tmp_path / "data2"
    data.mkdir()
    monkeypatch.setattr(storage_module, "DATABASE_FILE", str(data / "submissions.db"))
    storage_module.setup()

    fresh_browser = app_module.app.test_client()
    fresh_browser.get("/status")

    with fresh_browser.session_transaction() as browser_session:
        assert browser_session.get("owner_id")


def test_two_visitors_do_not_see_each_other(client):
    add_submission("mine0003", original_filename="MyDeck.pptx")

    other_browser = app_module.app.test_client()
    response = other_browser.get("/status")

    assert b"MyDeck.pptx" not in response.data


def test_a_chosen_language_is_saved_with_the_submission(client):
    data = {"presentation": make_upload("control_no_issues.pptx"), "language": "fr-FR"}
    client.post("/upload", data=data)

    assert storage_module.get_submissions_for_owner(MY_OWNER_ID)[0]["language"] == "fr-FR"


def test_no_language_chosen_leaves_the_files_language_alone(client):
    data = {"presentation": make_upload("control_no_issues.pptx"), "language": ""}
    client.post("/upload", data=data)

    assert storage_module.get_submissions_for_owner(MY_OWNER_ID)[0]["language"] is None


def test_a_language_that_is_not_offered_is_rejected(client):
    data = {"presentation": make_upload("control_no_issues.pptx"), "language": "xx<script>"}
    response = client.post("/upload", data=data, follow_redirects=True)

    assert b"choose a language from the list" in response.data
    assert len(client.queued) == 0


def test_the_saved_language_is_used_when_the_file_is_processed(client, monkeypatch):
    add_submission("lang0001", status="queued", language="de-DE")
    copy_into("control_no_issues.pptx", os.path.join(storage_module.UPLOAD_FOLDER, "lang0001_Lecture.pptx"))
    seen = []

    def fake_process(saved_name, upload_folder, processed_folder, update_progress, language=None):
        seen.append(language)
        return True, None, None

    monkeypatch.setattr(app_module, "process_one_file", fake_process)
    app_module.process_one_submission("lang0001", "lang0001_Lecture.pptx")

    assert seen == ["de-DE"]


def test_a_database_from_before_the_language_option_is_upgraded(client):
    connection = storage_module.get_connection()
    connection.execute("ALTER TABLE submissions DROP COLUMN language")
    connection.commit()
    connection.close()

    storage_module.setup()
    add_submission("old00001", language="en-US")

    assert storage_module.get_submission("old00001")["language"] == "en-US"

def test_uploading_a_pdf_creates_a_submission(client):
    data = {"presentation": (io.BytesIO(b"%PDF-1.7 a small pdf"), "Handout.pdf")}
    client.post("/upload", data=data)

    submission = storage_module.get_submissions_for_owner(MY_OWNER_ID)[0]
    assert submission["saved_filename"].endswith("_Handout.pdf")
    assert client.queued == [submission["id"]]


def fake_manifest(title, language):
    return {
        "inspection": {
            "title": title,
            "language": language,
            "pages": [{"page_number": 1, "route": "digital", "complex_content": [], "needs_review": False}],
        },
        "reviewRequired": False,
        "limitations": ["It is not a conformance certification."],
    }


def test_a_pdf_goes_through_the_pdf_pipeline(client, monkeypatch):
    import pipeline.cli

    add_submission("pdf00001", status="queued", original_filename="Handout.pdf",
                   saved_filename="pdf00001_Handout.pdf", language="fr-FR")
    open(os.path.join(storage_module.UPLOAD_FOLDER, "pdf00001_Handout.pdf"), "wb").close()
    seen = []

    def fake_run(source, output_dir, on_stage, fallback_title=None, language=None, alt_provider=None, image_decisions=None):
        seen.append((source.name, fallback_title, language, type(alt_provider).__name__))
        on_stage("inspect", "complete", "Inspected 1 pages.")
        return fake_manifest(fallback_title, language)

    monkeypatch.setattr(pipeline.cli, "run", fake_run)
    monkeypatch.setattr(app_module, "process_one_file", lambda *args: pytest.fail("the PowerPoint pipeline got a PDF"))
    app_module.process_one_submission("pdf00001", "pdf00001_Handout.pdf")

    # the title comes from the name the person uploaded, not the id-prefixed saved name
    assert seen == [("pdf00001_Handout.pdf", "Handout", "fr-FR", "ClaudeAltTextProvider")]
    assert storage_module.get_submission("pdf00001")["status"] == "done"

    response = client.get("/details/pdf00001")
    assert b"Page 1: digital" in response.data


def test_a_pdf_waiting_on_image_approval_explains_why(client, monkeypatch):
    import json
    import pipeline.cli

    add_submission("pdf00002", status="queued", original_filename="Figures.pdf", saved_filename="pdf00002_Figures.pdf")
    open(os.path.join(storage_module.UPLOAD_FOLDER, "pdf00002_Figures.pdf"), "wb").close()

    def fake_run(source, output_dir, on_stage, fallback_title=None, language=None, alt_provider=None, image_decisions=None):
        output_dir.mkdir(parents=True)
        issues = ["p1-i1: Human approval is required.", "p1-i1: Replace the placeholder."]
        manifest = {"imageRemediation": {"issues": issues}}
        (output_dir / "pdf00002_Figures.remediation.json").write_text(json.dumps(manifest))
        (output_dir / "pdf00002_Figures.image-review.json").write_text(json.dumps(a_review(issues)))
        raise RuntimeError("Image remediation requires approval. Review C:/server/path.json")

    monkeypatch.setattr(pipeline.cli, "run", fake_run)
    app_module.process_one_submission("pdf00002", "pdf00002_Figures.pdf")

    submission = storage_module.get_submission("pdf00002")
    # waiting on a person is not an error, and it counts images rather than issues
    assert submission["status"] == "needs_review"
    assert submission["error_message"].startswith("1 image(s)")
    # the server's own paths are not shown to the person
    assert "server/path" not in submission["error_message"]


def test_downloading_a_finished_pdf_sends_the_tagged_pdf(client):
    add_submission("pdf00003", original_filename="Handout.pdf", saved_filename="pdf00003_Handout.pdf")
    folder = os.path.join(storage_module.PROCESSED_FOLDER, "pdf00003_Handout_pdf")
    os.makedirs(folder)

    with open(os.path.join(folder, "pdf00003_Handout.accessible.pdf"), "wb") as f:
        f.write(b"%PDF-1.7")

    response = client.get("/download/pdf00003")

    assert response.status_code == 200
    assert "accessible_Handout.pdf" in response.headers["Content-Disposition"]


def test_deleting_a_pdf_removes_its_results_folder(client):
    add_submission("pdf00004", original_filename="Handout.pdf", saved_filename="pdf00004_Handout.pdf")
    folder = os.path.join(storage_module.PROCESSED_FOLDER, "pdf00004_Handout_pdf")
    os.makedirs(folder)

    with open(os.path.join(folder, "pdf00004_Handout.accessible.html"), "w") as f:
        f.write("<html></html>")

    client.post("/delete/pdf00004", follow_redirects=True)

    assert not os.path.exists(folder)


def test_every_form_carries_the_security_token(client):
    add_submission("form0001", status="error")

    for page in ["/", "/status", "/details/form0001"]:
        response = client.get(page)
        forms = response.data.count(b'method="POST"')

        assert forms > 0
        assert response.data.count(CSRF_TOKEN.encode()) == forms


def test_a_new_visitor_gets_a_token_on_the_upload_form(tmp_path, monkeypatch):
    monkeypatch.setattr(storage_module, "DATABASE_FILE", str(tmp_path / "submissions.db"))
    storage_module.setup()

    fresh_browser = app_module.app.test_client()
    response = fresh_browser.get("/")

    with fresh_browser.session_transaction() as browser_session:
        token = browser_session["csrf_token"]

    assert len(token) == 64
    assert token.encode() in response.data


def test_an_upload_without_a_token_is_rejected(client):
    data = {"presentation": make_upload("control_no_issues.pptx")}
    response = client.post_without_token("/upload", data=data)

    assert response.status_code == 400
    assert b"nothing was changed" in response.data
    assert len(client.queued) == 0
    assert storage_module.get_submissions_for_owner(MY_OWNER_ID) == []


def test_an_upload_with_the_wrong_token_is_rejected(client):
    data = {"presentation": make_upload("control_no_issues.pptx"), "csrf_token": "forged"}
    response = client.post("/upload", data=data)

    assert response.status_code == 400
    assert len(client.queued) == 0


def test_a_retry_without_a_token_is_rejected(client):
    add_submission("csrf0001", status="error")
    copy_into("control_no_issues.pptx", os.path.join(storage_module.UPLOAD_FOLDER, "csrf0001_Lecture.pptx"))

    response = client.post_without_token("/retry/csrf0001")

    assert response.status_code == 400
    assert storage_module.get_submission("csrf0001")["status"] == "error"
    assert len(client.queued) == 0


def test_a_retry_with_the_wrong_token_is_rejected(client):
    add_submission("csrf0002", status="error")
    copy_into("control_no_issues.pptx", os.path.join(storage_module.UPLOAD_FOLDER, "csrf0002_Lecture.pptx"))

    response = client.post("/retry/csrf0002", data={"csrf_token": "forged"})

    assert response.status_code == 400
    assert len(client.queued) == 0


def test_a_delete_without_a_token_is_rejected(client):
    add_submission("csrf0003")

    response = client.post_without_token("/delete/csrf0003")

    assert response.status_code == 400
    assert b"nothing was changed" in response.data
    assert storage_module.get_submission("csrf0003") is not None


def test_a_delete_with_the_wrong_token_is_rejected(client):
    add_submission("csrf0004")

    response = client.post("/delete/csrf0004", data={"csrf_token": "forged"})

    assert response.status_code == 400
    assert storage_module.get_submission("csrf0004") is not None


def test_a_browser_with_no_token_in_its_session_is_rejected(client):
    add_submission("csrf0005")

    with client.session_transaction() as browser_session:
        del browser_session["csrf_token"]

    # an attacker can guess the field name but the session has nothing to match
    response = client.post("/delete/csrf0005", data={"csrf_token": ""})

    assert response.status_code == 400
    assert storage_module.get_submission("csrf0005") is not None


def test_a_rejected_form_can_be_sent_again_from_the_page_it_shows(client):
    add_submission("csrf0006")

    rejected = client.post_without_token("/delete/csrf0006")

    assert CSRF_TOKEN.encode() in rejected.data

    response = client.post("/delete/csrf0006", follow_redirects=True)

    assert b"Deleted Lecture.pptx" in response.data


def test_the_progress_address_follows_the_site_prefix(client):
    # the browser polls this while a deck is processed. The script used to build the
    # address from the site root, so behind the project site at /app it asked the
    # landing page for progress: the bar sat at 0% and the page never reloaded when
    # the work finished.
    add_submission(submission_id="prog1234", status="processing")

    page = client.get("/details/prog1234", headers={"X-Forwarded-Prefix": "/app"}).get_data(as_text=True)

    assert 'data-progress-url="/app/progress/prog1234"' in page


def test_the_progress_address_is_plain_without_a_prefix(client):
    add_submission(submission_id="prog5678", status="processing")

    page = client.get("/details/prog5678").get_data(as_text=True)

    assert 'data-progress-url="/progress/prog5678"' in page


def a_review(issues=(), approved=False):
    return {
        "images": [{
            "id": "p1-i1", "page_number": 1, "image_number": 1,
            "bounds": {"x0": 61.2, "top": 79.2, "x1": 306.0, "bottom": 396.0},
            "page_width": 612.0, "page_height": 792.0,
            "classification": "informative", "caption": "Figure 1: Enrollment by year",
            "extracted_text": [], "alt_text": "Informative image on page 1; description required.",
            "long_description": None, "reviewer_verified_values": [], "reviewer_notes": "", "approved": approved,
        }],
        "issues": list(issues),
        "approved": approved,
    }


def a_pdf_waiting_for_review(submission_id="pdf00009"):
    import json

    saved_name = submission_id + "_Figures.pdf"
    add_submission(submission_id, status="needs_review", original_filename="Figures.pdf", saved_filename=saved_name)
    open(os.path.join(storage_module.UPLOAD_FOLDER, saved_name), "wb").close()

    folder = storage_module.pdf_output_folder(saved_name)
    os.makedirs(os.path.join(folder, submission_id + "_Figures.images"))
    review = a_review(["p1-i1: Human approval is required."])

    with open(os.path.join(folder, submission_id + "_Figures.image-review.json"), "w") as f:
        json.dump(review, f)

    for name in ("page-1.jpg", "p1-i1.png"):
        with open(os.path.join(folder, submission_id + "_Figures.images", name), "wb") as f:
            f.write(b"png")

    return saved_name


def test_the_review_page_outlines_each_image_on_its_page(client):
    a_pdf_waiting_for_review()

    page = client.get("/review/pdf00009").data.decode()

    assert "Page 1" in page
    # 61.2 of a 612 point wide page is 10% in, 79.2 of 792 is 10% down
    assert "left: 10.0%; top: 10.0%; width: 40.0%; height: 40.0%" in page
    assert "Human approval is required." in page
    assert "Figure 1: Enrollment by year" in page


def test_the_details_page_links_to_the_review(client):
    a_pdf_waiting_for_review()

    page = client.get("/details/pdf00009").data.decode()

    assert "needs review" in page
    assert "/review/pdf00009" in page


def test_only_the_reviews_own_pictures_can_be_fetched(client):
    a_pdf_waiting_for_review()

    assert client.get("/review/pdf00009/image/page-1.jpg").status_code == 200
    assert client.get("/review/pdf00009/image/page-2.jpg").status_code == 404
    assert client.get("/review/pdf00009/image/..%2F..%2Fsecret_key.txt").status_code == 404


def test_a_finished_pdf_has_nothing_to_review(client):
    a_pdf_waiting_for_review()
    storage_module.update_submission("pdf00009", {"status": "done"})

    assert client.get("/review/pdf00009").status_code == 302
    assert client.get("/review/pdf00009/image/page-1.jpg").status_code == 404


def test_submitting_the_review_rebuilds_with_the_decisions(client, monkeypatch):
    import json
    import pipeline.cli

    saved_name = a_pdf_waiting_for_review()
    queued = []
    monkeypatch.setattr(app_module, "restart_processing", lambda submission_id, name: queued.append(name))

    response = client.post("/review/pdf00009", data={
        "p1-i1-classification": "complex",
        "p1-i1-alt_text": "Bar chart of enrollment by year.",
        "p1-i1-long_description": "Enrollment rises every year from 2019 to 2023.",
        "p1-i1-verified_values": "2019, 2023",
        "p1-i1-reviewer_notes": "Read off the axis.",
        "p1-i1-approved": "yes",
    })

    assert response.status_code == 302
    assert queued == [saved_name]
    assert storage_module.get_submission("pdf00009")["status"] == "queued"

    decisions_path = storage_module.image_decisions_path(saved_name)
    with open(decisions_path) as f:
        decision = json.load(f)["images"][0]

    assert decision == {
        "id": "p1-i1", "classification": "complex", "alt_text": "Bar chart of enrollment by year.",
        "long_description": "Enrollment rises every year from 2019 to 2023.",
        "reviewer_verified_values": ["2019", "2023"], "reviewer_notes": "Read off the axis.", "approved": True,
    }

    # and the next run hands that file to the pipeline
    seen = []

    def fake_run(source, output_dir, on_stage, fallback_title=None, language=None, alt_provider=None, image_decisions=None):
        seen.append((image_decisions, alt_provider))
        raise RuntimeError("stop here")

    monkeypatch.setattr(pipeline.cli, "run", fake_run)
    app_module.process_one_submission("pdf00009", saved_name)

    # the reviewer decided every image, so Claude is not asked to describe them again
    assert [(str(path), provider) for path, provider in seen] == [(decisions_path, None)]


def test_a_decorative_image_is_saved_with_empty_alt_text(client, monkeypatch):
    a_pdf_waiting_for_review()
    review = a_review()
    form = {"p1-i1-classification": "decorative", "p1-i1-alt_text": "a line", "p1-i1-approved": "yes"}

    decision = app_module.decisions_from_form(review, form)["images"][0]

    assert decision["classification"] == "decorative"
    assert decision["alt_text"] == ""


def a_report_naming_one_slide(image, box):
    return {
        "score": 80,
        "score_after": 95,
        "fixed_count": 1,
        "severity_counts": {},
        "findings": [],
        "problems": [],
        "whole_file_findings": [],
        "language_issues": 0,
        "stats": {"slides": 1, "described": 1, "already_had": 0, "words_per_slide": 12, "reading_level": 9},
        "slides": [{
            "number": 1,
            "image": image,
            "findings": [],
            "shapes": [{"slide": 1, "name": "Picture 2", "kind": "image", "description": "a graph",
                        "we_added_it": True, "box": box}],
        }],
    }


def save_report_data(submission, report):
    with open(os.path.join(storage_module.PROCESSED_FOLDER, submission["alt_text_filename"] + ".json"), "w") as f:
        json.dump(report, f)

    # the page reads the text report as well, and gives up on both if it is missing
    with open(os.path.join(storage_module.PROCESSED_FOLDER, submission["alt_text_filename"]), "w") as f:
        f.write("Slide 1: Picture 2 - a graph")


def a_deck_with_a_slide_picture(submission_id, image="slide-1.jpg"):
    submission = add_submission(submission_id)
    save_report_data(submission, a_report_naming_one_slide(image, {"left": 10, "top": 20, "width": 30, "height": 40}))

    folder = os.path.join(storage_module.PROCESSED_FOLDER, submission_id + "_Lecture_slides")
    os.makedirs(folder, exist_ok=True)

    with open(os.path.join(folder, "slide-1.jpg"), "wb") as f:
        f.write(b"not really a JPEG, but the route never looks inside")

    return submission


def test_the_details_page_draws_the_fixed_shapes_on_the_slide(client):
    a_deck_with_a_slide_picture("pic00001")

    page = client.get("/details/pic00001").get_data(as_text=True)

    assert "/details/pic00001/slide/slide-1.jpg" in page
    assert "left: 10%; top: 20%; width: 30%; height: 40%" in page
    assert "slide-box-fixed" in page


def test_the_details_page_still_lists_the_shapes_without_a_picture(client):
    submission = add_submission("pic00002")
    save_report_data(submission, a_report_naming_one_slide(None, None))

    page = client.get("/details/pic00002").get_data(as_text=True)

    assert "slide-box" not in page
    assert "Picture 2" in page


def test_a_slide_picture_is_sent(client):
    a_deck_with_a_slide_picture("pic00003")

    response = client.get("/details/pic00003/slide/slide-1.jpg")

    assert response.status_code == 200


def test_a_slide_picture_the_report_does_not_name_is_not_sent(client):
    a_deck_with_a_slide_picture("pic00004")

    assert client.get("/details/pic00004/slide/slide-2.jpg").status_code == 404
    assert client.get("/details/pic00004/slide/..%2Fpic00004_Lecture_alt_text.json").status_code == 404


def test_a_slide_picture_of_someone_elses_deck_is_not_sent(client):
    a_deck_with_a_slide_picture("pic00005")
    storage_module.update_submission("pic00005", {"owner_id": SOMEONE_ELSE})

    assert client.get("/details/pic00005/slide/slide-1.jpg").status_code == 404


def test_deleting_a_deck_removes_its_slide_pictures(client):
    a_deck_with_a_slide_picture("pic00006")
    folder = os.path.join(storage_module.PROCESSED_FOLDER, "pic00006_Lecture_slides")

    client.post("/delete/pic00006", follow_redirects=True)

    assert not os.path.exists(folder)


def test_the_notes_beside_a_slide_say_what_changed(client):
    submission = a_deck_with_a_slide_picture("chg00001")
    report = a_report_naming_one_slide("slide-1.jpg", {"left": 10, "top": 20, "width": 30, "height": 40})
    report["slides"][0]["reordered"] = True
    save_report_data(submission, report)

    page = client.get("/details/chg00001").get_data(as_text=True)

    assert "What we changed" in page
    assert "Moved the title to the front" in page
    assert "Added alt text to" in page
    # and the reading order list is still there to say what the numbers mean
    assert "Reading order" in page
    assert "We did not change anything on this slide." not in page


def test_a_slide_we_left_alone_says_so(client):
    submission = a_deck_with_a_slide_picture("chg00002")
    report = a_report_naming_one_slide("slide-1.jpg", {"left": 10, "top": 20, "width": 30, "height": 40})
    report["slides"][0]["shapes"][0]["we_added_it"] = False
    save_report_data(submission, report)

    page = client.get("/details/chg00002").get_data(as_text=True)

    assert "We did not change anything on this slide." in page
    assert "Added alt text to" not in page


# a report written before this change has no "reordered" on its slides at all
def test_an_older_report_still_shows_its_slides(client):
    submission = a_deck_with_a_slide_picture("chg00003")
    report = a_report_naming_one_slide("slide-1.jpg", None)
    report["slides"][0].pop("image")
    save_report_data(submission, report)

    page = client.get("/details/chg00003").get_data(as_text=True)

    assert "Picture 2" in page
    assert "We did not change anything on this slide." not in page
    assert "Added alt text to" in page


# the folder is made at startup, so an upload after it goes missing used to fail
# until the site was restarted
def test_an_upload_remakes_its_folder_if_it_has_gone(client):
    shutil.rmtree(storage_module.UPLOAD_FOLDER)
    uploaded = FileStorage(io.BytesIO(b"a deck"), filename="Lecture.pptx")

    storage_module.save_upload(uploaded, "gone0001_Lecture.pptx")

    assert os.path.exists(os.path.join(storage_module.UPLOAD_FOLDER, "gone0001_Lecture.pptx"))
