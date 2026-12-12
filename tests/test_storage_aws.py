import os
import sys
import time

import pytest

# make sure the tests can import the project files from the folder above
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import storage_aws
import lambda_handler


# stands in for the DynamoDB table, so these tests need no AWS account and cost
# nothing. It remembers what it was asked to do so the tests can look at it.
class FakeTable:
    def __init__(self, item=None):
        self.item = item
        self.updates = []
        self.deleted = []
        self.put = []

    def get_item(self, Key):
        if self.item is None:
            return {}

        return {"Item": self.item}

    def put_item(self, Item):
        self.put.append(Item)

    def update_item(self, **arguments):
        self.updates.append(arguments)

    def delete_item(self, Key):
        self.deleted.append(Key["id"])


@pytest.fixture
def table(monkeypatch):
    fake = FakeTable()
    monkeypatch.setattr(storage_aws, "get_table", lambda: fake)

    return fake


def a_row(**extras):
    row = {
        "id": "abc12345",
        "owner_id": "someone",
        "original_filename": "Lecture.pptx",
        "saved_filename": "abc12345_Lecture.pptx",
        "status": "done",
        "submitted_at": "2026-01-01 09:00",
        "retry_count": 0,
    }
    row.update(extras)

    return row


def test_a_row_becomes_the_shape_the_pages_expect():
    submission = storage_aws.item_to_submission(a_row())

    assert submission["id"] == "abc12345"
    assert submission["original_filename"] == "Lecture.pptx"
    # DynamoDB leaves a field out entirely rather than storing nothing in it
    assert submission["error_message"] is None
    assert submission["error_steps"] is None


def test_error_steps_come_back_as_a_list():
    submission = storage_aws.item_to_submission(a_row(
        status="error",
        error_message="It broke.",
        error_steps=["Try again.", "Then give up."],
    ))

    assert submission["error_steps"] == ["Try again.", "Then give up."]


def test_a_run_still_going_is_left_alone(table):
    submission = storage_aws.item_to_submission(a_row(status="processing", started_at=int(time.time())))

    assert submission["status"] == "processing"
    assert table.updates == []


def test_a_run_that_died_is_marked_as_failed(table):
    long_ago = int(time.time()) - storage_aws.STUCK_AFTER_SECONDS - 60
    submission = storage_aws.item_to_submission(a_row(status="processing", started_at=long_ago))

    assert submission["status"] == "error"
    assert "longer than we allow" in submission["error_message"]
    assert submission["error_steps"]
    # and the row itself is corrected, not just the copy the page is shown
    assert len(table.updates) == 1


def test_a_table_problem_while_marking_a_dead_run_does_not_break_the_page(monkeypatch):
    class BrokenTable(FakeTable):
        def update_item(self, **arguments):
            raise RuntimeError("DynamoDB is unavailable")

    monkeypatch.setattr(storage_aws, "get_table", lambda: BrokenTable())
    long_ago = int(time.time()) - storage_aws.STUCK_AFTER_SECONDS - 60

    submission = storage_aws.item_to_submission(a_row(status="processing", started_at=long_ago))

    assert submission["status"] == "error"
    assert "longer than we allow" in submission["error_message"]


def test_a_field_set_to_nothing_is_removed_rather_than_stored(table):
    storage_aws.update_submission("abc12345", {"status": "done", "error_message": None})

    expression = table.updates[0]["UpdateExpression"]

    assert "SET" in expression
    assert "REMOVE" in expression
    # status is a reserved word, so it can only appear as a placeholder
    assert "status" not in expression
    assert "status" in table.updates[0]["ExpressionAttributeNames"].values()


# DynamoDB hands back at most 1 MB at a time, with a key to ask for the rest
class PagedTable(FakeTable):
    def __init__(self, pages):
        super().__init__()
        self.pages = pages
        self.asked_from = []

    def query(self, **arguments):
        self.asked_from.append(arguments.get("ExclusiveStartKey"))
        page = self.pages[len(self.asked_from) - 1]
        answer = {"Items": page["items"]}

        if "next" in page:
            answer["LastEvaluatedKey"] = page["next"]

        return answer


def test_every_page_of_a_visitors_submissions_is_read(monkeypatch):
    paged = PagedTable([
        {"items": [a_row(id="page1row"), a_row(id="page1two")], "next": {"id": "page1two"}},
        {"items": [a_row(id="page2row")]},
    ])
    monkeypatch.setattr(storage_aws, "get_table", lambda: paged)

    ids = [s["id"] for s in storage_aws.get_submissions_for_owner("visitor-one")]

    assert ids == ["page1row", "page1two", "page2row"]
    assert paged.asked_from == [None, {"id": "page1two"}]


def test_updating_nothing_does_nothing(table):
    storage_aws.update_submission("abc12345", {})

    assert table.updates == []


def test_a_submission_without_an_owner_is_not_given_an_empty_one(table):
    storage_aws.add_submission({
        "id": "abc12345",
        "owner_id": None,
        "original_filename": "Old.pptx",
        "saved_filename": "abc12345_Old.pptx",
        "status": "error",
        "alt_text_filename": None,
        "error_message": None,
        "error_steps": None,
        "retry_count": 0,
        "submitted_at": "2026-01-01 09:00",
    })

    stored = table.put[0]

    assert "owner_id" not in stored
    assert "error_message" not in stored
    # the row deletes itself once this passes, which is how old files are cleared
    assert stored["expires_at"] > time.time()


def test_the_pipeline_finds_the_submission_id_in_the_key():
    assert lambda_handler.submission_id_from_key("abc12345_Lecture.pptx") == "abc12345"
    assert lambda_handler.submission_id_from_key("folder/abc12345_Lecture.pptx") == "abc12345"


def test_a_file_nobody_uploaded_through_the_site_has_no_id():
    # someone putting a deck in the bucket by hand still gets it processed, but
    # there is no row to update
    assert lambda_handler.submission_id_from_key("Lecture.pptx") is None


def test_the_pipeline_does_not_fall_over_when_there_is_no_table(monkeypatch):
    monkeypatch.setattr(lambda_handler, "SUBMISSIONS_TABLE", "")

    lambda_handler.update_row("abc12345", {"status": "processing"})


def test_a_table_problem_does_not_fail_the_deck(monkeypatch):
    class BrokenTable:
        def update_item(self, **arguments):
            raise RuntimeError("no")

    monkeypatch.setattr(lambda_handler, "get_table", lambda: BrokenTable())

    # a caption that has been written matters more than the progress bar
    lambda_handler.update_row("abc12345", {"captions_done": 1})


def test_a_finished_deck_gets_the_name_of_its_report(monkeypatch):
    written = []
    monkeypatch.setattr(lambda_handler, "update_row", lambda submission_id, changes: written.append(changes))

    lambda_handler.write_outcome("abc12345", "abc12345_Lecture.pptx", True, None, None)

    assert written[0]["status"] == "done"
    assert written[0]["alt_text_filename"] == "abc12345_Lecture_alt_text"


def test_a_failed_deck_keeps_its_explanation(monkeypatch):
    written = []
    monkeypatch.setattr(lambda_handler, "update_row", lambda submission_id, changes: written.append(changes))

    lambda_handler.write_outcome("abc12345", "abc12345_Lecture.pptx", False, "This file is empty.", ["Check the file."])

    assert written[0]["status"] == "error"
    assert written[0]["error_message"] == "This file is empty."
    assert written[0]["error_steps"] == ["Check the file."]


def test_a_failure_with_nothing_to_say_still_says_something(monkeypatch):
    written = []
    monkeypatch.setattr(lambda_handler, "update_row", lambda submission_id, changes: written.append(changes))

    lambda_handler.write_outcome("abc12345", "abc12345_Lecture.pptx", False, None, None)

    assert written[0]["error_message"]
    assert written[0]["error_steps"]


def test_the_slide_by_slide_report_is_sent_back_with_the_deck(monkeypatch, tmp_path):
    for name in ["abc12345_Lecture_updated.pptx", "abc12345_Lecture_alt_text",
                 "abc12345_Lecture_alt_text.json", "abc12345_Lecture.pptx"]:
        (tmp_path / name).write_text("x")

    uploaded = []

    class FakeS3:
        def upload_file(self, path, bucket, key, ExtraArgs=None):
            uploaded.append(key)

    monkeypatch.setattr(lambda_handler, "s3", FakeS3())
    lambda_handler.upload_results("abc12345_Lecture.pptx", str(tmp_path))

    # the original is already in the uploads bucket; the details page needs the .json
    assert uploaded == ["abc12345_Lecture_alt_text", "abc12345_Lecture_alt_text.json",
                        "abc12345_Lecture_updated.pptx"]


def test_the_slide_pictures_are_sent_back_as_jpegs(monkeypatch, tmp_path):
    (tmp_path / "abc12345_Lecture_alt_text").write_text("x")
    slides_folder = tmp_path / "abc12345_Lecture_slides"
    slides_folder.mkdir()
    (slides_folder / "slide-1.jpg").write_text("x")
    (slides_folder / "slide-2.jpg").write_text("x")

    uploaded = {}

    class FakeS3:
        def upload_file(self, path, bucket, key, ExtraArgs=None):
            uploaded[key] = (ExtraArgs or {}).get("ContentType")

    monkeypatch.setattr(lambda_handler, "s3", FakeS3())
    lambda_handler.upload_results("abc12345_Lecture.pptx", str(tmp_path))

    # the browser loads these straight from S3, so the type has to be right
    assert uploaded["abc12345_Lecture_slides/slide-1.jpg"] == "image/jpeg"
    assert uploaded["abc12345_Lecture_slides/slide-2.jpg"] == "image/jpeg"
    assert uploaded["abc12345_Lecture_alt_text"] is None


def test_a_deleted_deck_takes_its_slide_pictures_with_it(monkeypatch, table):
    monkeypatch.setattr(storage_aws, "read_report_data", lambda submission: {
        "slides": [{"number": 1, "image": "slide-1.jpg"}, {"number": 2, "image": None}]})
    deleted = []

    class FakeS3:
        def delete_object(self, Bucket, Key):
            deleted.append(Key)

    monkeypatch.setattr(storage_aws, "get_s3", lambda: FakeS3())
    storage_aws.delete_submission_files({"id": "abc12345", "saved_filename": "abc12345_Lecture.pptx",
                                         "alt_text_filename": "abc12345_Lecture_alt_text"})

    assert "abc12345_Lecture_slides/slide-1.jpg" in deleted
    assert not any(key.endswith("slide-2.jpg") for key in deleted)


def test_a_pdfs_results_are_sent_back_in_their_own_folder(monkeypatch, tmp_path):
    (tmp_path / "abc12345_Notes_alt_text").write_text("x")
    (tmp_path / "abc12345_Notes.pdf").write_text("x")
    pdf_folder = tmp_path / "abc12345_Notes_pdf"
    pdf_folder.mkdir()

    for name in ["abc12345_Notes.accessible.pdf", "abc12345_Notes.accessible.html",
                 "abc12345_Notes.remediation.json", "abc12345_Notes.image-review.json"]:
        (pdf_folder / name).write_text("x")

    uploaded = []

    class FakeS3:
        def upload_file(self, path, bucket, key, ExtraArgs=None):
            uploaded.append(key)

    monkeypatch.setattr(lambda_handler, "s3", FakeS3())
    lambda_handler.upload_results("abc12345_Notes.pdf", str(tmp_path))

    # these are exactly the names storage_aws looks for
    names = storage_aws.processed_names("abc12345_Notes.pdf")
    assert sorted(uploaded) == sorted([names["report"], names["fixed"]] + names["extra"])


def test_a_pdf_upload_goes_to_the_pdf_pipeline(monkeypatch):
    calls = []

    def fake_pdf(saved_name, input_folder, output_folder, report_folder, original_filename, progress, language,
                 image_decisions=None):
        calls.append((saved_name, original_filename, os.path.basename(output_folder), image_decisions))
        return True, None, None

    class FakeS3:
        def download_file(self, bucket, key, path):
            # a first run: the website has saved no review decisions yet
            if key.endswith(".image-decisions.json"):
                raise Exception("AccessDenied")
            open(path, "w").close()

    monkeypatch.setattr(lambda_handler, "process_one_pdf", fake_pdf)
    monkeypatch.setattr(lambda_handler, "process_one_file", lambda *a: pytest.fail("PowerPoint path used for a PDF"))
    monkeypatch.setattr(lambda_handler, "s3", FakeS3())
    monkeypatch.setattr(lambda_handler, "upload_results", lambda key, folder: None)
    monkeypatch.setattr(lambda_handler, "write_status", lambda *a: None)
    monkeypatch.setattr(lambda_handler, "get_table", lambda: None)

    assert lambda_handler.process_one_object("uploads", "abc12345_Notes.pdf") == (True, None, None)
    assert calls == [("abc12345_Notes.pdf", "Notes.pdf", "abc12345_Notes_pdf", None)]


def test_a_pdf_waiting_on_image_approval_sends_its_review_and_says_so(monkeypatch, tmp_path):
    import json

    uploaded = []
    types = {}
    outcomes = []

    def fake_pdf(saved_name, input_folder, output_folder, report_folder, original_filename, progress, language,
                 image_decisions=None):
        # what pipeline/cli.py leaves behind when it stops for approval
        images = os.path.join(output_folder, "abc12345_Notes.images")
        os.makedirs(images)
        for name in ("page-2.jpg", "p2-i1.png"):
            open(os.path.join(images, name), "w").close()
        review = {"images": [{"id": "p2-i1", "page_number": 2}], "issues": ["p2-i1: Human approval is required."],
                  "approved": False}
        with open(os.path.join(output_folder, "abc12345_Notes.image-review.json"), "w") as f:
            json.dump(review, f)
        # passed through from the decisions the website saved
        assert image_decisions.endswith("abc12345_Notes.image-decisions.json")
        return False, "1 image(s) in this PDF need you to check their descriptions.", ["Open the review."]

    class FakeS3:
        def download_file(self, bucket, key, path):
            open(path, "w").close()

        def upload_file(self, path, bucket, key, ExtraArgs=None):
            uploaded.append(key)
            types[key] = (ExtraArgs or {}).get("ContentType")

    monkeypatch.setattr(lambda_handler, "WORK_ROOT", str(tmp_path / "work"))
    monkeypatch.setattr(lambda_handler, "process_one_pdf", fake_pdf)
    monkeypatch.setattr(lambda_handler, "s3", FakeS3())
    monkeypatch.setattr(lambda_handler, "write_status", lambda *a: None)
    monkeypatch.setattr(lambda_handler, "get_table", lambda: None)
    monkeypatch.setattr(lambda_handler, "write_outcome", lambda *a: outcomes.append(a[-1]))

    lambda_handler.process_one_object("uploads", "abc12345_Notes.pdf")

    assert outcomes == ["needs_review"]
    # exactly where storage_aws reads them from
    expected = [storage_aws.review_key("abc12345_Notes.pdf")] + [
        storage_aws.review_image_key("abc12345_Notes.pdf", name) for name in ("p2-i1.png", "page-2.jpg")]
    assert sorted(uploaded) == sorted(expected)
    assert storage_aws.review_key("abc12345_Notes.pdf") == "abc12345_Notes_pdf/abc12345_Notes.image-review.json"
    assert types[storage_aws.review_image_key("abc12345_Notes.pdf", "page-2.jpg")] == "image/jpeg"
    assert types[storage_aws.review_image_key("abc12345_Notes.pdf", "p2-i1.png")] == "image/png"
