import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
from unittest.mock import Mock, patch

from graph_importer import Neo4jGraphWriter, QwenExtractor, extract_case_number, parse_llm_json, read_document


class GraphImporterTests(unittest.TestCase):
    def test_reads_docx_payload_with_doc_extension(self):
        text = read_document(Path("OCR_Результаты/3.doc"))
        self.assertIn("Дело № 1-108/2025", text)

    def test_rejects_legacy_binary_doc_even_with_docx_extension(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "renamed.docx"
            path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
            with self.assertRaisesRegex(ValueError, "старым бинарным Word DOC"):
                read_document(path)

    def test_extracts_case_number(self):
        self.assertEqual(extract_case_number("Дело № 1-108/2025", "fallback"), "1-108/2025")
        self.assertEqual(extract_case_number("Дело №\nПРИГОВОР", "fallback"), "fallback")
        self.assertEqual(extract_case_number("номер в тексте отсутствует", "152320033 Протокол допроса"), "152320033")

    def test_parses_json_in_markdown_fence(self):
        self.assertEqual(parse_llm_json("```json\n{\"entities\": []}\n```"), {"entities": []})

    def test_normalises_only_supported_entities(self):
        entities = Neo4jGraphWriter._normalise_entities([
            {"type": "person", "name": "Панова Н.А.", "properties": {"role": "свидетель"}},
            {"type": "unknown", "name": "не попадет"},
        ], "case", "document")
        self.assertEqual(entities[0]["label"], "Person")
        self.assertEqual(entities[0]["properties"]["роль"], "свидетель")
        self.assertEqual(len(entities), 1)

    def test_prepares_clean_embedding_text_from_allowed_fields(self):
        entities = Neo4jGraphWriter._normalise_entities([{
            "type": "event", "name": "Избиение",
            "properties": {"event_type": "избиение", "date": "11.02.2015",
                           "description": (
                               "Мужчине наносили удары в присутствии нескольких очевидцев. "
                               "Участники находились в квартире и вступили в конфликт. "
                               "После произошедшего свидетели сообщили известные им обстоятельства."
                           ),
                           "topic": "конфликт между присутствовавшими лицами",
                           "result": "обстоятельства были изложены в протоколе",
                           "confidence": 0.31, "internal_note": "не включать"},
        }], "case", "document")
        properties = entities[0]["properties"]
        self.assertTrue(properties["embedding_ready"])
        self.assertNotRegex(properties["embedding_text"], r"^(Событие|Тип|Дата):")
        self.assertIn("Мужчине наносили удары", properties["embedding_text"])
        self.assertNotIn("confidence", properties["embedding_text"])
        self.assertNotIn("internal_note", properties["embedding_text"])
        self.assertEqual(len(properties["embedding_source_hash"]), 64)

    def test_adds_personal_data_to_embedding_but_excludes_identifiers(self):
        entities = Neo4jGraphWriter._normalise_entities([{
            "type": "person", "name": "Иванов Иван Иванович",
            "properties": {
                "role": "свидетель", "birth_date": "15.04.1985",
                "birth_place": "г. Калуга", "citizenship": "Российская Федерация",
                "education": "высшее", "occupation": "инженер",
                "workplace": "ООО Строймонтаж", "position": "прораб",
                "residence": "г. Калуга", "passport_number": "00 00 000000",
                "phone": "+7 900 000-00-00",
            },
        }], "case", "document")
        properties = entities[0]["properties"]
        text = properties["embedding_text"]
        self.assertNotIn("Дата рождения:", text)
        self.assertIn("15.04.1985", text)
        self.assertIn("г. Калуга", text)
        self.assertIn("ООО Строймонтаж", text)
        self.assertIn("должность прораб", text)
        self.assertNotIn("00 00 000000", text)
        self.assertNotIn("+7 900", text)
        self.assertNotIn("passport_number", properties)
        self.assertNotIn("phone", properties)
        self.assertEqual(properties["дата_рождения"], "15.04.1985")

    def test_prefers_valid_natural_embedding_text(self):
        natural_text = (
            "Свидетель описал обстоятельства происшествия и сообщил, кого видел на месте ночью. "
            "Он связал участника конфликта с последующими действиями других присутствовавших лиц. "
            "Его показания уточняют последовательность событий, место встречи и характер разговора. "
            "Из анкетных сведений известно, что он работает инженером и проживает в Калуге."
        )
        entities = Neo4jGraphWriter._normalise_entities([{
            "type": "person", "name": "Иванов Иван Иванович",
            "properties": {"role": "свидетель", "embedding_text": natural_text},
        }], "case", "document")
        self.assertEqual(entities[0]["properties"]["embedding_text"], natural_text)

    def test_rejects_generated_embedding_with_sensitive_identifier(self):
        unsafe_text = (
            "Свидетель сообщил обстоятельства происшествия и назвал других участников дела. "
            "Он наблюдал конфликт и пояснил последовательность действий присутствовавших людей. "
            "Эти сведения помогают установить место и время события, а также связи между участниками. "
            "Паспорт 00 00 000000 был указан при оформлении протокола допроса."
        )
        entities = Neo4jGraphWriter._normalise_entities([{
            "type": "person", "name": "Иванов Иван Иванович",
            "properties": {"role": "свидетель", "embedding_text": unsafe_text},
        }], "case", "document")
        resulting_text = entities[0]["properties"].get("embedding_text", "")
        self.assertNotEqual(resulting_text, unsafe_text)
        self.assertNotIn("000000", resulting_text)

    def test_accepts_birth_place_relation(self):
        entities = Neo4jGraphWriter._normalise_entities([
            {"type": "person", "name": "Иванов Иван", "properties": {}},
            {"type": "location", "name": "г. Калуга", "properties": {}},
        ], "case", "document")
        by_name = {entity["name"].casefold(): entity for entity in entities}
        relations = Neo4jGraphWriter._normalise_relations(
            [{"from": "Иванов Иван", "type": "BORN_IN", "to": "г. Калуга", "properties": {}}],
            by_name,
        )
        self.assertEqual(relations[0]["type"], "РОДИЛСЯ_В")

    def test_marks_time_as_not_ready_for_embedding(self):
        entities = Neo4jGraphWriter._normalise_entities(
            [{"type": "time", "name": "11.02.2015", "properties": {}}], "case", "document")
        self.assertFalse(entities[0]["properties"]["embedding_ready"])
        self.assertNotIn("embedding_text", entities[0]["properties"])

    def test_marks_name_only_person_as_not_ready_for_embedding(self):
        entities = Neo4jGraphWriter._normalise_entities(
            [{"type": "person", "name": "Улан", "properties": {}}], "case", "document")
        self.assertFalse(entities[0]["properties"]["embedding_ready"])
        self.assertNotIn("embedding_text", entities[0]["properties"])

    def test_enriches_sparse_person_with_event_context(self):
        entities = Neo4jGraphWriter._normalise_entities([
            {"type": "person", "name": "Петров Пётр", "properties": {"role": "свидетель"}},
            {"type": "event", "name": "Телефонный звонок", "properties": {
                "event_type": "звонок",
                "description": (
                    "Жена позвонила мужу в состоянии сильного волнения и сообщила, "
                    "что во дворе несколько человек избивают мужчину"
                ),
            }},
        ], "case", "document")
        by_name = {entity["name"].casefold(): entity for entity in entities}
        relations = Neo4jGraphWriter._normalise_relations([{
            "from": "Петров Пётр", "type": "PARTICIPATED_IN", "to": "Телефонный звонок",
            "properties": {"event_role": "получатель звонка"},
        }], by_name)
        Neo4jGraphWriter._enrich_embeddings_from_relations(entities, relations)
        person = next(entity for entity in entities if entity["label"] == "Person")
        self.assertTrue(person["properties"]["embedding_ready"])
        self.assertIn("избивают мужчину", person["properties"]["embedding_text"])
        self.assertIn("получатель звонка", person["properties"]["embedding_text"])

    def test_merges_incomplete_name_variants_and_rewrites_relations(self):
        cleaned = QwenExtractor._clean_extraction({
            "entities": [
                {"type": "person", "name": "Улан", "properties": {}},
                {"type": "person", "name": "Улан (не полное имя)", "properties": {"role": "знакомый"}},
                {"type": "event", "name": "Встреча", "properties": {"event_type": "meeting"}},
            ],
            "relations": [{"from": "Улан", "type": "PARTICIPATED_IN", "to": "Встреча",
                           "properties": {}}],
        })
        people = [item for item in cleaned["entities"] if item["type"] == "person"]
        self.assertEqual(len(people), 1)
        self.assertEqual(people[0]["name"], "Улан (не полное имя)")
        self.assertEqual(people[0]["properties"]["aliases"], ["Улан"])
        self.assertEqual(cleaned["relations"][0]["from"], "Улан (не полное имя)")

    def test_reclassifies_organization_extracted_as_person(self):
        cleaned = QwenExtractor._clean_extraction({
            "entities": [{"type": "person", "name": "УФМС России по Калужской области",
                          "properties": {"role": "организация"}}],
            "relations": [],
        })
        self.assertEqual(cleaned["entities"][0]["type"], "organization")
        self.assertNotIn("role", cleaned["entities"][0]["properties"])

    def test_normalises_event_type_and_flags_description_conflict(self):
        cleaned = QwenExtractor._clean_extraction({
            "entities": [
                {"type": "event", "name": "допрос специалиста", "properties": {
                    "event_type": "diligence", "description": "Проведен допрос специалиста."}},
                {"type": "event", "name": "Допрос Пановой", "properties": {
                    "event_type": "допрос", "description": "Сотрудник выдал паспорт Пановой."}},
            ],
            "relations": [],
        })
        first, second = cleaned["entities"]
        self.assertEqual(first["properties"]["event_type"], "допрос")
        self.assertNotIn("quality_status", first["properties"])
        self.assertEqual(second["properties"]["quality_status"], "needs_review")
        entities = Neo4jGraphWriter._normalise_entities([second], "case", "document")
        self.assertFalse(entities[0]["properties"]["embedding_ready"])

    def test_normalises_subject_relations_and_event_direction(self):
        entities = Neo4jGraphWriter._normalise_entities([
            {"type": "person", "name": "Панова"},
            {"type": "event", "name": "Звонок", "properties": {"topic": "происшествие"}},
            {"type": "organization", "name": "АД Пластик"},
        ], "case", "document")
        by_name = {entity["name"].casefold(): entity for entity in entities}
        relations = Neo4jGraphWriter._normalise_relations([
            {"from": "Звонок", "type": "PARTICIPATED_IN", "to": "Панова",
             "properties": {"event_role": "инициатор звонка"}},
            {"from": "Панова", "type": "WORKED_AT", "to": "АД Пластик"},
            {"from": "Панова", "type": "OCCURRED_AT_TIME", "to": "Звонок"},
        ], by_name)
        self.assertEqual([item["type"] for item in relations], ["УЧАСТВОВАЛ_В", "РАБОТАЛ_В"])
        self.assertEqual(relations[0]["from_id"], by_name["панова"]["id"])
        self.assertEqual(relations[0]["properties"]["роль_в_событии"], "инициатор звонка")

    def test_people_are_merged_across_documents_but_events_are_not(self):
        raw = [{"type": "person", "name": "Панова Наталья Александровна"},
               {"type": "event", "name": "Допрос Пановой"}]
        first = Neo4jGraphWriter._normalise_entities(raw, "case", "document-1")
        second = Neo4jGraphWriter._normalise_entities(raw, "case", "document-2")
        self.assertEqual(first[0]["id"], second[0]["id"])
        self.assertNotEqual(first[1]["id"], second[1]["id"])

    def test_merges_focused_event_pass_without_duplicates(self):
        merged = QwenExtractor._merge_extractions(
            {"entities": [{"type": "person", "name": "Панова"}], "relations": []},
            {"entities": [{"type": "person", "name": "Панова"},
                          {"type": "event", "name": "Избиение"},
                          {"type": "location", "name": "ул. Плеханова"}],
             "relations": [{"from": "Избиение", "type": "OCCURRED_AT", "to": "ул. Плеханова"}]},
        )
        self.assertEqual(len(merged["entities"]), 3)
        self.assertEqual(len(merged["relations"]), 1)

    @patch("graph_importer.requests.post")
    def test_retries_malformed_llm_json(self, post):
        malformed = Mock()
        malformed.raise_for_status.return_value = None
        malformed.json.return_value = {"response": '{"entities": [}' }
        valid = Mock()
        valid.raise_for_status.return_value = None
        valid.json.return_value = {"response": '{"entities": [], "relations": []}' }
        post.side_effect = [malformed, valid]
        result = QwenExtractor("qwen", "http://ollama")._generate("prompt")
        self.assertEqual(result, {"entities": [], "relations": []})
        self.assertEqual(post.call_count, 2)
        self.assertIsInstance(post.call_args.kwargs["json"]["format"], dict)

    def test_splits_event_properties_out_of_location(self):
        extraction = {"entities": [{
            "type": "location", "name": "кабинет №301",
            "properties": {"event_type": "допрос", "date": "05.03.2015",
                           "description": "место проведения допроса"},
        }], "relations": []}
        expanded = QwenExtractor._expand_combined_event_locations(extraction)
        self.assertEqual([item["type"] for item in expanded["entities"]], ["location", "event"])
        self.assertEqual(expanded["relations"][0]["type"], "OCCURRED_AT")
        self.assertEqual(expanded["relations"][0]["to"], "кабинет №301")

    def test_does_not_turn_static_location_category_into_event(self):
        extraction = {"entities": [{
            "type": "location", "name": "квартира №12",
            "properties": {"event_type": "жилище", "description": "место проживания Пановой"},
        }], "relations": []}
        expanded = QwenExtractor._expand_combined_event_locations(extraction)
        self.assertEqual(len(expanded["entities"]), 1)
        self.assertEqual(expanded["relations"], [])

    def test_recovers_action_name_from_location_description(self):
        extraction = {"entities": [{
            "type": "location", "name": "дом №44",
            "properties": {"event_type": "место событий", "description": "место нахождения избитого мужчины"},
        }], "relations": []}
        expanded = QwenExtractor._expand_combined_event_locations(extraction)
        event = next(item for item in expanded["entities"] if item["type"] == "event")
        self.assertEqual(event["properties"]["event_type"], "избиение")

    def test_recovers_one_shared_event_from_person_properties(self):
        extraction = {"entities": [
            {"type": "person", "name": "Татаринцев Дмитрий", "properties": {
                "event_type": "избиение", "date": "2015-02-11", "description": "Избил мужчину."}},
            {"type": "person", "name": "Леонов Юрий", "properties": {
                "event_type": "избиение", "date": "2015-02-11", "description": "Присутствовал при избиении."}},
        ], "relations": []}
        expanded = QwenExtractor._expand_combined_event_locations(extraction)
        events = [item for item in expanded["entities"] if item["type"] == "event"]
        participation = [item for item in expanded["relations"] if item["type"] == "PARTICIPATED_IN"]
        self.assertEqual(len(events), 1)
        self.assertEqual(len(participation), 2)
        self.assertEqual({item["to"] for item in participation}, {events[0]["name"]})
        self.assertNotIn("event_type", expanded["entities"][0]["properties"])

    def test_merges_person_and_location_event_when_location_has_no_date(self):
        extraction = {"entities": [
            {"type": "person", "name": "Татаринцев Дмитрий", "properties": {
                "event_type": "избиение", "date": "2015-02-11", "description": "Избил мужчину."}},
            {"type": "location", "name": "г. Калуга, ул. Плеханова, д. 44", "properties": {
                "event_type": "избиение", "description": "Место избиения."}},
        ], "relations": []}
        expanded = QwenExtractor._expand_combined_event_locations(extraction)
        events = [item for item in expanded["entities"] if item["type"] == "event"]
        self.assertEqual(len(events), 1)
        self.assertEqual({item["to"] for item in expanded["relations"]
                          if item["type"] == "PARTICIPATED_IN"}, {events[0]["name"]})
        self.assertEqual({item["from"] for item in expanded["relations"]
                          if item["type"] == "OCCURRED_AT"}, {events[0]["name"]})

    def test_rejects_non_cyrillic_event_artifact(self):
        entities = Neo4jGraphWriter._normalise_entities(
            [{"type": "event", "name": "ConsNonform", "properties": {}}], "case", "document")
        self.assertEqual(entities, [])

    def test_accepts_russian_participation_relation_and_resolves_initials(self):
        entities = Neo4jGraphWriter._normalise_entities([
            {"type": "person", "name": "Панова Наталья Александровна"},
            {"type": "event", "name": "Допрос — кабинет №301"},
        ], "case", "document")
        by_name = {entity["name"].casefold(): entity for entity in entities}
        relations = Neo4jGraphWriter._normalise_relations([{
            "from": "Панова Н.А.", "type": "УЧАСТВОВАЛА_В", "to": "Допрос",
            "properties": {"event_role": "свидетель"},
        }], by_name)
        self.assertEqual(len(relations), 1)
        self.assertEqual(relations[0]["type"], "УЧАСТВОВАЛ_В")
        self.assertEqual(relations[0]["properties"]["роль_в_событии"], "свидетель")

    def test_accepts_russian_entity_type_alias(self):
        entities = Neo4jGraphWriter._normalise_entities(
            [{"type": "событие", "name": "Допрос", "properties": {}}], "case", "document")
        self.assertEqual(entities[0]["label"], "Event")

    def test_chunks_long_text_on_paragraph_boundaries(self):
        chunks = QwenExtractor._chunk_text("первый абзац\nвторой абзац\nтретий абзац", limit=30)
        self.assertEqual(chunks, ["первый абзац\nвторой абзац", "третий абзац"])


if __name__ == "__main__":
    unittest.main()
