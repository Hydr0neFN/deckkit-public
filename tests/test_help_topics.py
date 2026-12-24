"""`deck help <topic>`: on-demand reference that the agent skill points to."""
import pytest

TOPICS = ["ops", "review", "engines", "push"]


def test_help_lists_topics(deck):
    r = deck("cli", "help")
    assert r.rc == 0, r
    for t in TOPICS:
        assert t in r.out


@pytest.mark.parametrize("topic", TOPICS)
def test_help_topic_prints_text(deck, topic):
    r = deck("cli", "help", topic)
    assert r.rc == 0, r
    assert f"deck help {topic}" in r.out


def test_help_ops_mentions_core_ops(deck):
    r = deck("cli", "help", "ops")
    for op in ("set_text", "replace", "import", "duplicate", "remove_shape", "image", "pagenums", "animate"):
        assert op in r.out


def test_help_unknown_topic_exits_2(deck):
    r = deck("cli", "help", "TEST_MOCK_nosuchtopic")
    assert r.rc == 2, r
