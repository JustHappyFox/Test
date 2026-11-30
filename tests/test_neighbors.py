import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tools"))
import neighbors as nb  # noqa: E402

PAGE = """
<div class="tgme_widget_message_wrap"><div class="tgme_widget_message" data-post="legai/100">
<a class="tgme_widget_message_owner_name" href="https://t.me/legai">Legai</a>
<a class="tgme_widget_message_forwarded_from_name" href="https://t.me/StarsHub/55">Stars Hub</a>
<div class="tgme_widget_message_text">Спонсоры: @Zvezda_Kanal, @giftrobot и <a href="https://t.me/boost/NewChan">буст</a>,
пишите на mail@gmail.com, ссылка t.me/joinchat/AbCdEf, <a href="https://t.me/+AbCdEf">приват</a>,
пост https://t.me/OtherOne/12 и t.me/s/WebView1</div>
<time datetime="2026-11-20T10:00:00+00:00"></time></div></div>
<div class="tgme_widget_message_wrap"><div class="tgme_widget_message" data-post="legai/98">
<time datetime="2026-11-19T10:00:00+00:00"></time></div></div>
"""


class MentionsTests(unittest.TestCase):
    def test_collects_channels_not_self_bots_or_service_links(self):
        self.assertEqual(nb.mentions(PAGE, "legai"),
                         {"starshub", "zvezda_kanal", "newchan", "otherone", "webview1"})

    def test_page_lowest_id_and_oldest_date(self):
        low, oldest = nb.page_ids_dates(PAGE)
        self.assertEqual(low, 98)
        self.assertEqual(oldest.isoformat(), "2026-11-19T10:00:00+00:00")


if __name__ == "__main__":
    unittest.main()
