import unittest
from banner_tracker.exporter import _banner_duplicate_key

class BannerDuplicateIdentityTests(unittest.TestCase):
    def form(self, sender_id):
        return {"submitted_at":"2026-09-01T14:09:13+07:00","dealer":"ca6",
                "outlet_name":"Kru   vann","phone":"096-440-7878",
                "latitude":11.510652,"longitude":105.0383608,"sender_id":sender_id}

    def test_sender_does_not_change_duplicate_identity(self):
        signature=(("Water",1,"OK"),)
        self.assertEqual(_banner_duplicate_key(self.form(533808838),signature),
                         _banner_duplicate_key(self.form(679483012),signature))

    def test_coordinate_or_banner_change_is_not_duplicate(self):
        signature=(("Water",1,"OK"),)
        changed=self.form(679483012); changed["latitude"]=11.520652
        self.assertNotEqual(_banner_duplicate_key(self.form(533808838),signature),
                            _banner_duplicate_key(changed,signature))
        self.assertNotEqual(_banner_duplicate_key(self.form(533808838),signature),
                            _banner_duplicate_key(self.form(679483012),(("Water",2,"OK"),)))

if __name__ == "__main__": unittest.main()
