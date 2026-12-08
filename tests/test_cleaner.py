import unittest
import pandas as pd
import contact_lot_cleaner as clc


class TestContactLotCleaner(unittest.TestCase):
    def test_split_name(self):
        self.assertEqual(clc.split_name("John Doe"), ("John", "Doe"))
        self.assertEqual(clc.split_name("Jan Gabriel Chavez"), ("Jan", "Gabriel Chavez"))
        self.assertEqual(clc.split_name("Cher"), ("Cher", ""))
        self.assertEqual(clc.split_name(""), ("", ""))
        self.assertEqual(clc.split_name("   "), ("", ""))

    def test_digits_only(self):
        self.assertEqual(clc.digits_only("+1 (555) 123-4567"), "15551234567")
        self.assertEqual(clc.digits_only("+63 915 915 0901"), "639159150901")
        self.assertEqual(clc.digits_only(""), "")
        self.assertEqual(clc.digits_only("   "), "")

    def test_canonical_country(self):
        self.assertEqual(clc.canonical_country("USA"), "United States")
        self.assertEqual(clc.canonical_country("US"), "United States")
        self.assertEqual(clc.canonical_country("u.s.a."), "United States")
        self.assertEqual(clc.canonical_country("UK"), "United Kingdom")
        self.assertEqual(clc.canonical_country("philippines"), "Philippines")
        self.assertIsNone(clc.canonical_country(""))

    def test_region_for_country(self):
        self.assertEqual(clc.region_for_country("Philippines"), "SEA")
        self.assertEqual(clc.region_for_country("United States"), "NA")
        self.assertEqual(clc.region_for_country("Australia"), "ANZ")
        self.assertEqual(clc.region_for_country("Germany"), "DACH")
        self.assertEqual(clc.region_for_country("United Kingdom"), "UKI")
        self.assertEqual(clc.region_for_country("NonexistentLand"), "")

    def test_title_is_excluded(self):
        excluded = ["intern", "student", "assistant", "retired"]
        self.assertTrue(clc.title_is_excluded("Marketing Intern", excluded))
        self.assertTrue(clc.title_is_excluded("Graduate Student", excluded))
        self.assertTrue(clc.title_is_excluded("Executive Assistant", excluded))
        self.assertFalse(clc.title_is_excluded("Chief Executive Officer", excluded))
        self.assertFalse(clc.title_is_excluded("Database Administrator", excluded))
        self.assertFalse(clc.title_is_excluded("", excluded))
        self.assertFalse(clc.title_is_excluded(None, excluded))

    def test_clean_pipeline_end_to_end(self):
        data = {
            "Full Name": ["Jane Doe", "Bob Intern"],
            "Company": ["Acme Corp", "Beta LLC"],
            "Country": ["United States", "United States"],
            "Phone": ["+1 (212) 555-0199", "+1-202-555-0143"],
            "Job Title": ["VP of Operations", "Summer Intern"],
            "Email": ["jane@acme.com", "bob@beta.com"],
        }
        df = pd.DataFrame(data)
        cleaned_df = clc.clean(df, target_countries=["United States"], excluded_titles=["intern", "student"])

        # Check total rows
        self.assertEqual(len(cleaned_df), 2)

        # Retrieve row for Jane Doe
        jane_rows = cleaned_df[cleaned_df["Full Name"] == "Jane Doe"]
        self.assertEqual(len(jane_rows), 1)
        jane = jane_rows.iloc[0]
        self.assertEqual(jane["Upload"], "Yes")
        self.assertEqual(jane["Result Code"], "New")
        self.assertEqual(jane["First Name"], "Jane")
        self.assertEqual(jane["Last Name"], "Doe")
        self.assertEqual(jane["Region"], "NA")
        self.assertEqual(jane["Phone"], "12125550199")

        # Retrieve row for Bob Intern (disqualified lead)
        bob_rows = cleaned_df[cleaned_df["Full Name"] == "Bob Intern"]
        self.assertEqual(len(bob_rows), 1)
        bob = bob_rows.iloc[0]
        self.assertEqual(bob["Upload"], "Yes")
        self.assertEqual(bob["Result Code"], "DNC - Not Target Job Title")
        self.assertEqual(bob["First Name"], "Bob")
        self.assertEqual(bob["Last Name"], "Intern")


    def test_domestic_number_without_plus_stays_in_row_country(self):
        # A US number written without "+1" must not be read as +64 (NZ), +32 (BE) or +36 (HU).
        for raw, expected in [("(646) 207-4500", "16462074500"),
                              ("321 555 0100", "13215550100"),
                              ("361 555 0100", "13615550100")]:
            self.assertEqual(clc.detect_number_iso2(raw, "US", {"US"}), (expected, "US"), raw)
        df = pd.DataFrame({"Full Name": ["Ann Lee"], "Company": ["Acme"],
                           "Country": ["United States"], "Phone": ["(646) 207-4500"]})
        row = clc.clean(df, ["United States"], []).iloc[0]
        self.assertEqual(row["Phone"], "16462074500")
        self.assertEqual(row["Country"], "United States")
        self.assertEqual(row["Region"], "NA")
        self.assertEqual(row["Result Code"], "New")

    def test_international_number_without_plus_still_detected(self):
        # Excel often drops the leading "+"; a full international number must still resolve.
        self.assertEqual(clc.detect_number_iso2("442079460958", "US", {"GB"}), ("442079460958", "GB"))
        self.assertEqual(clc.detect_number_iso2("+64 6 207 4500", "US", {"US"}), ("6462074500", "NZ"))

    def test_detect_phone_columns_skips_non_phone_fields(self):
        cols = ["Phone", "Phone #", "Account Phone", "Mobile (Valid)", "Contact Number",
                "Number of Employees", "Contact Name", "Contact Title", "Contact ID", "Email"]
        self.assertEqual(clc.detect_phone_columns(cols),
                         ["Phone", "Phone #", "Account Phone", "Mobile (Valid)", "Contact Number"])

    def test_no_target_countries_splits_multi_number_cells(self):
        df = pd.DataFrame({"Full Name": ["Ann Lee"],
                           "Phone": ["+1 212 555 0100; +1 646 207 4500"],
                           "Mobile": ["+1 212 555 0100"]})
        row = clc.clean(df, [], []).iloc[0]
        self.assertEqual(row["Phone"], "12125550100")
        self.assertEqual(row["Phone 2"], "16462074500")
        self.assertEqual(row["Phone3"], "")

    def test_mozambique_region(self):
        self.assertEqual(clc.region_for_country("Mozambique"), "Africa")

    def test_title_keywords_match_whole_words(self):
        excluded = ["intern", "vice president"]
        self.assertFalse(clc.title_is_excluded("International Sales Director", excluded))
        self.assertFalse(clc.title_is_excluded("Head of Internal Audit", excluded))
        self.assertTrue(clc.title_is_excluded("Intern - Marketing", excluded))
        self.assertTrue(clc.title_is_excluded("Senior Vice President, Sales", excluded))
        self.assertFalse(clc.title_is_excluded("Vice-Presidential Aide", excluded))

    def test_full_name_built_from_first_and_last_columns(self):
        df = pd.DataFrame({"First Name": ["Mary Ann"], "Last Name": ["Smith"], "Company Name": ["Acme"]})
        out = clc.clean(df, [], [])
        row = out.iloc[0]
        self.assertEqual((row["Full Name"], row["First Name"], row["Last Name"]), ("Mary Ann Smith", "Mary Ann", "Smith"))
        self.assertEqual(row["Company Name"], "Acme")
        self.assertNotIn("First Name (original)", out.columns)
        self.assertNotIn("Last Name (original)", out.columns)

    def test_company_name_is_not_used_as_full_name(self):
        df = pd.DataFrame({"Company Name": ["Acme"], "Name": ["Jane Doe"]})
        row = clc.clean(df, [], []).iloc[0]
        self.assertEqual((row["Full Name"], row["Company Name"]), ("Jane Doe", "Acme"))

if __name__ == "__main__":
    unittest.main()
