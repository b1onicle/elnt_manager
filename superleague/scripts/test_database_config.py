import unittest
from pathlib import Path

from database_config import database_config


class DatabaseConfigTest(unittest.TestCase):
    def test_local_keeps_legacy_fields(self):
        result = database_config({"DB_HOST": "localhost", "DB_PASSWORD": "local"})
        self.assertEqual(result["password"], "local")
        self.assertEqual(result["user"], "postgres")
        self.assertEqual(result["dbname"], "postgres")

    def test_cloud_roles_are_separate(self):
        env = {
            "ELNT_DATABASE": "supabase",
            "SUPABASE_DB_HOST": "test.pooler.supabase.com",
            "SUPABASE_PROJECT_REF": "project",
            "SUPABASE_DB_PASSWORD": "admin",
            "ELNT_DB_PASSWORD": "app",
        }
        app = database_config(env)
        admin = database_config(env, migration=True)
        self.assertEqual((app["user"], app["password"]), ("elnt_manager.project", "app"))
        self.assertEqual((admin["user"], admin["password"]), ("postgres.project", "admin"))
        self.assertEqual(app["sslmode"], "verify-full")
        self.assertTrue(Path(app["sslrootcert"]).is_file())
        del env["ELNT_DB_PASSWORD"]
        self.assertIsNone(database_config(env)["password"])

    def test_invalid_target_cannot_fall_back(self):
        with self.assertRaises(ValueError):
            database_config({"ELNT_DATABASE": "other"})
        with self.assertRaises(ValueError):
            database_config({"ELNT_DATABASE": "local"}, migration=True)
