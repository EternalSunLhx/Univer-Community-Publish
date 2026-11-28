import copy
import unittest
from ci import publish
from ci import release_common as common
from ci.tests.test_sources import SourceApi, SOURCE_CONFIG, NEXT_SHA


class SourceNotesTests(unittest.TestCase):
    def result(self, components):
        return {'schema_version': 2, 'publication_version': '20261128-1030',
                'components': components, 'upstream': components['workspace']['identity'],
                'maintenance_sha': 'a' * 40, 'run_id': 123,
                'image': 'ghcr.io/eternalsunlhx/univer-community', 'image_tag': '20261128-1030',
                'offline_image': 'univer-community:20261128-1030',
                'archive_filename': 'univer-community-20261128-1030-linux-amd64.tar',
                'archive_sha256': 'b' * 64, 'image_digest': 'sha256:' + 'c' * 64}

    def test_branch_notes_show_actual_commit_and_compare_commits_without_inventing_a_release(self):
        api = SourceApi(); before = common.components_snapshot(api, SOURCE_CONFIG)
        old_commit = before['pptist']['identity']['commit']
        api.branch_commit = NEXT_SHA; after = common.components_snapshot(api, SOURCE_CONFIG)
        notes = publish.release_notes(self.result(after), {'schema_version': 2, 'components': before}, SOURCE_CONFIG)
        self.assertIn('2.0.0 @ ' + NEXT_SHA[:12], notes)
        self.assertIn('/compare/' + old_commit + '...' + NEXT_SHA, notes)
        self.assertIn('[提交说明](https://github.com/pipipi-pikachu/PPTist/commit/' + NEXT_SHA, notes)
        self.assertNotIn('PPTist/releases/tag/', notes)

    def test_monorepo_package_tag_links_to_the_real_tag_source(self):
        current = common.components_snapshot(SourceApi(), SOURCE_CONFIG)
        notes = publish.release_notes(self.result(current), None, SOURCE_CONFIG)
        self.assertIn('[标签源码](https://github.com/apostrophecms/apostrophe/tree/sanitize-html@2.18.2)', notes)
        self.assertNotIn('apostrophe/releases/tag/sanitize-html', notes)
        self.assertIn('Word/PPT 使用版本比较保存', notes)
