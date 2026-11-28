from __future__ import annotations

import hashlib
import io
import json
from pathlib import Path
import tarfile
import tempfile
import unittest

from ci.archive_audit import audit_archive


class ArchiveTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(); self.addCleanup(temporary.cleanup)
        self.path = Path(temporary.name) / 'univer-community-20261128-0834-linux-amd64.tar'
        self.image = 'univer-community:20261128-0834'
        self.config = b'{"architecture":"amd64","os":"linux"}'
        self.image_id = 'sha256:' + hashlib.sha256(self.config).hexdigest()

    def archive(self, tags=None, *, config=None, duplicate=False, config_path='config.json', extra_image=False):
        manifest = [{'Config': config_path, 'RepoTags': tags if tags is not None else [self.image], 'Layers': []}]
        if extra_image: manifest.append(manifest[0])
        with tarfile.open(self.path, 'w') as archive:
            for name, content in [('manifest.json', json.dumps(manifest).encode()), (config_path, config or self.config)]:
                info = tarfile.TarInfo(name); info.size = len(content); archive.addfile(info, io.BytesIO(content))
                if duplicate and name == 'manifest.json': archive.addfile(info, io.BytesIO(content))

    def test_exported_image_has_exact_short_name_date_and_verified_configuration(self):
        self.archive()
        self.assertEqual(audit_archive(self.path, self.image, self.image_id), {
            'status': 'PASS', 'image_id': self.image_id, 'repo_tags': [self.image], 'archive_filename': self.path.name})

    def test_registry_prefix_project_prefix_or_additional_tags_are_rejected(self):
        for tags in (['ghcr.io/eternalsunlhx/univer-community:20261128-0834'],
                     ['univer-community:univer-community-20261128-0834'],
                     [self.image, 'extra:tag'], []):
            with self.subTest(tags=tags):
                self.archive(tags)
                with self.assertRaises(ValueError): audit_archive(self.path, self.image, self.image_id)

    def test_wrong_saved_image_configuration_is_rejected(self):
        self.archive(config=b'{}')
        with self.assertRaises(ValueError): audit_archive(self.path, self.image, self.image_id)

    def test_duplicate_or_multiple_manifests_are_rejected(self):
        for values in ({'duplicate': True}, {'extra_image': True}):
            with self.subTest(values=values):
                self.archive(**values)
                with self.assertRaises(ValueError): audit_archive(self.path, self.image, self.image_id)

    def test_parent_and_absolute_config_paths_are_rejected_without_extraction(self):
        for path in ('../config.json', '/config.json', 'dir/../config.json', 'dir\\config.json'):
            with self.subTest(path=path):
                self.archive(config_path=path)
                with self.assertRaises(ValueError): audit_archive(self.path, self.image, self.image_id)

    def test_containerd_index_identity_must_reference_the_same_saved_configuration(self):
        config_sha = hashlib.sha256(self.config).hexdigest()
        config_path = 'blobs/sha256/' + config_sha
        manifest = json.dumps({'schemaVersion': 2, 'config': {'digest': 'sha256:' + config_sha}}).encode()
        manifest_sha = hashlib.sha256(manifest).hexdigest()
        index = json.dumps({'schemaVersion': 2, 'manifests': [{'digest': 'sha256:' + manifest_sha,
                           'platform': {'os': 'linux', 'architecture': 'amd64'}}]}).encode()
        index_sha = hashlib.sha256(index).hexdigest()
        with tarfile.open(self.path, 'w') as archive:
            for name, content in [('manifest.json', json.dumps([{'Config': config_path, 'RepoTags': [self.image]}]).encode()),
                                  (config_path, self.config), ('blobs/sha256/' + manifest_sha, manifest),
                                  ('blobs/sha256/' + index_sha, index)]:
                info = tarfile.TarInfo(name); info.size = len(content); archive.addfile(info, io.BytesIO(content))
        result = audit_archive(self.path, self.image, 'sha256:' + index_sha)
        self.assertEqual(result['image_id'], 'sha256:' + index_sha)
        with self.assertRaises(ValueError): audit_archive(self.path, self.image, 'sha256:' + 'f'*64)
