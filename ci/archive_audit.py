"""Check the exact repository/tag and image configuration inside a Docker save."""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path, PurePosixPath
import re
import tarfile


def audit_archive(path, offline_image, image_id):
    if (not isinstance(offline_image, str) or not re.fullmatch(r'univer-community:[0-9]{8}-[0-9]{4}', offline_image)
            or not isinstance(image_id, str) or not re.fullmatch(r'sha256:[0-9a-f]{64}', image_id)):
        raise ValueError('Expected the short offline image reference and an immutable image ID')
    path = Path(path)
    with tarfile.open(path, 'r:') as archive:
        members = archive.getmembers()
        def read_member(name, maximum):
            matches = [entry for entry in members if entry.name == name]
            if len(matches) != 1 or not matches[0].isfile() or not 0 < matches[0].size <= maximum:
                raise ValueError('Docker archive metadata is missing, duplicated or oversized')
            with archive.extractfile(matches[0]) as stream:
                return stream.read(maximum + 1)
        manifest = json.loads(read_member('manifest.json', 1024 * 1024))
        if not isinstance(manifest, list) or len(manifest) != 1 or not isinstance(manifest[0], dict):
            raise ValueError('The offline archive must contain exactly one image manifest')
        entry = manifest[0]
        if entry.get('RepoTags') != [offline_image]:
            raise ValueError('The offline archive must contain only the requested short image name/date tag')
        config_name = entry.get('Config')
        if (not isinstance(config_name, str) or len(config_name) > 256 or '\\' in config_name
                or PurePosixPath(config_name).is_absolute() or any(part in ('', '.', '..') for part in config_name.split('/'))):
            raise ValueError('The Docker image configuration path is invalid')
        config = read_member(config_name, 4 * 1024 * 1024)
        config_digest = 'sha256:' + hashlib.sha256(config).hexdigest()
        seen = set()

        def read_blob(digest):
            if not isinstance(digest, str) or not re.fullmatch(r'sha256:[0-9a-f]{64}', digest):
                raise ValueError('The OCI image descriptor digest is invalid')
            blob = read_member('blobs/sha256/' + digest[7:], 4 * 1024 * 1024)
            if 'sha256:' + hashlib.sha256(blob).hexdigest() != digest:
                raise ValueError('The saved OCI descriptor content does not match its digest')
            return blob

        def references_config(digest, depth=0):
            if not isinstance(digest, str) or not re.fullmatch(r'sha256:[0-9a-f]{64}', digest):
                raise ValueError('The OCI image descriptor digest is invalid')
            if depth > 8 or len(seen) > 64 or digest in seen:
                raise ValueError('The OCI descriptor graph is cyclic or too deep')
            seen.add(digest)
            document = json.loads(read_blob(digest))
            if not isinstance(document, dict) or document.get('schemaVersion') != 2:
                raise ValueError('Unsupported OCI descriptor document')
            if isinstance(document.get('config'), dict):
                target = document['config'].get('digest')
                if target != config_digest:
                    return False
                return read_blob(target) == config
            children = document.get('manifests')
            if not isinstance(children, list) or not 1 <= len(children) <= 64:
                raise ValueError('The OCI image index is incomplete')
            for child in children:
                if not isinstance(child, dict):
                    raise ValueError('The OCI image descriptor is invalid')
                platform = child.get('platform')
                if platform is not None and not isinstance(platform, dict):
                    raise ValueError('The OCI image platform is invalid')
                if platform is not None and (platform.get('os') != 'linux' or platform.get('architecture') != 'amd64'):
                    continue
                if references_config(child.get('digest'), depth + 1):
                    return True
            return False

        # Classic Docker uses a config digest for Id. The containerd image store
        # can instead return the OCI manifest/index digest; verify that chain.
        if config_digest != image_id and not references_config(image_id):
            raise ValueError('The saved archive differs from the exact container image that passed verification')
    return {'status': 'PASS', 'image_id': image_id, 'repo_tags': [offline_image], 'archive_filename': path.name}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path)
    parser.add_argument('offline_image')
    parser.add_argument('image_id')
    parser.add_argument('receipt', type=Path)
    args = parser.parse_args()
    result = audit_archive(args.archive, args.offline_image, args.image_id)
    with args.receipt.open('x', encoding='utf-8') as stream:
        json.dump(result, stream, indent=2); stream.write('\n')
    print('Offline archive identity PASS: ' + args.offline_image)


if __name__ == '__main__':
    main()
