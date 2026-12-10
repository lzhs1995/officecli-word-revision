"""Persistence for one prepared Word export; no desktop or broker operations.

The manifest is caller-pinned. Adoption restores the same private session, while
an exclusive, durable dispatch intent permits at most one use. An interrupted
intent is deliberately not a retry token or a resumable native operation.
"""
from __future__ import annotations

import hashlib
import importlib
import json
import os
from pathlib import Path
import re
import stat
import time


MANIFEST_NAME = 'prepared.json'
DISPATCH_NAME = 'prepared-dispatch.json'
SCHEMA = 'wordrev-prepared-export-v1'
_LOADED_SOURCE_SHA256 = hashlib.sha256(Path(__file__).read_bytes()).hexdigest()


def require(value, message):
    if not value:
        raise ValueError('PREPARED_EXPORT: ' + message)


def plain_path(path):
    path = Path(path)
    require(path.is_absolute(), 'absolute path required')
    for part in (path, *path.parents):
        require(not part.is_symlink() and not getattr(part, 'is_junction', lambda: False)(),
                'symlink or junction: ' + str(part))
        if os.path.lexists(part):
            attributes = getattr(part.lstat(), 'st_file_attributes', 0)
            require(not attributes & getattr(stat, 'FILE_ATTRIBUTE_REPARSE_POINT', 0x400),
                    'reparse point: ' + str(part))
    return path


def identity(path, *, directory=False):
    path = plain_path(path)
    info = path.lstat()
    require(stat.S_ISDIR(info.st_mode) if directory else stat.S_ISREG(info.st_mode),
            'wrong file type: ' + str(path))
    result = dict(device=info.st_dev, inode=info.st_ino)
    if not directory:
        result.update(bytes=info.st_size, mtime_ns=info.st_mtime_ns, ctime_ns=info.st_ctime_ns)
        if os.name == 'nt':
            # st_ctime is creation time on supported Windows Python versions.
            # NTFS ChangeTime changes on a write even if LastWriteTime is restored.
            result['change_time_100ns'] = windows_change_time(path, info)
    return result


def windows_change_time(path, expected):
    import ctypes
    import msvcrt
    from ctypes import wintypes

    class BasicInfo(ctypes.Structure):
        _fields_ = [('CreationTime', ctypes.c_longlong), ('LastAccessTime', ctypes.c_longlong),
                    ('LastWriteTime', ctypes.c_longlong), ('ChangeTime', ctypes.c_longlong),
                    ('FileAttributes', wintypes.DWORD)]

    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    query = kernel.GetFileInformationByHandleEx
    query.argtypes = (wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD)
    query.restype = wintypes.BOOL
    fd = os.open(path, os.O_RDONLY | getattr(os, 'O_BINARY', 0))
    try:
        actual = os.fstat(fd)
        require((actual.st_dev, actual.st_ino) == (expected.st_dev, expected.st_ino),
                'file changed before Windows identity query')
        value = BasicInfo()
        if not query(wintypes.HANDLE(msvcrt.get_osfhandle(fd)), 0, ctypes.byref(value), ctypes.sizeof(value)):
            raise ctypes.WinError(ctypes.get_last_error())
        return value.ChangeTime
    finally:
        os.close(fd)


def file_record(path):
    path = plain_path(path)
    before = identity(path)
    fd = os.open(path, os.O_RDONLY | getattr(os, 'O_NOFOLLOW', 0))
    with os.fdopen(fd, 'rb') as handle:
        info = os.fstat(handle.fileno())
        require(stat.S_ISREG(info.st_mode) and (info.st_dev, info.st_ino) ==
                (before['device'], before['inode']), 'file changed while opening')
        digest = hashlib.sha256()
        size = 0
        for chunk in iter(lambda: handle.read(1024 * 1024), b''):
            digest.update(chunk)
            size += len(chunk)
    require(identity(path) == before and size == before['bytes'], 'file changed while reading')
    return dict(path=str(path), identity=before, sha256=digest.hexdigest())


def pin(path):
    record = file_record(path)
    return dict(path=record['path'], bytes=record['identity']['bytes'], sha256=record['sha256'])


def checked(record, *, content=True):
    matches = file_record(record['path']) == record if content else identity(record['path']) == record['identity']
    require(matches, 'file identity or bytes changed: ' + record['path'])


def absent(path):
    require(not os.path.lexists(path), 'existing state must be reconciled: ' + str(path))


def exclusive_json(path, value):
    path = plain_path(path)
    raw = (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + '\n').encode('utf-8')
    flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, 'O_NOFOLLOW', 0)
    fd = os.open(path, flags, 0o600)
    with os.fdopen(fd, 'wb') as handle:
        handle.write(raw)
        handle.flush()
        os.fsync(handle.fileno())
    # Windows does not expose POSIX directory fsync. Exclusive creation and file
    # flush still apply there; on POSIX persist the directory entry as well.
    if os.name != 'nt':
        fd = os.open(path.parent, os.O_RDONLY)
        try:
            os.fsync(fd)
        finally:
            os.close(fd)
    return pin(path)


def code_records(service_file, worker):
    root = Path(service_file).resolve().parent
    names = ['word_pdf_service.py', 'word_prepared_export.py', 'word_runtime.py', 'word_workers.py']
    if worker['backend'] == 'word-com':
        names.append('word_windows_native.py')
    require(Path(__file__).resolve() == root / 'word_prepared_export.py' and
            hashlib.sha256(Path(__file__).read_bytes()).hexdigest() == _LOADED_SOURCE_SHA256,
            'prepared helper changed since import')
    for name in names:
        if name in ('word_pdf_service.py', 'word_prepared_export.py'):
            continue
        loaded = importlib.import_module(name[:-3])
        require(Path(loaded.__file__).resolve() == root / name,
                'loaded dependency is not the pinned sibling: ' + name)
    return [file_record(root / name) for name in names]


def paths_for(source, output, run_id, worker):
    output = Path(output)
    staging = (Path.home().resolve() / 'Library/Containers/com.microsoft.Word/Data'
               / 'Documents/wordrev-pdf' / run_id)
    if worker['backend'] == 'word-com':
        staging = Path(os.environ['LOCALAPPDATA']).resolve() / 'wordrev-pdf' / run_id
    evidence = output.parent / (output.stem + '.word-run-' + run_id[:8])
    return dict(source=str(source), output=str(output), evidence=str(evidence), staging=str(staging),
                owned=str(staging / ('wordrev_' + run_id[:12] + '.docx')),
                temporary=str(staging / 'export.pdf'), frozen_pdf=str(evidence / 'native-output.pdf'),
                claim=str(output.with_name('.' + output.name + '.wordrev-claim')))


def seal(session, service_file):
    """Called only after the existing private prepare() has completed."""
    require(session.claimed and len(session.events) == 1 and session.events[0]['stage'] == 'STAGING'
            and session.events[0]['status'] == 'PASS', 'one completed preparation required')
    source = file_record(session.source)
    staged = file_record(session.owned)
    require(source['sha256'] == staged['sha256'] == session.result['input_sha256'], 'source/staging changed')
    require(tuple(source['identity'][k] for k in ('device', 'inode', 'bytes', 'mtime_ns')) ==
            session.source_identity, 'source identity changed')
    paths = paths_for(session.source, session.output, session.run_id, session.worker)
    require(all(str(getattr(session, key)) == value for key, value in paths.items()), 'unexpected session paths')
    for key in ('output', 'temporary', 'frozen_pdf'):
        absent(paths[key])
    absent(session.evidence / 'result.json')
    absent(session.evidence / DISPATCH_NAME)
    claim = file_record(session.claim)
    require(json.loads(session.claim.read_bytes()) == dict(run_id=session.run_id,
            evidence=str(session.evidence), worker=session.worker), 'foreign output claim')
    manifest = dict(schema=SCHEMA, run_id=session.run_id, prepared_at=time.time(),
                    paths=paths, worker=session.worker,
                    directories={k: identity(paths[k], directory=True) for k in ('evidence', 'staging')},
                    source=source, staged=staged, claim=claim,
                    stage_log=file_record(session.evidence / 'stages.jsonl'), events=list(session.events),
                    code=code_records(service_file, session.worker), result=dict(session.result),
                    native_started=False)
    if session.worker.get('registry'):
        manifest['registry'] = file_record(session.worker['registry'])
    reference = exclusive_json(session.evidence / MANIFEST_NAME, manifest)
    # Do not alias mutable events/results into the sealed comparison record.
    manifest = json.loads(Path(reference['path']).read_bytes())
    session._prepared_manifest = reference
    session._prepared_record = manifest
    session._prepared_dispatch = None
    return dict(success=True, code='PREPARED', run_id=session.run_id, manifest=reference,
                input_unchanged=True, native_calls=0, broker_managed=False,
                evidence_dir=str(session.evidence), staging_dir=str(session.staging))


def read_manifest(path, digest):
    require(isinstance(digest, str) and re.fullmatch('[0-9a-f]{64}', digest), 'manifest SHA256 required')
    path = Path(path).absolute()
    reference = pin(path)
    require(reference['sha256'] == digest, 'manifest SHA256 changed')
    raw = path.read_bytes()
    require(hashlib.sha256(raw).hexdigest() == digest, 'manifest changed while reading')
    value = json.loads(raw)
    require(value.get('schema') == SCHEMA and value.get('native_started') is False, 'invalid preparation schema')
    require(isinstance(value.get('run_id'), str) and re.fullmatch('[0-9a-f]{32}', value['run_id']), 'invalid run id')
    return reference, value


def validate(reference, value, service_file, *, worker_id=None, worker_registry=None, dispatch=None,
             content=False):
    from word_workers import resolve_worker, check_output
    actual_ref, actual = read_manifest(reference['path'], reference['sha256'])
    require(actual_ref == reference and actual == value, 'prepared manifest changed')
    stored_worker = value['worker']
    worker = resolve_worker(worker_id if worker_id is not None else stored_worker['worker_id'],
                            worker_registry if worker_registry is not None else stored_worker.get('registry'))
    require(worker == stored_worker, 'worker identity or registry changed')
    paths = value['paths']
    require(paths == paths_for(paths['source'], paths['output'], value['run_id'], worker), 'session path binding changed')
    require(reference['path'] == str(Path(paths['evidence']) / MANIFEST_NAME), 'manifest relocated')
    check_output(worker, Path(paths['output']))
    for path in paths.values():
        plain_path(path)
    for key in ('evidence', 'staging'):
        require(identity(paths[key], directory=True) == value['directories'][key], 'directory identity changed: ' + key)
    require(value['code'] == code_records(service_file, worker), 'service/runtime/worker code changed')
    for key in ('source', 'staged', 'claim'):
        require(value[key]['path'] == paths[{'staged': 'owned'}.get(key, key)], 'record path changed')
        checked(value[key], content=content if key in ('source', 'staged') else True)
    if worker.get('registry'):
        require(value['registry']['path'] == worker['registry'], 'registry path changed')
        checked(value['registry'])
    require(value['source']['sha256'] == value['staged']['sha256'] == value['result']['input_sha256'], 'content binding changed')
    initial = value['result']
    require(initial.get('native_closed') is False and initial.get('success') is False
            and initial.get('run_id') == value['run_id'] and initial.get('worker') == worker
            and initial.get('input') == paths['source'] and initial.get('pdfPath') == paths['output']
            and initial.get('evidence_dir') == paths['evidence'] and initial.get('staging_dir') == paths['staging']
            and initial.get('owned_document') == paths['owned']
            and not any(k in initial for k in ('native_calls', 'word_native', 'frozen_pdf', 'cleanup', 'code')),
            'manifest is not an unused preparation')
    require(len(value['events']) == 1 and value['events'][0].get('stage') == 'STAGING'
            and value['events'][0].get('status') == 'PASS', 'unexpected preparation events')
    require(json.loads(Path(paths['claim']).read_bytes()) == dict(run_id=value['run_id'],
            evidence=paths['evidence'], worker=worker), 'claim ownership changed')
    for key in ('output', 'temporary', 'frozen_pdf'):
        absent(paths[key])
    evidence = Path(paths['evidence'])
    for name in ('result.json', 'native-closed.json', 'prepare-error.json'):
        absent(evidence / name)
    intent = evidence / DISPATCH_NAME
    if dispatch is None:
        absent(intent)
    else:
        require(dispatch['path'] == str(intent), 'wrong dispatch marker')
        checked(dispatch)
    require(value['stage_log']['path'] == str(evidence / 'stages.jsonl'), 'wrong stage log')
    checked(value['stage_log'])
    lines = Path(value['stage_log']['path']).read_text().splitlines()
    require([json.loads(line) for line in lines] == value['events'], 'preparation events differ from log')
    return worker


def session_binding(session):
    """Validate the object that will actually be used, not only its manifest."""
    value = session._prepared_record
    require(session.run_id == value['run_id'] and session.worker == value['worker']
            and session.result == value['result'] and session.events == value['events']
            and session.claimed is True, 'adopted session state changed')
    require(all(str(getattr(session, key)) == path for key, path in value['paths'].items()),
            'adopted session paths changed')
    require(session.source_identity == tuple(value['source']['identity'][k]
            for k in ('device', 'inode', 'bytes', 'mtime_ns')), 'adopted source identity changed')


def restore(cls, path, digest, service_file, runner, worker_id=None, worker_registry=None):
    reference, value = read_manifest(path, digest)
    worker = validate(reference, value, service_file, worker_id=worker_id, worker_registry=worker_registry)
    session = object.__new__(cls)
    for key, path in value['paths'].items():
        setattr(session, key, Path(path))
    session.runner = runner
    session.run_id = value['run_id']
    session.worker = worker
    session.claimed = True
    session.events = list(value['events'])
    session.result = dict(value['result'])
    session.source_identity = tuple(value['source']['identity'][k] for k in ('device', 'inode', 'bytes', 'mtime_ns'))
    session._prepared_manifest = reference
    session._prepared_record = value
    session._prepared_dispatch = None
    return session


def begin(session, service_file):
    """No native call is possible until this exclusive intent is durable."""
    session_binding(session)
    validate(session._prepared_manifest, session._prepared_record, service_file)
    path = session.evidence / DISPATCH_NAME
    exclusive_json(path, dict(schema=SCHEMA, run_id=session.run_id,
                              manifest=session._prepared_manifest, at=time.time(), pid=os.getpid(),
                              state='DISPATCH_INTENT', replay_permitted=False))
    session._prepared_dispatch = file_record(path)
    # Recheck after winning the race. Any failure leaves the dispatch intent as
    # an unresolved original attempt instead of allowing another process to retry.
    validate(session._prepared_manifest, session._prepared_record, service_file,
             dispatch=session._prepared_dispatch, content=True)


def before_native(session, service_file):
    require(session._prepared_dispatch is not None, 'durable dispatch intent required')
    session_binding(session)
    validate(session._prepared_manifest, session._prepared_record, service_file,
             dispatch=session._prepared_dispatch)


def release_claim(session):
    checked(session._prepared_record['claim'])
    session.claim.unlink()
