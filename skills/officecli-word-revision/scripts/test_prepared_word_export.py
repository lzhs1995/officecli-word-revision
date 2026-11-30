"""Prepared Word exports use the same staged bytes across process boundaries."""
import contextlib
import io
import json
import multiprocessing
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

import word_pdf_service as service
from word_runtime import word_lock


def adopt_in_process(root, manifest, barrier, returns):
    events = []
    def runner(argv, **kwargs):
        name = Path(argv[0]).name
        if name == 'osascript':
            stage = Path(argv[1]).stem.upper()
            events.append(stage)
            if stage == 'EXPORT':
                session.temporary.write_bytes(b'%PDF-test')
            out = 'READY'
        elif name == 'pgrep':
            out = '9001'
        elif name == 'ps':
            out = str(os.getuid()) + ' Tue fixture Microsoft Word'
        else:
            raise AssertionError(argv)
        return subprocess.CompletedProcess(argv, 0, out, '')

    with patch.object(Path, 'home', return_value=root):
        try:
            # Both contenders have adopted the manifest before dispatch begins.
            session = service.ExportSession.from_prepared(manifest['path'],
                        manifest_sha256=manifest['sha256'], runner=runner)
            owned = session.owned.stat()
            barrier.wait(timeout=30)
            result = session.export(native_only=True)
            try:
                session.export(native_only=True)
            except (OSError, RuntimeError, ValueError):
                replay_rejected = True
            else:
                replay_rejected = False
            returns.put(dict(code=result['code'], run_id=session.run_id, pid=os.getpid(),
                             inode=owned.st_ino, events=events, replay_rejected=replay_rejected))
        except (OSError, ValueError, RuntimeError) as error:
            returns.put(dict(rejected=str(error), pid=os.getpid(), events=events))


@unittest.skipUnless(os.name == 'posix', 'Uses the POSIX worker and a simulated AppleScript runner')
class PreparedExportTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.enterContext(patch.object(Path, 'home', return_value=self.root))
        self.source = self.root / 'manuscript.docx'
        self.output = self.root / 'submission.pdf'
        self.source.write_bytes(b'fixed synthetic document bytes')

    def prepared_cli(self):
        argv = [sys.executable, '-B', str(Path(service.__file__).resolve()),
                str(self.source), str(self.output), '--prepare-only']
        p = subprocess.run(argv, env=dict(os.environ, HOME=str(self.root)),
                           capture_output=True, text=True, timeout=30)
        self.assertEqual(p.returncode, 0, p.stdout + p.stderr)
        result = json.loads(p.stdout)
        self.assertEqual(result['code'], 'PREPARED')
        self.assertEqual(result['native_calls'], 0)
        return result['manifest']

    def test_cli_prepares_under_contended_os_lock_and_two_adopters_dispatch_once(self):
        with word_lock('unrelated-operation', timeout=1):
            manifest = self.prepared_cli()
        data = json.loads(Path(manifest['path']).read_text())
        self.assertFalse(self.output.exists())
        owned = Path(data['paths']['owned'])
        self.assertEqual(owned.read_bytes(), self.source.read_bytes())
        inode = owned.stat().st_ino
        self.assertEqual([event['stage'] for event in data['events']], ['STAGING'])
        ctx = multiprocessing.get_context('spawn')
        barrier, results = ctx.Barrier(2), ctx.Queue()
        processes = [ctx.Process(target=adopt_in_process, args=(self.root, manifest, barrier, results))
                     for _ in range(2)]
        try:
            for proc in processes:
                proc.start()
            replies = [results.get(timeout=45) for _ in processes]
            for proc in processes:
                proc.join(timeout=5)
                self.assertEqual(proc.exitcode, 0)
        finally:
            for proc in processes:
                if proc.pid and proc.is_alive():
                    proc.terminate()
                    proc.join(timeout=5)
            results.close()
            results.join_thread()
        self.assertEqual(len({reply['pid'] for reply in replies}), 2)
        winners = [r for r in replies if r.get('code') == 'NATIVE_CLOSED_AWAITING_QA']
        losers = [r for r in replies if 'rejected' in r]
        self.assertEqual((len(winners), len(losers)), (1, 1), replies)
        self.assertEqual(losers[0]['events'], [])
        self.assertEqual(winners[0]['events'].count('EXPORT'), 1)
        self.assertTrue(winners[0]['replay_rejected'])
        self.assertEqual((winners[0]['run_id'], winners[0]['inode']), (data['run_id'], inode))
        evidence = Path(data['paths']['evidence'])
        self.assertEqual(json.loads((evidence / 'prepared-dispatch.json').read_text())['pid'], winners[0]['pid'])
        self.assertEqual(json.loads((evidence / 'native-closed.json').read_text())['run_id'], data['run_id'])
        with self.assertRaises((OSError, RuntimeError, ValueError)):
            service.export_prepared(manifest['path'], manifest_sha256=manifest['sha256'],
                                    runner=lambda *args, **kwargs: self.fail('replayed'), native_only=True)

    def test_content_change_with_preserved_size_and_mtime(self):
        for obj in ('source', 'owned', 'claim'):
            with self.subTest(obj=obj):
                output = self.root / (obj + '.pdf')
                manifest = service.prepare_pdf(self.source, output)['manifest']
                data = json.loads(Path(manifest['path']).read_text())
                target = Path(data['paths'][obj])
                original = target.read_bytes()
                before = target.stat()
                target.write_bytes(bytes([original[0] ^ 1]) + original[1:])
                os.utime(target, ns=(before.st_atime_ns, before.st_mtime_ns))
                with self.assertRaises((OSError, ValueError, RuntimeError)):
                    service.export_prepared(manifest['path'], manifest_sha256=manifest['sha256'],
                                            runner=lambda *a, **k: self.fail('native called'), native_only=True)
                self.assertFalse(output.exists())
                if obj == 'source':
                    target.write_bytes(original)

    def test_session_binding_changes_rejected(self):
        for key in ('owned', 'output', 'worker', 'run_id', 'result'):
            with self.subTest(key=key):
                manifest = service.prepare_pdf(self.source, self.root / (key + '.pdf'))['manifest']
                session = service.ExportSession.from_prepared(manifest['path'], manifest_sha256=manifest['sha256'],
                              runner=lambda *args, **kwargs: self.fail('modified session entered native'))
                if key == 'worker':
                    session.worker = dict(session.worker, worker_id='wrong-worker')
                elif key == 'result':
                    session.result['input_sha256'] = '0' * 64
                elif key == 'run_id':
                    session.run_id = 'a' * 32
                else:
                    setattr(session, key, self.root / 'other')
                with self.assertRaises((OSError, RuntimeError, ValueError)):
                    session.export(native_only=True)
                self.assertFalse((self.root / 'other').exists())

    def test_legacy_cli_preserves_existing_output(self):
        self.output.write_bytes(b'%PDF-original')
        buf = io.StringIO()
        with patch.object(sys, 'argv', ['word_pdf_service', str(self.source), str(self.output)]), \
                contextlib.redirect_stdout(buf):
            self.assertEqual(service.main(), 1)
        self.assertEqual(json.loads(buf.getvalue())['code'], 'OUTPUT_EXISTS')
        self.assertEqual(self.output.read_bytes(), b'%PDF-original')


if __name__ == '__main__':
    unittest.main()
