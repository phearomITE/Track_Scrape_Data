import os
from pathlib import Path
import subprocess
import tempfile
import unittest

ENTRYPOINT = Path(__file__).resolve().parents[1] / 'warehouse/docker-entrypoint.sh'


class WarehouseEntrypointTests(unittest.TestCase):
    def invoke(self, args, exit_code=0):
        with tempfile.TemporaryDirectory() as directory:
            python = Path(directory) / 'python'
            python.write_text('#!/bin/sh\nprintf "%s\\n" "$@"\nexit '+str(exit_code)+'\n')
            python.chmod(0o755)
            environment = dict(os.environ, PATH=directory+os.pathsep+os.environ['PATH'])
            return subprocess.run(['sh',str(ENTRYPOINT),*args],env=environment,text=True,capture_output=True)

    def test_full_flag_runs_etl_instead_of_executing_flag(self):
        result = self.invoke(['--full'])
        self.assertEqual(result.returncode,0,result.stderr)
        self.assertEqual(result.stdout.splitlines(),['-m','warehouse.etl.run','--full'])

    def test_explicit_status_and_verification_commands_pass_through(self):
        for command in ('status','verify-excel'):
            args=['python','-m','warehouse.operations',command]
            result=self.invoke(args)
            self.assertEqual(result.returncode,0,result.stderr)
            self.assertEqual(result.stdout.splitlines(),args[1:])

    def test_empty_arguments_run_default_etl(self):
        result=self.invoke([])
        self.assertEqual(result.returncode,0,result.stderr)
        self.assertEqual(result.stdout.splitlines(),['-m','warehouse.etl.run'])

    def test_explicit_full_python_command_runs_once(self):
        args=['python','-m','warehouse.etl.run','--full']
        result=self.invoke(args)
        self.assertEqual(result.returncode,0,result.stderr)
        self.assertEqual(result.stdout.splitlines(),args[1:])

    def test_etl_failure_propagates_exit_code(self):
        self.assertEqual(self.invoke(['--full'],exit_code=17).returncode,17)
