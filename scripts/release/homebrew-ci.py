"""Explicit Homebrew PR/main routes and fail-closed candidate aggregation."""
import argparse
import json
import os
from pathlib import Path
import re


def matrix(event, ref):
    targets = [{'runner': 'macos-15-intel', 'target': 'darwin_x86_64'},
               {'runner': 'ubuntu-24.04', 'target': 'linux_x86_64'}]
    if event == 'push' and ref == 'refs/heads/main':
        targets.insert(0, {'runner': 'macos-15', 'target': 'darwin_arm64'})
    elif event != 'pull_request' or not re.fullmatch(r'refs/pull/[1-9]\d*/merge', ref):
        raise ValueError('only PR merge refs or main pushes have a Homebrew route')
    return {'include': targets}


def check(event, ref, planned, needs):
    if planned != matrix(event, ref):
        raise ValueError('missing, duplicate, unknown or incorrectly routed Homebrew target')
    if set(needs) != {'plan', 'candidate'} or any(
            needs[name].get('result') != 'success' for name in ('plan', 'candidate')):
        raise ValueError('Homebrew planner and every candidate must succeed')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('command', choices=('plan', 'gate'))
    args = parser.parse_args()
    event, ref = os.environ['GITHUB_EVENT_NAME'], os.environ['GITHUB_REF']
    if args.command == 'plan':
        data = json.dumps(matrix(event, ref), separators=(',', ':'))
        with Path(os.environ['GITHUB_OUTPUT']).open('a', encoding='utf-8', newline='\n') as output:
            output.write(f'matrix={data}\n')
    else:
        check(event, ref, json.loads(os.environ['HOMEBREW_MATRIX']), json.loads(os.environ['GATE_NEEDS']))
        print('Exact Homebrew route completed; no failed or skipped candidate accepted.')


if __name__ == '__main__':
    main()
