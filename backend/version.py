VERSION = '2.1.36'
LABEL = VERSION + '-beta'
UPDATE_MANIFEST = 'https://docs.google.com/document/d/1wFuTqYSiIPhss0QE8tI5tYY1emX3Oluv7t0CJPxVB_8/edit'
USAGE_LOG_URL = ''
USAGE_LOG_KEY = ''

def _private():
    global USAGE_LOG_URL, USAGE_LOG_KEY
    import json
    import os
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'assets', 'private.json')
    try:
        with open(path, encoding='utf-8') as fh:
            d = json.load(fh)
        USAGE_LOG_URL, USAGE_LOG_KEY = (d['usage_log_url'], d['usage_log_key'])
    except (OSError, ValueError, KeyError):
        pass
if not USAGE_LOG_URL:
    _private()

def parse(version):
    import re
    nums = re.findall('\\d+', (version or '').split('-')[0])
    return tuple((int(n) for n in nums)) or (0,)
