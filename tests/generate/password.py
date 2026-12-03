"""Makes tests/files/round1/50_password_protected.xlsx (password: secret) from 01_plain.xlsx.
Run after round1.py.  Needs: pip install msoffcrypto-tool"""
import os
from msoffcrypto.format.ooxml import OOXMLFile

DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'files', 'round1')
with open(os.path.join(DIR, '01_plain.xlsx'), 'rb') as src, open(os.path.join(DIR, '50_password_protected.xlsx'), 'wb') as out:
    OOXMLFile(src).encrypt('secret', out)
print('50_password_protected.xlsx written')
