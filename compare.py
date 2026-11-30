"""Compare page-space character coordinates after per-page text alignment."""
import argparse
import difflib
import json
from pathlib import Path

def compare(reference, candidate):
    for item in (reference,candidate):
        if item['glyphFields'][:3] != ['codepoint','x','y']:
            raise ValueError('Expected page-space codepoint, x and y fields.')
    left=reference['pages']
    right=candidate['pages']
    rows=[]
    for i in range(max(len(left),len(right))):
        a=left[i]['glyphs'] if i<len(left) else []
        b=right[i]['glyphs'] if i<len(right) else []
        ac=[g[0] for g in a]
        bc=[g[0] for g in b]
        match=difflib.SequenceMatcher(None,ac,bc,autojunk=False)
        matched=0
        near=0
        for start,end,size in match.get_matching_blocks():
            matched+=size
            for j in range(size):
                u,v=a[start+j],b[end+j]
                near+=abs(u[1]-v[1])<=1 and abs(u[2]-v[2])<=1
        rows.append(dict(page=i+1,reference=len(a),candidate=len(b),aligned=matched,withinOnePoint=near,
                         sameSequence=ac==bc))
    return rows

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('reference',type=Path)
    parser.add_argument('candidate',type=Path)
    args=parser.parse_args()
    print(json.dumps(compare(json.loads(args.reference.read_bytes()),json.loads(args.candidate.read_bytes())),indent=2))
