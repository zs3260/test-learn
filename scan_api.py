import re

with open('baidu.js', encoding='utf-8', errors='ignore') as f:
    s = f.read()

patterns = ['getRouteNum', 'getRoutes', 'TransitRoutePlan', 'getLineNum',
            'getPath', 'getStepNum', 'getStep', 'getLine', 'getDuration',
            'getDistance', 'getPlan', 'getNumPlans', 'getDescription']

for p in patterns:
    idxs = [m.start() for m in re.finditer(re.escape(p), s)]
    print('==== %s : %d occurrences ====' % (p, len(idxs)))
    for i in idxs[:3]:
        print('  ...' + repr(s[max(0, i-70):i+70]) + '...')
    print()