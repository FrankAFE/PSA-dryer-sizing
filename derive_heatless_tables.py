"""
Derive O2:R27 breakpoints from Heatless_Debug_LookupKeys.csv (C# lookup keys + Excel model).
So C# keys and Excel sizes: key(S) = max(LookupKey_CSharp where Excel model size = S).
Output: C# table arrays. Run after HeatlessCompare has written the debug CSV.
"""
from pathlib import Path

DEBUG_CSV = Path(__file__).parent / "DryerSizingApp" / "data" / "Heatless_Debug_LookupKeys.csv"

def parse_size(model):
    if not model or model == "N/A" or not model.strip():
        return None
    s = model.strip()
    if "C-HDD-N-" in s:
        try:
            return int(s.split("-")[-1])
        except ValueError:
            return None
    if s.startswith("HDD-"):
        try:
            return int(s.split("-")[-1])
        except ValueError:
            return None
    return None

if not DEBUG_CSV.exists():
    print("Run HeatlessCompare first to create", DEBUG_CSV)
    exit(1)

lines = DEBUG_CSV.read_text(encoding="utf-8").strip().split("\n")
header = lines[0].split(",")
idx_input = 0
idx_path = header.index("Path") if "Path" in header else 1
idx_key = header.index("LookupKey_CSharp") if "LookupKey_CSharp" in header else 2
idx_excel = header.index("Model_Excel") if "Model_Excel" in header else 3

max_key_chddn = {}
max_key_hdd = {}

for line in lines[1:]:
    parts = line.split(",")
    if len(parts) <= max(idx_path, idx_key, idx_excel):
        continue
    path = parts[idx_path].strip()
    try:
        lookup_key = float(parts[idx_key].strip())
    except ValueError:
        continue
    model_ex = parts[idx_excel].strip().strip('"')
    size = parse_size(model_ex)
    if size is None:
        continue
    if path == "C-HDD-N":
        max_key_chddn[size] = max(max_key_chddn.get(size, 0), lookup_key)
    else:
        max_key_hdd[size] = max(max_key_hdd.get(size, 0), lookup_key)

def to_table(key_dict):
    result = [(key_dict[s], s) for s in sorted(key_dict.keys())]
    result.sort(key=lambda x: x[0])
    return result

chddn_table = to_table(max_key_chddn)
hdd_table = to_table(max_key_hdd)

# Merge with original breakpoints for sizes not in data (C-HDD-N: 2,4,7,10,15; HDD: 2,4,7,10,15,20)
orig_chddn = [(0, 2), (8.5, 4), (17, 7), (25.5, 10), (34, 15)]
orig_hdd = [(0, 2), (8.2, 4), (15.5, 7), (25.4, 10), (35.1, 15), (56.3, 20)]
def merge(orig, derived):
    seen = {s for (_, s) in derived}
    added = [(k, s) for k, s in orig if s not in seen]
    return sorted(added + derived, key=lambda x: x[0])

chddn_merged = merge(orig_chddn, chddn_table)

# HDD: fix duplicate keys (keep larger size for max key, give smaller size a lower key)
hdd_table.sort(key=lambda x: x[0])
i = 0
while i < len(hdd_table) - 1:
    if hdd_table[i][0] == hdd_table[i + 1][0]:
        # duplicate key: keep i+1 (larger size), set i to slightly lower
        k, s = hdd_table[i]
        prev_k = hdd_table[i - 1][0] if i > 0 else 0
        hdd_table[i] = (prev_k + (k - prev_k) * 0.999, s)
        hdd_table.sort(key=lambda x: x[0])
        continue
    i += 1
# add tail for 667+ if missing
hdds = {s for (_, s) in hdd_table}
for s, k in [(667, 2400), (778, 2800), (889, 3200), (1028, 3800), (1167, 4200)]:
    if s not in hdds:
        hdd_table.append((k, s))
hdd_table.sort(key=lambda x: x[0])
hdd_merged = merge(orig_hdd, hdd_table)

def fmt_csharp(name, table):
    entries = ", ".join(f"({k:.4f}, {s})" for k, s in table)
    return f"private static readonly (double Key, int Size)[] {name} = [\n        " + entries + "\n    ];"

print("// Paste into HeatlessEngine.cs")
print()
print("    /// <summary>C-HDD-N O2:R27 (flow <= 160). Derived from C# keys + Excel model.</summary>")
print(fmt_csharp("O2R27_CHDDN", chddn_merged))
print()
print("    /// <summary>HDD O2:R27 (flow > 160). Derived from C# keys + Excel model.</summary>")
print(fmt_csharp("O2R27_HDD", hdd_merged))
