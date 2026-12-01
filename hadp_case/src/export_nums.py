"""Export slide figures from the recalculated model (sheet Slide_Numbers + Reallocation swaps) for build_deck.js."""
import sys, json, openpyxl
xlsx, outdir = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
nums = {r[0]: r[2] for r in wb['Slide_Numbers'].iter_rows(min_row=4, values_only=True) if r[0]}
labels = ['Hi-tech → low-cost polyhouses', 'Heifer units → milk SHG/FPOs', 'Commercial sheep farms → CFCs']
swaps = [dict(label=labels[i], fr=r[1], to=r[2], fr_roi=r[5], fr_pd=r[6], to_roi=r[7], to_pd=r[8])
         for i, r in enumerate(wb['Reallocation'].iter_rows(min_row=6, max_row=8, values_only=True))]
json.dump(nums, open(f'{outdir}/nums.json', 'w'), indent=1)
json.dump(swaps, open(f'{outdir}/swaps.json', 'w'), indent=1, ensure_ascii=False)
print(len(nums), 'numbers,', len(swaps), 'swaps')
