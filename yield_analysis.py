from pathlib import Path
import csv
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from copy import copy
from math import isfinite
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

MIN_EDGE_FRAMES = 20
SUMMARY_ROW = 87
SLOPES = ('0Deg', '-10Deg', '-20Deg')
RED = {'FF0000'}
TOE_OFF = {'FFFF00', 'FFC000', 'FFA500', 'FF9900'}


def color(cell):
    c = cell.fill.fgColor
    return c.rgb[-6:].upper() if cell.fill.patternType == 'solid' and c.type == 'rgb' else None


def numeric(v):
    return type(v) in (int, float) and isfinite(v)


def event(sheet, row, cols, colors):
    return all(color(sheet.cell(row, c)) in colors for c in cols)


def segments(sheet, cols):
    last = max((r for r in range(2, sheet.max_row + 1) if sheet.cell(r, 1).value is not None or any(sheet.cell(r, c).value is not None for c in cols)), default=1)
    td = [r for r in range(2, last + 1) if event(sheet, r, cols, RED)]
    if not td:
        return [(2, last + 1, 'No touchdown', None)] if last >= 2 else []
    result = []
    if td[0] > 2:
        result.append((2, td[0], 'Initial incomplete step', None))
    for i, (start, end) in enumerate(zip(td, td[1:])):
        reasons = []
        if i == 0 and td[0] - 2 < MIN_EDGE_FRAMES:
            reasons.append('Initial fragment shorter than 20 frames')
        if i == len(td) - 2 and last - td[-1] + 1 < MIN_EDGE_FRAMES:
            reasons.append('Final fragment shorter than 20 frames')
        frames = [sheet.cell(r, 1).value for r in range(start, end)]
        # Include the next touchdown only in the continuity check, so a
        # missing frame immediately before it cannot escape detection.
        boundary_frames = frames + [sheet.cell(end, 1).value]
        if not all(numeric(v) for v in boundary_frames) or any(b-a != 1 for a,b in zip(boundary_frames, boundary_frames[1:])):
            reasons.append('Missing or nonconsecutive frames')
        if any(not numeric(sheet.cell(r,c).value) for r in range(start,end) for c in cols):
            reasons.append('Missing joint data')
        offs = [r for r in range(start+1,end) if event(sheet,r,cols,TOE_OFF)]
        if len(offs) != 1:
            reasons.append('Missing or ambiguous toe-off')
        result.append((start,end,'; '.join(reasons),offs[0] if len(offs)==1 else None))
    result.append((td[-1],last+1,'Final incomplete step',None))
    return result


def write_slope(target, trials, limb, cols):
    block = 0
    included = []
    max_data_row = 2
    next_col = 1
    separators = []
    for trial_index, trial in enumerate(trials):
        if trial_index:
            separators.append(next_col)
            next_col += 1
        target.cell(1,next_col,f"Trial {int(trial.title.rsplit('_',1)[1])}")
        valid_step = 0
        for start,end,reason,off in segments(trial,cols):
            base = next_col
            next_col += 7
            block += 1
            if not reason:
                valid_step += 1
                target.cell(2,base,f'Step {valid_step}')
                target.cell(2,base+4,'Knee')
                target.cell(2,base+5,'Ankle')
            for j,joint in enumerate(('Hip','Knee','Ankle'),1):
                target.cell(2,base+j,f'{limb} {joint}')
            for r in range(start,end):
                dest = r-start+3
                for j,c in enumerate((1,*cols)):
                    src = trial.cell(r,c)
                    cell = target.cell(dest,base+j,src.value)
                    cell.font = copy(src.font)
                    cell.fill = copy(src.fill)
                    cell.number_format = src.number_format
                    if reason:
                        font = copy(cell.font)
                        font.color = 'FF808080'
                        cell.font = font
            max_data_row = max(max_data_row,end-start+2)
            for j in range(6):
                target.column_dimensions[get_column_letter(base+j)].width = 12 if j in (1,2,3) else 9.1640625
            if reason:
                print(f'{limb} {trial.title} step {block}: {reason}')
                continue
            k,a,km,am = [get_column_letter(base+j) for j in (2,3,4,5)]
            last = off-start+2
            kr,ar = f'{k}3:{k}{last}',f'{a}3:{a}{last}'
            # INDEX gives the same first-75%-of-stance range as TAKE,
            # without requiring a dynamic-array version of Excel.
            for joint, minimum, full_range in ((k,km,kr),(a,am,ar)):
                target[f'{minimum}3'] = (
                    f'=MIN({joint}3:INDEX({full_range},MAX(1,INT(ROWS({full_range})*0.75))))'
                )
            included.append((len(included)+1,k,a,km,am,kr,ar))
    for col in separators:
        target.column_dimensions[get_column_letter(col)].width = 9.1640625
        for row in range(1,max_data_row+1):
            target.cell(row,col).fill = PatternFill('solid',fgColor='FF000000')
    # Only move the table if its footprint overlaps data in A:I.
    table_end = SUMMARY_ROW + max(16,len(included)+5)
    overlap = any(target.cell(r,c).value is not None for r in range(SUMMARY_ROW,table_end+1) for c in range(1,10))
    top = max_data_row+3 if overlap else SUMMARY_ROW
    for c,label in ((2,'Touchdown'),(4,'Min value (75%)'),(6,'Cell location'),(8,'Yield (TD- min)')):
        target.cell(top,c,label)
        if c in (2,6):
            target.merge_cells(start_row=top,start_column=c,end_row=top,end_column=c+1)
    for c in range(2,10):
        target.cell(top+1,c,'Knee' if c%2==0 else 'Ankle')
    for r,(n,k,a,km,am,kr,ar) in enumerate(included,top+2):
        for c,v in enumerate((f'Step {n}',f'={k}3',f'={a}3',f'={km}3',f'={am}3',f'=MATCH({km}3,{kr},0)',f'=MATCH({am}3,{ar},0)',f'=B{r}-D{r}',f'=C{r}-E{r}'),1):
            target.cell(r,c,v)
    last = top+1+len(included)
    median = max(top+15,last+3)
    for r,label,fn in ((median,'Median','MEDIAN'),(median+1,'Average','AVERAGE')):
        target.cell(r,1,label)
        if included:
            for c in range(2,10):
                letter = get_column_letter(c)
                target.cell(r,c,f'={fn}({letter}{top+2}:{letter}{last})')
    print(f'{limb} {target.title}: {len(included)} included / {block} blocks; summary row {top}')


def csv_rows(path):
    with path.open(encoding='utf-8-sig', newline='') as f:
        return list(csv.reader(f))


def rate_before(rows, index):
    for row in reversed(rows[:index]):
        if row and row[0].strip():
            try:
                rate = Decimal(row[0].strip())
                if rate.is_finite() and rate > 0:
                    return rate
            except InvalidOperation:
                pass
    raise ValueError('Sampling frequency not found')


def read_trial(events, filtered, sheet, velocity=False):
    rows = csv_rows(filtered)
    h = next(i for i,r in enumerate(rows) if r and r[0].strip().casefold() == 'frame')
    rate = rate_before(rows,h)
    names = ['Left Hip','Left Knee','Left Ankle','Right Hip','Right Knee','Right Ankle']
    cols = []
    for name in names:
        key = name.replace(' ','').casefold()+'angle'
        matches = [i for i,v in enumerate(rows[h-1]) if v.strip().casefold().split(':')[-1] == key]
        # Vicon lists angle first, followed by velocity and acceleration.
        if len(matches) < (2 if velocity else 1):
            raise ValueError(f'Missing {"velocity" if velocity else "angle"} column: {name}')
        cols.append(matches[1 if velocity else 0])
    sheet.append(['Frame',*names])
    frame_rows = {}
    for r in rows[h+1:]:
        if not r or not r[0].strip():
            continue
        try:
            frame = int(r[0])
        except ValueError:
            if r[0].strip().casefold() in ("trajectories", "devices", "model outputs", "segments", "joints"):
                break
            raise ValueError(f'Unexpected frame value: {r[0]}')
        if frame in frame_rows:
            raise ValueError(f'Duplicate frame {frame}')
        vals = []
        for c in cols:
            try:
                v = float(r[c])
                vals.append(v if isfinite(v) else None)
            except (ValueError, IndexError):
                vals.append(None)
        sheet.append([frame,*vals])
        frame_rows[frame] = sheet.max_row
    if not frame_rows:
        raise ValueError('No kinematic frames')
    rows = csv_rows(events)
    h = next(i for i,r in enumerate(rows) if len(r)>3 and r[1].strip().casefold()=='context' and r[3].strip().casefold()=='time (s)')
    if rate_before(rows,h) != rate:
        raise ValueError('Events and filtered sampling frequencies differ')
    seen = {}
    first_frame, last_frame = min(frame_rows), max(frame_rows)
    recognized_events = 0
    for r in rows[h+1:]:
        if len(r)<4 or not r[2].strip():
            continue
        limb,kind = r[1].strip().casefold(),r[2].strip().casefold()
        if limb not in ('left','right') or kind not in ('foot strike','foot off'):
            continue
        frame = int((Decimal(r[3].strip())*rate).to_integral_value(rounding=ROUND_HALF_UP))+1
        recognized_events += 1
        if frame not in frame_rows:
            if frame < first_frame or frame > last_frame:
                print(f'Warning {sheet.title}: ignoring {limb} {kind} frame {frame} outside filtered range {first_frame}-{last_frame}')
            else:
                print(f'Warning {sheet.title}: {limb} {kind} frame {frame} missing inside filtered range; affected step will be excluded by frame continuity checks')
            continue
        key = (limb,frame)
        if key in seen:
            raise ValueError(f'Duplicate or conflicting event: {key}')
        seen[key] = kind
        fill = PatternFill('solid',fgColor='FFFF0000' if kind=='foot strike' else 'FFFFFF00')
        for c in ((2,3,4) if limb=='left' else (5,6,7)):
            sheet.cell(frame_rows[frame],c).fill = fill
    if not recognized_events:
        raise ValueError('No foot strike/off events found')
    if not seen:
        print(f'Warning {sheet.title}: no events overlap filtered data; no valid steps expected')
    print(f'{sheet.title}: {len(frame_rows)} frames, {len(seen)} events')


def convert_csv(folder, velocity=False):
    groups = {}
    patterns = [
        re.compile(r'^([^_]+)_([^_]+)_(.+?)[_ ]+(-?\d+)deg[_ ]+([a-z]+)[_ ]+(\d+)\.?[_ ]+(events|filtered)$', re.I),
        re.compile(r'^([^_]+)_([^_]+)_(.+?)[_ ]+([a-z]+)[_ ]+(-?\d+)deg[_ ]+(\d+)\.?[_ ]+(events|filtered)$', re.I),
    ]
    for p in sorted(folder.iterdir()):
        if not p.is_file() or p.suffix.casefold()!='.csv':
            continue
        m = patterns[0].fullmatch(p.stem)
        reversed_order = False
        if not m:
            m = patterns[1].fullmatch(p.stem)
            reversed_order = bool(m)
        if not m:
            print(f'Unrecognized CSV name: {p.name}')
            continue
        animal,time,date,slope,terrain,trial,kind = m.groups()
        if reversed_order:
            slope,terrain = terrain,slope
        group = groups.setdefault((animal.casefold(),time.casefold(),terrain.casefold()),[f'{animal.upper()}_{time}_{terrain.capitalize()}',{}])
        key = (int(slope),int(trial))
        pair = group[1].setdefault(key,{})
        if kind.casefold() in pair or (pair and pair.get('date')!=date.casefold()):
            pair['conflict'] = True
        pair['date'] = date.casefold()
        pair[kind.casefold()] = p
    outputs = []
    for name,pairs in groups.values():
        output = folder / (name+('_Velocity' if velocity else '')+'.xlsx')
        try:
            existing = next((p for p in folder.glob('*.xlsx') if p.name.casefold()==output.name.casefold()),None)
            if existing:
                print(f'Skipping existing intermediate: {existing.name}; delete it and its outputs to rebuild from CSV')
                outputs.append(existing)
                continue
            book = Workbook()
            book.remove(book.active)
            for (slope,trial),pair in sorted(pairs.items(),key=lambda item:(-item[0][0],item[0][1])):
                if pair.get('conflict') or not {'events','filtered'} <= pair.keys():
                    raise ValueError(f'Missing or conflicting CSV pair for {slope}deg trial {trial}')
                if f'{slope}Deg' not in SLOPES:
                    raise ValueError(f'Unsupported slope {slope}')
                read_trial(pair['events'],pair['filtered'],book.create_sheet(f'{slope}Deg_{trial:02d}'), velocity=velocity)
            book.save(output)
            outputs.append(output)
            print(f'Saved {output.name}')
        except Exception as exc:
            print(f'Could not convert {name}: {exc}')
    return outputs


def process_file(source):
    raw = load_workbook(source)
    trials_by_slope = {slope: [s for s in raw if s.title.split('_')[0].casefold() == slope.casefold()] for slope in SLOPES}
    missing = [slope for slope, trials in trials_by_slope.items() if not trials]
    if len(missing) == len(SLOPES):
        raw.close()
        raise ValueError("No matching trial worksheets")
    if missing:
        print(f"No trials supplied for: {', '.join(missing)}")
    for limb,cols in (('Left',(2,3,4)),('Right',(5,6,7))):
        output = source.with_name(f'{source.stem}_{limb}Steps.xlsx')
        if output.exists():
            print(f'Skipping existing output: {output.name}')
            continue
        book = Workbook()
        book.remove(book.active)
        for slope in SLOPES:
            trials = trials_by_slope[slope]
            write_slope(book.create_sheet(slope),trials,limb,cols)
        book.save(output)
        print(f'Saved {output}')
    raw.close()


def select_folder():
    import sys
    import subprocess
    import shlex

    initial = Path(__file__).resolve().parent
    try:
        if sys.platform == 'darwin':
            result = subprocess.run([
                'osascript', '-e',
                'POSIX path of (choose folder with prompt "Select folder containing yield analysis files")'
            ], capture_output=True, text=True)
            if result.returncode == 0:
                selected = result.stdout.rstrip('\r\n')
                return Path(selected) if selected else None
            if '(-128)' in result.stderr:
                return None
            raise RuntimeError(result.stderr.strip())
        else:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk()
            try:
                root.withdraw()
                root.attributes('-topmost', True)
                root.update()
                selected = filedialog.askdirectory(
                    parent=root, title='Select folder containing yield analysis files',
                    initialdir=str(initial), mustexist=True)
                return Path(selected) if selected else None
            finally:
                root.destroy()
    except Exception as exc:
        print(f'Folder picker unavailable: {exc}')
        print('Paste or drag the folder path into this console. Press Enter to cancel.')
        while True:
            try:
                value = input('Folder: ').strip()
            except (EOFError, KeyboardInterrupt):
                return None
            if not value:
                return None
            candidates = [value, value.strip('"').strip("'")]
            if sys.platform != 'win32':
                try:
                    parts = shlex.split(value)
                    if len(parts) == 1:
                        candidates.append(parts[0])
                except ValueError:
                    pass
            for candidate in candidates:
                path = Path(candidate).expanduser()
                if path.is_dir():
                    return path.resolve()
            print('Folder not found. Try again.')


def export_event_formulas(folder):
    """Create Excel copies of event CSVs without changing the source files."""
    for source in sorted(folder.iterdir()):
        if not source.is_file() or source.suffix.casefold() != '.csv' or not re.search(r'[_ ]events$', source.stem, re.I):
            continue
        try:
            rows = csv_rows(source)
            h = next(i for i,r in enumerate(rows) if len(r)>3 and r[1].strip().casefold()=='context' and r[3].strip().casefold()=='time (s)')
            rate = rate_before(rows,h)
            animal = source.stem.split('_',1)[0].upper()
            destination = folder / f'{animal}Filtered with formulas' / source.with_suffix('.xlsx').name
            if destination.exists():
                print(f'Skipping existing event workbook: {destination.name}')
                continue
            # Use column I as in the original examples, unless occupied by unrelated data.
            event_rows = [i for i,r in enumerate(rows) if i>h and len(r)>3 and r[1].strip().casefold() in ('left','right') and r[2].strip().casefold() in ('foot strike','foot off')]
            if not event_rows:
                raise ValueError('No touchdown or toe-off events')
            def compatible(i,r):
                if len(r)<9 or not r[8].strip():
                    return True
                if i==h:
                    return r[8].strip().casefold() in ('frame','frame number')
                if i not in event_rows:
                    return False
                try:
                    return Decimal(r[8]) == (Decimal(r[3])*rate).to_integral_value(rounding=ROUND_HALF_UP)+1
                except InvalidOperation:
                    return False
            col = 9 if all(compatible(i,r) for i,r in enumerate(rows)) else max(9,max(map(len,rows))+1)
            book = Workbook()
            sheet = book.active
            sheet.title = 'Events'
            for i,r in enumerate(rows):
                for j,value in enumerate(r,1):
                    if not value:
                        continue
                    cell = sheet.cell(i+1,j)
                    if (i in event_rows and j==4) or (i<h and j==1 and value.strip()==str(rate)):
                        cell.value = float(value)
                    else:
                        cell.value = value
                        cell.data_type = 's'
            sheet.cell(h+1,col,'Frame')
            for i in event_rows:
                sheet.cell(i+1,col,f'=(D{i+1}*{rate})+1').number_format = '0.########'
            sheet.column_dimensions['A'].width = 18
            sheet.column_dimensions['B'].width = 12
            sheet.column_dimensions['C'].width = 18
            sheet.column_dimensions['D'].width = 14
            sheet.column_dimensions['E'].width = 58
            sheet.column_dimensions[get_column_letter(col)].width = 16
            destination.parent.mkdir(exist_ok=True)
            book.save(destination)
            book.close()
            print(f'Saved event formulas: {destination}')
        except Exception as exc:
            print(f'Could not export event formulas for {source.name}: {exc}')


def main():
    try:
        folder = select_folder()
    except (ImportError, RuntimeError) as exc:
        print(f"Folder picker unavailable: {exc}")
        return
    if folder is None:
        print("No folder selected. Nothing processed.")
        return
    print(f"Processing folder: {folder}")
    export_event_formulas(folder)
    converted = convert_csv(folder) + convert_csv(folder, velocity=True)
    sources = sorted(set(converted) | {p for p in folder.glob('*.xlsx')
                     if p.stem.lower().endswith(('_og', '_og_velocity')) and not p.name.startswith('~$')})
    if not sources:
        print('No raw Excel files ending in _Og.xlsx found.')
    for source in sources:
        print(f'\nChecking {source.name}')
        try:
            process_file(source)
        except Exception as exc:
            print(f'Could not process {source.name}: {exc}')


if __name__ == '__main__':
    main()
