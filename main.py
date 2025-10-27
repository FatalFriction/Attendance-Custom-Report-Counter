import pandas as pd
from datetime import datetime, date, time, timedelta
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

pd.set_option('future.no_silent_downcasting', True)

# =============================
# CONFIG: Special Rules
# =============================
SPECIAL_EMPLOYEES = {'WENDY', 'ARVID'}  # Case-insensitive

# Standard Rules
RULES = {
    'morning_in': {
        'start': time(0, 0),     # 12:00 AM
        'end': time(11, 0),      # 11:00 AM
        'shift_date': False
    },
    'night_out': {
        'start': time(18, 0),    # 6:00 PM
        'end': time(2, 0),       # 2:00 AM next day
        'shift_date': True
    }
}

# Special: Clock Out up to 4:00 AM next day
SPECIAL_NIGHT_OUT_END = time(4, 0)

# Clock-in windows (strict)
MORNING_IN_WINDOW = (time(9, 0), time(11, 0))   # 9:00 AM – 11:00 AM
NIGHT_IN_WINDOW   = (time(15, 0), time(18, 0))  # 3:00 PM – 6:00 PM

# =============================
# Load & Clean Data
# =============================
def load_data(filepath):
    df = pd.read_excel(filepath, engine='xlrd', skiprows=1, names=['name', 'datetime', 'pin'])

    df['datetime'] = pd.to_datetime(df['datetime'], errors='coerce')

    bad = df[df['datetime'].isna()]
    if not bad.empty:
        print("WARNING: some datetime rows failed to parse:")
        print(bad.head().to_string(index=False))

    df = df.drop_duplicates(subset=['name', 'datetime']).sort_values(['name', 'datetime'])

    # Hapus clock-out dini hari di tanggal 1
    df = df[~(
        (df['datetime'].dt.day == 1) &
        (df['datetime'].dt.hour >= 0) &
        (df['datetime'].dt.hour < 5)
    )]

    # Buat adjusted_date
    df['adjusted_date'] = df['datetime'].apply(
        lambda x: (x - timedelta(days=1)).date() if pd.notna(x) and time(0, 0) <= x.time() < time(6, 0)
        else (x.date() if pd.notna(x) else None)
    )

    df['date'] = df['adjusted_date']
    df['time'] = df['datetime'].dt.time
    df['name_upper'] = df['name'].str.upper()

    return df

# =============================
# Apply Rule (Standard)
# =============================
def apply_rule(df, rule_name, rule):
    data = df.copy()
    start, end = rule['start'], rule['end']

    if rule.get('shift_date'):
        data.loc[data['time'] <= end, 'date'] = data['date'] - timedelta(days=1)

    mask = (data['time'] >= start) | (data['time'] <= end) if rule.get('shift_date') else \
           (data['time'] >= start) & (data['time'] <= end)

    filtered = data[mask]
    grouped = filtered.groupby(['name_upper', 'date']).size() > 0
    return grouped.rename(rule_name)

# =============================
# Special Rule: Strict In Windows
# =============================
def apply_specialуль_rule(df):
    df = df.copy()
    df['name_upper'] = df['name'].str.upper()

    logs = df.groupby(['name_upper', 'adjusted_date'])['datetime'].apply(list).reset_index()
    logs = logs.rename(columns={'adjusted_date': 'date'})
    logs['times'] = logs['datetime'].apply(lambda x: sorted(x))

    # Filter valid in times
    def get_valid_in(times):
        valid = []
        for dt in times:
            t = dt.time()
            if MORNING_IN_WINDOW[0] <= t <= MORNING_IN_WINDOW[1]:
                valid.append(dt)
            elif NIGHT_IN_WINDOW[0] <= t <= NIGHT_IN_WINDOW[1]:
                valid.append(dt)
        return valid[0] if valid else None

    logs['valid_in'] = logs['times'].apply(get_valid_in)

    # Get latest out (only if valid in exists)
    logs['latest_out'] = logs.apply(
        lambda row: row['times'][-1] if row['valid_in'] is not None and len(row['times']) > 1 else None,
        axis=1
    )

    # Adjust out date
    def adjust_out(row):
        if pd.isna(row['latest_out']):
            return None
        out_time = row['latest_out'].time()
        orig_date = row['date']
        if out_time <= SPECIAL_NIGHT_OUT_END:
            return orig_date - timedelta(days=1)
        return orig_date

    logs['out_date'] = logs.apply(adjust_out, axis=1)
    logs['special_full'] = logs['valid_in'].notna() & logs['latest_out'].notna()

    # Final special
    special = logs[logs['special_full']].copy()
    special = special.rename(columns={
        'out_date': 'shift_date',
        'valid_in': 'earliest_in',
        'latest_out': 'latest_out'
    })
    special = special[['name_upper', 'shift_date', 'earliest_in', 'latest_out']]

    return special

# =============================
# Detect Shift Finish + Type + Times
# =============================
def detect_shift_finish(df):
    df = df.copy()
    df['name_upper'] = df['name'].str.upper()

    logs = df.groupby(['name_upper', 'date'])['datetime'].apply(list).reset_index()
    logs['times'] = logs['datetime'].apply(lambda x: sorted(x))
    logs['earliest'] = logs['times'].apply(lambda x: x[0] if len(x) > 0 else None)
    logs['latest'] = logs['times'].apply(lambda x: x[-1] if len(x) > 0 else None)

    # Adjust: Out jam 00:00–04:59 = dianggap shift malam hari sebelumnya
    def get_out_date(row):
        if pd.isna(row['latest']):
            return None
        t = row['latest'].time()
        d = row['date']
        if time(0, 0) <= t <= time(4, 59):
            return d - timedelta(days=1)
        return d

    logs['out_date'] = logs.apply(get_out_date, axis=1)

    # Cari valid in (morning / night)
    def get_valid_in(times):
        for dt in times:
            t = dt.time()
            if MORNING_IN_WINDOW[0] <= t <= MORNING_IN_WINDOW[1]:
                return dt
            elif NIGHT_IN_WINDOW[0] <= t <= NIGHT_IN_WINDOW[1]:
                return dt
        return None

    logs['valid_in'] = logs['times'].apply(get_valid_in)
    logs['valid_out'] = logs['latest']

    # Tentukan tipe shift
    logs['morning_shift'] = logs.apply(
        lambda row: (
            pd.notnull(row['valid_in'])
            and pd.notnull(row['valid_out'])
            and MORNING_IN_WINDOW[0] <= row['valid_in'].time() <= MORNING_IN_WINDOW[1]
            and row['valid_out'].time() >= time(17, 0)
        ),
        axis=1
    )

    logs['night_shift'] = logs.apply(
        lambda row: (
            pd.notnull(row['valid_in'])
            and pd.notnull(row['valid_out'])
            and NIGHT_IN_WINDOW[0] <= row['valid_in'].time() <= NIGHT_IN_WINDOW[1]
            and (
                (time(0, 0) <= row['valid_out'].time() <= time(4, 59) and row['valid_out'].date() == (row['date'] + timedelta(days=1)))
                or row['valid_out'].time() >= time(18, 0)
            )
        ),
        axis=1
    )

    logs['shift_finish'] = logs['morning_shift'] | logs['night_shift']

    logs['shift_type'] = ''
    logs.loc[logs['morning_shift'], 'shift_type'] = 'Morning'
    logs.loc[logs['night_shift'], 'shift_type'] = 'Night'

    finish = logs[logs['shift_finish']].copy()
    finish = finish.groupby(['name_upper', 'out_date']).agg({
        'shift_type': 'first',
        'valid_in': 'first',
        'valid_out': 'first'
    }).reset_index()
    finish = finish.rename(columns={'out_date': 'shift_date', 'valid_in': 'earliest', 'valid_out': 'latest'})

    return finish

def apply_special_rule(df):
    df = df.copy()
    df['name_upper'] = df['name'].str.upper()

    logs = df.groupby(['name_upper', 'date'])['datetime'].apply(list).reset_index()
    logs['times'] = logs['datetime'].apply(lambda x: sorted(x))

    # Filter valid in times
    def get_valid_in(times):
        valid = []
        for dt in times:
            t = dt.time()
            if MORNING_IN_WINDOW[0] <= t <= MORNING_IN_WINDOW[1]:
                valid.append(dt)
            elif NIGHT_IN_WINDOW[0] <= t <= NIGHT_IN_WINDOW[1]:
                valid.append(dt)
        return valid[0] if valid else None

    logs['valid_in'] = logs['times'].apply(get_valid_in)

    # Get latest out (only if valid in exists)
    logs['latest_out'] = logs.apply(
        lambda row: row['times'][-1] if row['valid_in'] is not None and len(row['times']) > 1 else None,
        axis=1
    )

    # Adjust out date
    def adjust_out(row):
        if pd.isna(row['latest_out']):
            return None
        out_time = row['latest_out'].time()
        orig_date = row['date']
        if out_time <= SPECIAL_NIGHT_OUT_END:
            return orig_date - timedelta(days=1)
        return orig_date

    logs['out_date'] = logs.apply(adjust_out, axis=1)
    logs['special_full'] = logs['valid_in'].notna() & logs['latest_out'].notna()

    # Final special
    special = logs[logs['special_full']].copy()
    special = special.rename(columns={
        'out_date': 'shift_date',
        'valid_in': 'earliest_in',
        'latest_out': 'latest_out'
    })
    special = special[['name_upper', 'shift_date', 'earliest_in', 'latest_out']]

    return special

def EXPORT(df, person=None):
    pd.set_option('display.max_rows', None)

    # === Mode: Export All ===
    if not person:
        people = sorted(df['name_upper'].unique())
        print(f"⚙️ Exporting reports for all {len(people)} employees...")
        for p in people:
            EXPORT(df, p)  # recursive call per person
        print("✅ All reports generated.")
        return

    # === Single Person Mode ===
    person_df = df[df['name'].str.upper() == person.upper()].copy().sort_values('datetime').reset_index(drop=True)
    if person_df.empty:
        print(f"⚠️ No data found for {person}, skipping export.")
        return

    # Group daily
    grouped = (
        person_df.groupby('adjusted_date')['datetime']
        .apply(list)
        .reset_index()
        .rename(columns={'adjusted_date': 'date', 'datetime': 'datetimes'})
    )
    grouped['times_sorted'] = grouped['datetimes'].apply(sorted)
    grouped['earliest'] = grouped['times_sorted'].apply(lambda x: x[0] if len(x) > 0 else None)
    grouped['latest'] = grouped['times_sorted'].apply(lambda x: x[-1] if len(x) > 0 else None)

    def get_valid_in(times):
        for dt in times:
            t = dt.time()
            if MORNING_IN_WINDOW[0] <= t <= MORNING_IN_WINDOW[1]:
                return dt
            if NIGHT_IN_WINDOW[0] <= t <= NIGHT_IN_WINDOW[1]:
                return dt
        return None

    grouped['valid_in'] = grouped['times_sorted'].apply(get_valid_in)

    def out_belongs_prev(latest_dt, group_date):
        if latest_dt is None:
            return None
        lt = pd.to_datetime(latest_dt)
        lt_time = lt.time()
        if time(0, 0) <= lt_time <= time(4, 59):
            return group_date - timedelta(days=1)
        return group_date

    grouped['out_date'] = grouped.apply(lambda r: out_belongs_prev(r['latest'], r['date']), axis=1)

    def detect_type(row):
        vin, vout = row['valid_in'], row['latest']
        if pd.isna(vin) or pd.isna(vout):
            return '—'
        in_time = vin.time()
        out_time = vout.time()
        out_date = vout.date()
        if time(8, 0) <= in_time <= time(11, 0) and (out_time >= time(17, 0) or out_date > vin.date()):
            return 'Full Day'
        if time(17, 0) <= in_time <= time(23, 59) and (
            (time(0, 0) <= out_time <= time(4, 59) and out_date == vin.date() + timedelta(days=1))
            or out_time >= time(18, 0)
        ):
            return 'Night'
        return '—'

    grouped['shift_type'] = grouped.apply(detect_type, axis=1)

    def detect_late(row):
        vin = row['valid_in']
        if pd.isna(vin):
            return "—"
        t = vin.time()
        shift = row['shift_type']
        if shift == 'Full Day' and t > time(11, 0):
            return int((datetime.combine(date.min, t) - datetime.combine(date.min, time(11, 0))).total_seconds() / 60)
        elif shift == 'Night' and t > time(18, 0):
            return int((datetime.combine(date.min, t) - datetime.combine(date.min, time(18, 0))).total_seconds() / 60)
        return 0

    grouped['late'] = grouped.apply(detect_late, axis=1)

    # Detect absent (missing)
    if not grouped.empty:
        start_date = grouped['date'].min()
        end_date = grouped['date'].max()
        last_day = date(end_date.year, end_date.month, 27)
        all_dates = pd.date_range(start_date, last_day, freq='D').date
        logged_dates = set(grouped['date'])
        missing = sorted([d for d in all_dates if d not in logged_dates])
    else:
        missing = []

    # === EXPORT TO PDF ===
    filename = f"report_{person}.pdf"
    pdf = SimpleDocTemplate(filename, pagesize=landscape(A4))
    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph(f"Attendance Report - {person}", styles['Heading1']))
    elements.append(Spacer(1, 12))

    # RAW DATA TABLE
    elements.append(Paragraph("Raw Attendance Data", styles['Heading2']))
    raw_data = [["DATE", "TIME", "NAME", "DEVICE"]] + [
        [
            r['datetime'].strftime("%Y-%m-%d"),
            r['datetime'].strftime("%H:%M:%S"),
            r['name'],
            r.get('device', '-')
        ]
        for _, r in person_df.iterrows()
    ]
    raw_table = Table(raw_data, repeatRows=1)
    raw_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#2E4053")),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.3, colors.grey),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
    ]))
    elements.append(raw_table)
    elements.append(Spacer(1, 20))

    # GROUPED DATA TABLE
    elements.append(Paragraph("Grouped Daily Summary", styles['Heading2']))
    data = [["DATE", "EARLIEST", "LATEST", "VALID_IN", "OUT_DATE", "SHIFT", "LATE(min)"]]
    for _, r in grouped.iterrows():
        data.append([
            r['date'],
            r['earliest'].strftime("%Y-%m-%d %H:%M:%S") if pd.notna(r['earliest']) else "-",
            r['latest'].strftime("%Y-%m-%d %H:%M:%S") if pd.notna(r['latest']) else "-",
            r['valid_in'].strftime("%Y-%m-%d %H:%M:%S") if pd.notna(r['valid_in']) else "-",
            r['out_date'].strftime("%Y-%m-%d") if pd.notna(r['out_date']) else "-",
            r['shift_type'],
            r['late'] if pd.notna(r['late']) else "-"
        ])
    grouped_table = Table(data, repeatRows=1)
    grouped_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#1A5276")),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.3, colors.grey),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
    ]))
    elements.append(grouped_table)
    elements.append(Spacer(1, 20))

    # VALID SHIFTS SUMMARY
    valid = grouped[grouped['shift_type'] != '—']
    elements.append(Paragraph("Summary of Valid Shifts", styles['Heading2']))
    if not valid.empty:
        sum_data = [["SHIFT_DATE", "SHIFT", "CLOCK_IN", "CLOCK_OUT", "LATE(min)"]]
        for _, r in valid.iterrows():
            sum_data.append([
                r['out_date'].strftime("%Y-%m-%d") if pd.notna(r['out_date']) else "-",
                r['shift_type'],
                r['valid_in'].strftime("%Y-%m-%d %H:%M:%S") if pd.notna(r['valid_in']) else "-",
                r['latest'].strftime("%Y-%m-%d %H:%M:%S") if pd.notna(r['latest']) else "-",
                r['late'] if pd.notna(r['late']) else "-"
            ])
        sum_table = Table(sum_data, repeatRows=1)
        sum_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#154360")),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('GRID', (0, 0), (-1, -1), 0.3, colors.grey),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
        ]))
        elements.append(sum_table)
    else:
        elements.append(Paragraph("No valid completed shift found.", styles['Normal']))
    elements.append(Spacer(1, 20))

    # ABSENT DAYS
    elements.append(Paragraph("Absent / No Log Days", styles['Heading2']))
    if missing:
        miss_data = [["DATE", "STATUS"]] + [[d.strftime("%Y-%m-%d"), "Tidak Masuk"] for d in missing]
        miss_table = Table(miss_data)
        miss_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#922B21")),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('GRID', (0, 0), (-1, -1), 0.3, colors.grey),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
        ]))
        elements.append(miss_table)
    else:
        elements.append(Paragraph("Tidak ada hari kosong dalam periode data.", styles['Normal']))

    pdf.build(elements)
    print(f"✅ Report saved: {filename}")

def EXPORT_ABSENT(df):
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet

    pdf = SimpleDocTemplate("absent_report_all.pdf", pagesize=A4)
    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph("Laporan Ketidakhadiran Karyawan", styles['Heading1']))
    elements.append(Spacer(1, 12))

    # Hari dalam Bahasa Indonesia
    hari_indo = {
        0: "Senin",
        1: "Selasa",
        2: "Rabu",
        3: "Kamis",
        4: "Jumat",
        5: "Sabtu",
        6: "Minggu"
    }

    people = sorted(df['name_upper'].unique())

    for person in people:
        person_df = df[df['name'].str.upper() == person.upper()].copy()
        if person_df.empty:
            continue

        grouped = (
            person_df.groupby('adjusted_date')['datetime']
            .apply(list)
            .reset_index()
            .rename(columns={'adjusted_date': 'date', 'datetime': 'datetimes'})
        )

        if grouped.empty:
            continue

        start_date = grouped['date'].min()
        end_date = grouped['date'].max()
        last_day = date(end_date.year, end_date.month, 27)
        all_dates = pd.date_range(start_date, last_day, freq='D').date
        logged_dates = set(grouped['date'])
        missing = sorted([d for d in all_dates if d not in logged_dates])

        elements.append(Paragraph(f"<b>{person}</b>", styles['Heading2']))

        if missing:
            miss_data = [["TANGGAL", "HARI", "STATUS"]] + [
                [d.strftime("%Y-%m-%d"), hari_indo[d.weekday()], "Tidak Masuk"]
                for d in missing
            ]
            miss_table = Table(miss_data)
            miss_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#922B21")),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('GRID', (0, 0), (-1, -1), 0.3, colors.grey),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.whitesmoke, colors.lightgrey]),
            ]))
            elements.append(miss_table)
        else:
            elements.append(Paragraph("Tidak ada hari kosong.", styles['Normal']))

        elements.append(Spacer(1, 15))

    pdf.build(elements)
    print("✅ Absent summary PDF generated: absent_report_all.pdf")

# contoh panggilan debug
if __name__ == "__main__":
    df = load_data('absensi_oktober.xls')

    EXPORT(df)
    EXPORT_ABSENT(df)
