import csv
import re
from datetime import datetime, timedelta
from collections import defaultdict

# Parse the CSV file
def parse_transitions(filepath):
    """Parse the CSV and extract In Progress periods for each task."""
    in_progress_periods = []  # List of (start_date, end_date) tuples
    
    with open(filepath, 'r', encoding='utf-8') as f:
        reader = csv.reader(f, delimiter='\t')
        next(reader)  # Skip header
        
        for row in reader:
            if len(row) < 2:
                continue
            
            task_id = row[0]
            transitions_text = row[1]
            
            # Parse each transition line
            lines = transitions_text.strip().split('\n')
            
            in_progress_start = None
            
            for line in lines:
                line = line.strip()
                if not line:
                    continue
                
                # Extract date and transition
                # Format: "Mon Apr 07 2025 14:30:55 GMT+0500 (Pakistan Standard Time): Todo → In Progress"
                match = re.match(r'([A-Za-z]{3} [A-Za-z]{3} \d{2} \d{4} \d{2}:\d{2}:\d{2}) GMT[+-]\d{4}.*?: (.+?) → (.+)', line)
                if match:
                    date_str = match.group(1)
                    from_stage = match.group(2).strip()
                    to_stage = match.group(3).strip()
                    
                    # Parse the date
                    dt = datetime.strptime(date_str, '%a %b %d %Y %H:%M:%S')
                    
                    # Track In Progress periods
                    if to_stage == 'In Progress':
                        in_progress_start = dt
                    elif from_stage == 'In Progress' and in_progress_start is not None:
                        in_progress_periods.append((in_progress_start, dt))
                        in_progress_start = None
            
            # If task is still in progress (no end transition), use today as end
            if in_progress_start is not None:
                in_progress_periods.append((in_progress_start, datetime.now()))
    
    return in_progress_periods

def calculate_daily_wip(periods):
    """Calculate WIP count for each day."""
    if not periods:
        return {}
    
    # Find the date range
    min_date = min(p[0].date() for p in periods)
    max_date = max(p[1].date() for p in periods)
    
    daily_wip = {}
    current_date = min_date
    
    while current_date <= max_date:
        # Count how many tasks were in progress on this day
        count = 0
        for start, end in periods:
            if start.date() <= current_date <= end.date():
                count += 1
        daily_wip[current_date] = count
        current_date += timedelta(days=1)
    
    return daily_wip

def calculate_monthly_averages(daily_wip, wip_limit=10):
    """Calculate average WIP and violations for each month."""
    monthly_data = defaultdict(list)
    
    for date, wip in daily_wip.items():
        month_key = (date.year, date.month)
        monthly_data[month_key].append(wip)
    
    monthly_stats = {}
    for month_key, wip_values in sorted(monthly_data.items()):
        avg = sum(wip_values) / len(wip_values)
        violations = sum(1 for wip in wip_values if wip > wip_limit)
        monthly_stats[month_key] = {
            'average': round(avg, 2),
            'violations': violations
        }
    
    return monthly_stats

def main():
    filepath = '/Users/daniyal.aamir/ID Stage Transitions.CSV'
    wip_limit = 10
    
    print("Parsing transitions...")
    periods = parse_transitions(filepath)
    print(f"Found {len(periods)} In Progress periods")
    
    print("Calculating daily WIP...")
    daily_wip = calculate_daily_wip(periods)
    
    print(f"Calculating monthly averages and violations (WIP limit: {wip_limit})...")
    monthly_stats = calculate_monthly_averages(daily_wip, wip_limit)
    
    # Write output CSV
    output_path = '/Users/daniyal.aamir/Monthly_WIP_Averages.csv'
    with open(output_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(['Month', 'Year', 'Average WIP', f'Violations (WIP > {wip_limit})'])
        
        month_names = ['', 'January', 'February', 'March', 'April', 'May', 'June', 
                       'July', 'August', 'September', 'October', 'November', 'December']
        
        for (year, month), stats in monthly_stats.items():
            writer.writerow([month_names[month], year, stats['average'], stats['violations']])
    
    print(f"\nOutput written to: {output_path}")
    print(f"\nMonthly WIP Averages & Violations (WIP Limit: {wip_limit}):")
    print("-" * 55)
    month_names = ['', 'January', 'February', 'March', 'April', 'May', 'June', 
                   'July', 'August', 'September', 'October', 'November', 'December']
    total_violations = 0
    for (year, month), stats in monthly_stats.items():
        print(f"{month_names[month]} {year}: Avg WIP = {stats['average']}, Violations = {stats['violations']}")
        total_violations += stats['violations']
    print("-" * 55)
    print(f"Total Violations: {total_violations}")

if __name__ == '__main__':
    main()

