"""Debug xem danh sách cycles"""
from link_kr_wework import get_cycle_list
from datetime import datetime

cycles = get_cycle_list()
print("=== DANH SÁCH CYCLES ===")
for c in cycles[:10]:
    print(f"{c['name']}")
    print(f"  Start: {c['start_time']}")
    print(f"  End: {c['end_time']}")
    print()

# Current date
now = datetime.now()
print(f"Hôm nay: {now}")
print(f"Quý hiện tại: Q{(now.month-1)//3 + 1}/{now.year}")

# Find current quarter cycle
for c in cycles:
    if c['start_time'] <= now <= c['end_time']:
        print(f"\n=== CYCLE HIỆN TẠI ===")
        print(f"Name: {c['name']}")
        print(f"Path: {c['path']}")
        break
