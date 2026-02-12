"""
            ---   Campus Service Management System    ---
"""

# ----------------------------------
# All Libraries/Imports I used...
# ----------------------------------

import time
import csv
import matplotlib.pyplot as plt
from typing import List, Tuple, Dict
import math


# ---------
# Classes
# ---------

# 1
class Service_Request:

    # Constructor:
    def __init__(self, req_id: int, location: str, service_type: str, priority: int, deadline: int):
        self.req_id = req_id
        self.location = location
        self.service_type = service_type
        self.priority = priority
        self.deadline = deadline

    def __repr__(self):
        return f"Request({self.req_id}, {self.location}, {self.service_type}, P{self.priority}, D{self.deadline})"


# 2
class Staff:

    # Constructor
    def __init__(self, staff_id: int, name: str, role: str, max_tasks: int):
        self.staff_id = staff_id
        self.name = name
        self.role = role
        self.max_tasks = max_tasks
        self.assigned_tasks = []

    def can_accept_task(self) -> bool:
        return len(self.assigned_tasks) < self.max_tasks

    def __repr__(self):
        return f"Staff({self.staff_id}, {self.name}, {self.role}, {len(self.assigned_tasks)}/{self.max_tasks})"


# 3
class Location:

    # Constuctor
    def __init__(self, location_id: int, name: str, x: float, y: float, building: str):
        self.location_id = location_id
        self.name = name
        self.x = x
        self.y = y
        self.building = building

    def distance_to(self, other: 'Location') -> float:
        return math.sqrt((self.x - other.x) ** 2 + (self.y - other.y) ** 2)

    def __repr__(self):
        return f"Location({self.location_id}, {self.name}, {self.building})"


# ----------------------------------
# Data Loading Functions.....
# ----------------------------------

def load_locations(filename: str = 'locations.csv.xlsx') -> List[Location]:
    locations = []
    try:

        import openpyxl
        from openpyxl import load_workbook

        wb = load_workbook(filename)
        ws = wb.active

        headers = [cell.value for cell in list(ws.rows)[0]]
        print(f"Excel headers found: {headers}")

        for idx, row in enumerate(list(ws.rows)[1:], start=1):
            if row[0].value is not None:
                try:
                    location_id = idx
                    name = str(row[1].value)
                    building = str(row[2].value)
                    x = float(row[3].value)
                    y = float(row[4].value)

                    loc = Location(
                        location_id=location_id,
                        name=name,
                        x=x,
                        y=y,
                        building=building
                    )
                    locations.append(loc)
                except Exception as e:
                    print(f"Skipping row {idx} due to error: {e}")
                    continue

        print("\n----------------------------------------------------------")
        print(f" Loaded {len(locations)} locations from {filename}.....")
        print("----------------------------------------------------------")


    except Exception as e:
        print(f"Error loading locations: {e}")
        print("Creating sample location data...")
        locations = create_sample_locations()

    return locations


def load_requests(filename: str = 'requests.csv.xlsx') -> List[Service_Request]:
    requests = []

    priority_map = {
        'high': 1,
        'medium': 3,
        'low': 5,
        'urgent': 1,
        'normal': 3,
        'routine': 5
    }

    try:
        import openpyxl
        from openpyxl import load_workbook

        wb = load_workbook(filename)
        ws = wb.active

        headers = [cell.value for cell in list(ws.rows)[0]]
        print(f"Excel headers found: {headers}")

        for idx, row in enumerate(list(ws.rows)[1:], start=1):
            if row[0].value is not None:
                try:
                    req_id = idx
                    location = str(row[1].value)
                    service_type = str(row[2].value)

                    priority_val = row[3].value
                    if isinstance(priority_val, (int, float)):
                        priority = int(priority_val)
                    else:
                        priority_str = str(priority_val).lower().strip()
                        priority = priority_map.get(priority_str, 3)

                    try:
                        deadline = int(float(row[4].value))
                    except:
                        deadline = idx

                    req = Service_Request(
                        req_id=req_id,
                        location=location,
                        service_type=service_type,
                        priority=priority,
                        deadline=deadline
                    )
                    requests.append(req)
                except Exception as e:
                    print(f"Skipping row {idx} due to error: {e}")
                    continue

        print("\n----------------------------------------------------------")
        print(f"Loaded {len(requests)} requests from {filename}....")
        print("----------------------------------------------------------")

        if requests:
            high_count = sum(1 for r in requests if r.priority == 1)
            med_count = sum(1 for r in requests if r.priority == 3)
            low_count = sum(1 for r in requests if r.priority == 5)
            print(f"  Priority conversion: High={high_count}, Medium={med_count}, Low={low_count}")

    except Exception as e:
        print(f"Error loading requests: {e}")
        print("Creating sample request data...")
        requests = create_sample_requests()

    return requests


def load_staff(filename: str = 'staff.csv') -> List[Staff]:
    staff_list = []
    try:
        import openpyxl
        from openpyxl import load_workbook

        wb = load_workbook(filename)
        ws = wb.active

        headers = [cell.value for cell in list(ws.rows)[0]]
        print(f"Excel headers found: {headers}")

        for idx, row in enumerate(list(ws.rows)[1:], start=1):
            if row[0].value is not None:
                try:
                    staff_id = idx
                    name = str(row[1].value)
                    role = str(row[2].value)
                    max_tasks = int(row[3].value)

                    staff = Staff(
                        staff_id=staff_id,
                        name=name,
                        role=role,
                        max_tasks=max_tasks
                    )
                    staff_list.append(staff)
                except Exception as e:
                    print(f"Skipping row {idx} due to error: {e}")
                    continue
        print("\n----------------------------------------------------------")
        print(f"Loaded {len(staff_list)} staff members from {filename}......")
        print("----------------------------------------------------------")


    except Exception as e:
        print(f"Error loading staff: {e}")
        print("Creating sample staff data...")
        staff_list = create_sample_staff()

    return staff_list


def create_sample_locations() -> List[Location]:
    return [
        Location(1, "Main Building", 50.0, 50.0, "Admin"),
        Location(2, "Library", 30.0, 70.0, "Academic"),
        Location(3, "Lab A", 70.0, 30.0, "Science"),
        Location(4, "Lab B", 80.0, 60.0, "Science"),
        Location(5, "Student Union", 20.0, 40.0, "Student Services"),
        Location(6, "Sports Center", 90.0, 20.0, "Recreation"),
        Location(7, "Cafeteria", 40.0, 30.0, "Facilities"),
        Location(8, "IT Support", 60.0, 80.0, "Tech"),
        Location(9, "Lecture Hall", 35.0, 55.0, "Academic"),
        Location(10, "Admin Office", 55.0, 45.0, "Admin")
    ]


def create_sample_requests() -> List[Service_Request]:
    locations = ["Main Building", "Library", "Lab A", "Student Union", "Cafeteria"]
    service_types = ["Maintenance", "IT Support", "Cleaning"]
    requests = []
    for i in range(50):
        import random
        req = Service_Request(
            req_id=i + 1,
            location=random.choice(locations),
            service_type=random.choice(service_types),
            priority=random.randint(1, 5),
            deadline=random.randint(1, 10)
        )
        requests.append(req)
    return requests


def create_sample_staff() -> List[Staff]:
    return [
        Staff(1, "John Smith", "Maintenance", 8),
        Staff(2, "Sarah Johnson", "IT Support", 6),
        Staff(3, "Mike Brown", "Cleaning", 10),
        Staff(4, "Emma Davis", "Maintenance", 7),
        Staff(5, "James Wilson", "IT Support", 6)
    ]


# ========================
# Sorting algorithms....
# ========================

def bubble_sort(requests: List[Service_Request], key='priority') -> Tuple[List[Service_Request], int, float]:
    arr = requests.copy()
    n = len(arr)
    comparisons = 0
    start_time = time.time()

    for i in range(n):
        swapped = False
        for j in range(0, n - i - 1):
            comparisons += 1
            val1 = getattr(arr[j], key)
            val2 = getattr(arr[j + 1], key)

            if val1 > val2:
                arr[j], arr[j + 1] = arr[j + 1], arr[j]
                swapped = True

        if not swapped:
            break

    elapsed_time = time.time() - start_time
    return arr, comparisons, elapsed_time


def merge_sort(requests: List[Service_Request], key='priority') -> Tuple[List[Service_Request], int, float]:
    comparisons = [0]
    start_time = time.time()

    def merge(left: List[Service_Request], right: List[Service_Request]) -> List[Service_Request]:
        result = []
        i = j = 0

        while i < len(left) and j < len(right):
            comparisons[0] += 1
            if getattr(left[i], key) <= getattr(right[j], key):
                result.append(left[i])
                i += 1
            else:
                result.append(right[j])
                j += 1

        result.extend(left[i:])
        result.extend(right[j:])
        return result

    def merge_sort_recursive(arr: List[Service_Request]) -> List[Service_Request]:
        if len(arr) <= 1:
            return arr

        mid = len(arr) // 2
        left = merge_sort_recursive(arr[:mid])
        right = merge_sort_recursive(arr[mid:])

        return merge(left, right)

    sorted_arr = merge_sort_recursive(requests.copy())
    elapsed_time = time.time() - start_time

    return sorted_arr, comparisons[0], elapsed_time


# =============================
# Searching algorithms......
# =============================

def linear_search(requests: List[Service_Request], target_location: str) -> Tuple[List[int], int, float]:
    comparisons = 0
    start_time = time.time()
    results = []

    for i, req in enumerate(requests):
        comparisons += 1
        if req.location == target_location:
            results.append(i)

    elapsed_time = time.time() - start_time
    return results, comparisons, elapsed_time


def binary_search(requests: List[Service_Request], target_priority: int) -> Tuple[int, int, float]:
    comparisons = 0
    start_time = time.time()

    left, right = 0, len(requests) - 1
    result = -1

    while left <= right:
        comparisons += 1
        mid = (left + right) // 2

        if requests[mid].priority == target_priority:
            result = mid
            break
        elif requests[mid].priority < target_priority:
            left = mid + 1
        else:
            right = mid - 1

    elapsed_time = time.time() - start_time
    return result, comparisons, elapsed_time


# =================================
# Rout Optimizing algorithms....
# =================================

def greedy_nearest_neighbor(locations: List[Location], start_idx: int = 0) -> Tuple[List[int], float, float]:
    start_time = time.time()
    n = len(locations)
    visited = [False] * n
    route = [start_idx]
    visited[start_idx] = True
    current = start_idx
    total_distance = 0.0

    for _ in range(n - 1):
        nearest = -1
        min_dist = float('inf')

        for i in range(n):
            if not visited[i]:
                dist = locations[current].distance_to(locations[i])
                if dist < min_dist:
                    min_dist = dist
                    nearest = i

        if nearest != -1:
            route.append(nearest)
            visited[nearest] = True
            total_distance += min_dist
            current = nearest

    # Return to start
    total_distance += locations[current].distance_to(locations[start_idx])
    route.append(start_idx)

    elapsed_time = time.time() - start_time
    return route, total_distance, elapsed_time


def dijkstra_shortest_path(locations: List[Location], start_idx: int, end_idx: int) -> Tuple[List[int], float, float]:
    start_time = time.time()
    n = len(locations)
    distances = [float('inf')] * n
    distances[start_idx] = 0
    visited = [False] * n
    previous = [-1] * n

    for _ in range(n):
        min_dist = float('inf')
        u = -1
        for i in range(n):
            if not visited[i] and distances[i] < min_dist:
                min_dist = distances[i]
                u = i

        if u == -1 or u == end_idx:
            break

        visited[u] = True

        for v in range(n):
            if not visited[v]:
                edge_dist = locations[u].distance_to(locations[v])
                alt = distances[u] + edge_dist
                if alt < distances[v]:
                    distances[v] = alt
                    previous[v] = u

    path = []
    current = end_idx
    while current != -1:
        path.insert(0, current)
        current = previous[current]

    elapsed_time = time.time() - start_time
    return path, distances[end_idx], elapsed_time


# ========================
# Performance testing...
# ========================

def test_sorting_algorithms_with_real_data(requests: List[Service_Request]):
    print("\n" + "=" * 80)
    print("SORTING ALGORITHM PERFORMANCE COMPARISON (Real Data)")
    print("=" * 80)

    dataset_sizes = [len(requests) // 4, len(requests) // 2, len(requests)]
    bubble_times = []
    merge_times = []
    bubble_comparisons = []
    merge_comparisons = []

    for size in dataset_sizes:
        print(f"\nDataset Size: {size} requests")
        print("-" * 60)

        subset = requests[:size]

        # Testing Bubble Sort..........
        sorted_bubble, comp_bubble, time_bubble = bubble_sort(subset, key='priority')
        print(f"Bubble Sort: {time_bubble * 1000:.4f} ms, {comp_bubble} comparisons")
        bubble_times.append(time_bubble * 1000)
        bubble_comparisons.append(comp_bubble)

        # Testing Merge Sort........
        sorted_merge, comp_merge, time_merge = merge_sort(subset, key='priority')
        print(f"Merge Sort:  {time_merge * 1000:.4f} ms, {comp_merge} comparisons")
        merge_times.append(time_merge * 1000)
        merge_comparisons.append(comp_merge)

        if time_bubble > 0 and time_merge > 0:
            print(f"Speed Improvement: {time_bubble / time_merge:.2f}x faster with Merge Sort")

    print(f"\nFirst 10 Sorted Requests (by Priority):")
    sorted_final, _, _ = merge_sort(requests, key='priority')
    for i, req in enumerate(sorted_final[:10], 1):
        print(f"  {i}. {req}")

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5))

    ax1.plot(dataset_sizes, bubble_times, 'o-', label='Bubble Sort', linewidth=2, markersize=8)
    ax1.plot(dataset_sizes, merge_times, 's-', label='Merge Sort', linewidth=2, markersize=8)
    ax1.set_xlabel('Dataset Size (number of requests)', fontsize=11)
    ax1.set_ylabel('Execution Time (ms)', fontsize=11)
    ax1.set_title('Sorting Algorithm Execution Time Comparison', fontsize=12, fontweight='bold')
    ax1.legend(fontsize=10)
    ax1.grid(True, alpha=0.3)

    ax2.plot(dataset_sizes, bubble_comparisons, 'o-', label='Bubble Sort', linewidth=2, markersize=8)
    ax2.plot(dataset_sizes, merge_comparisons, 's-', label='Merge Sort', linewidth=2, markersize=8)
    ax2.set_xlabel('Dataset Size (number of requests)', fontsize=11)
    ax2.set_ylabel('Number of Comparisons', fontsize=11)
    ax2.set_title('Sorting Algorithm Comparison Operations', fontsize=12, fontweight='bold')
    ax2.legend(fontsize=10)
    ax2.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig('sorting_performance.png', dpi=300, bbox_inches='tight')
    plt.show()


def test_searching_algorithms_with_real_data(requests: List[Service_Request], locations: List[Location]):
    print("\n" + "=" * 80)
    print("SEARCHING ALGORITHM PERFORMANCE COMPARISON (Real Data)")
    print("=" * 80)

    target_location = locations[0].name if locations else "Library"

    print(f"\nSearching for all requests at location: '{target_location}'")
    print("-" * 60)

    results, comp, time_linear = linear_search(requests, target_location)
    print(f"Linear Search: {time_linear * 1000000:.2f} μs, {comp} comparisons")
    print(f"Found {len(results)} matching requests")

    if results:
        print(f"\nMatching Requests:")
        for idx in results[:5]:  # Show first 5
            print(f"  - {requests[idx]}")

    print(f"\nSearching for requests with Priority = 3 (Binary Search)")
    print("-" * 60)
    sorted_requests, _, _ = merge_sort(requests, key='priority')
    idx, comp, time_binary = binary_search(sorted_requests, 3)
    print(f"Binary Search: {time_binary * 1000000:.2f} μs, {comp} comparisons")
    if idx != -1:
        print(f"Found at index {idx}: {sorted_requests[idx]}")
    else:
        print("Priority 3 not found")

    dataset_sizes = [len(requests) // 4, len(requests) // 2, len(requests)]
    linear_times = []
    binary_times = []

    for size in dataset_sizes:
        subset = requests[:size]
        _, _, t_linear = linear_search(subset, target_location)
        linear_times.append(t_linear * 1000000)

        sorted_subset, _, _ = merge_sort(subset, key='priority')
        _, _, t_binary = binary_search(sorted_subset, 3)
        binary_times.append(t_binary * 1000000)

    plt.figure(figsize=(10, 6))
    plt.plot(dataset_sizes, linear_times, 'o-', label='Linear Search', linewidth=2, markersize=8)
    plt.plot(dataset_sizes, binary_times, 's-', label='Binary Search', linewidth=2, markersize=8)
    plt.xlabel('Dataset Size (number of requests)', fontsize=11)
    plt.ylabel('Execution Time (μs)', fontsize=11)
    plt.title('Searching Algorithm Performance Comparison', fontsize=12, fontweight='bold')
    plt.legend(fontsize=10)
    plt.grid(True, alpha=0.3)
    plt.savefig('searching_performance.png', dpi=300, bbox_inches='tight')
    plt.show()


def test_route_optimization_with_real_data(locations: List[Location]):
    print("\n" + "=" * 80)
    print("ROUTE OPTIMIZATION ALGORITHM COMPARISON (Real Data)")
    print("=" * 80)

    if len(locations) < 2:
        print("Not enough locations for route optimization")
        return

    route_greedy, dist_greedy, time_greedy = greedy_nearest_neighbor(locations)
    print(f"\nGreedy Nearest Neighbor:")
    print(f"  Total Distance: {dist_greedy:.2f} units")
    print(f"  Computation Time: {time_greedy * 1000:.4f} ms")
    print(f"  Route ({len(route_greedy)} stops):")
    for i, loc_idx in enumerate(route_greedy[:5], 1):  # Showinggg first 5 stops
        print(f"    {i}. {locations[loc_idx].name}")
    if len(route_greedy) > 5:
        print(f"    ... and {len(route_greedy) - 5} more stops")

    start_idx = 0
    end_idx = min(len(locations) - 1, 5)
    path_dijkstra, dist_dijkstra, time_dijkstra = dijkstra_shortest_path(locations, start_idx, end_idx)
    print(f"\nDijkstra's Shortest Path:")
    print(f"  From: {locations[start_idx].name}")
    print(f"  To: {locations[end_idx].name}")
    print(f"  Total Distance: {dist_dijkstra:.2f} units")
    print(f"  Computation Time: {time_dijkstra * 1000:.4f} ms")
    print(f"  Path: {' → '.join([locations[i].name for i in path_dijkstra])}")

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(16, 6))

    x_coords = [locations[i].x for i in route_greedy]
    y_coords = [locations[i].y for i in route_greedy]
    ax1.plot(x_coords, y_coords, 'b-o', linewidth=2, markersize=8, label='Route')

    for i, loc in enumerate(locations):
        ax1.plot(loc.x, loc.y, 'ro', markersize=6)
        ax1.annotate(loc.name[:10], (loc.x, loc.y),
                     textcoords="offset points", xytext=(5, 5), ha='left', fontsize=8)

    ax1.set_xlabel('X Coordinate', fontsize=11)
    ax1.set_ylabel('Y Coordinate', fontsize=11)
    ax1.set_title(f'Greedy Nearest Neighbor Route\nTotal Distance: {dist_greedy:.2f} units',
                  fontsize=12, fontweight='bold')
    ax1.grid(True, alpha=0.3)
    ax1.legend()

    for loc in locations:
        ax2.plot(loc.x, loc.y, 'gray', marker='o', markersize=6, alpha=0.3)

    x_coords_d = [locations[i].x for i in path_dijkstra]
    y_coords_d = [locations[i].y for i in path_dijkstra]
    ax2.plot(x_coords_d, y_coords_d, 'r-o', linewidth=3, markersize=10, label='Shortest Path')

    for i in path_dijkstra:
        ax2.annotate(locations[i].name[:10], (locations[i].x, locations[i].y),
                     textcoords="offset points", xytext=(5, 5), ha='left', fontsize=9, fontweight='bold')

    ax2.set_xlabel('X Coordinate', fontsize=11)
    ax2.set_ylabel('Y Coordinate', fontsize=11)
    ax2.set_title(f"Dijkstra's Shortest Path\nDistance: {dist_dijkstra:.2f} units",
                  fontsize=12, fontweight='bold')
    ax2.grid(True, alpha=0.3)
    ax2.legend()

    plt.tight_layout()
    plt.savefig('route_optimization.png', dpi=300, bbox_inches='tight')
    plt.show()


def display_data_summary(requests: List[Service_Request], staff: List[Staff], locations: List[Location]):
    """Display summary of loaded data."""
    print("\n" + "=" * 80)
    print("DATA SUMMARY")
    print("=" * 80)

    print(f"\nLOCATIONS: {len(locations)} campus locations loaded")
    print(f"  Sample locations:")
    for loc in locations[:5]:
        print(f"    - {loc.name} ({loc.building}) at ({loc.x:.1f}, {loc.y:.1f})")

    print(f"\nREQUESTS: {len(requests)} service requests loaded")
    priority_counts = {}
    for req in requests:
        priority_counts[req.priority] = priority_counts.get(req.priority, 0) + 1
    print(f"  Priority distribution:")
    for p in sorted(priority_counts.keys()):
        print(f"    Priority {p}: {priority_counts[p]} requests")

    print(f"\nSTAFF: {len(staff)} staff members loaded")
    total_capacity = sum(s.max_tasks for s in staff)
    print(f"  Total daily capacity: {total_capacity} tasks")
    print(f"  Staff members:")
    for s in staff[:5]:
        print(f"    - {s.name} ({s.role}): max {s.max_tasks} tasks/day")


# ============
# My Main...
# ============

def main():
    print("\n" + "=" * 80)
    print("\tCAMPUS SERVICE MANAGEMENT SYSTEM")
    print("=" * 80)

    print("\nLoading data from CSV files...")
    print("-" * 60)

    locations = load_locations('locations.csv.xlsx')
    requests = load_requests('requests.csv.xlsx')
    staff = load_staff('staff.csv.xlsx')

    display_data_summary(requests, staff, locations)

    if len(requests) > 0:
        test_sorting_algorithms_with_real_data(requests)
    else:
        print("\nNo requests loaded, skipping sorting tests")

    if len(requests) > 0 and len(locations) > 0:
        test_searching_algorithms_with_real_data(requests, locations)
    else:
        print("\nInsufficient data for searching tests")

    if len(locations) >= 2:
        test_route_optimization_with_real_data(locations)
    else:
        print("\nNeed at least 2 locations for route optimization")

    print("\n" + "=" * 80)
    print("ANALYSIS SUMMARY")
    print("=" * 80)
    print("\n1. SORTING ALGORITHMS:")
    print("   • Bubble Sort: O(n²) - Best for small datasets (<100 items)")
    print("   • Merge Sort: O(n log n) - Superior for large datasets (>500 items)")
    print("   • Recommendation: Use Merge Sort for campus service requests")

    print("\n2. SEARCHING ALGORITHMS:")
    print("   • Linear Search: O(n) - Use for unsorted data or multiple matches")
    print("   • Binary Search: O(log n) - Requires sorted data, extremely fast")
    print("   • Recommendation: Sort once by priority, then use Binary Search")

    print("\n3. ROUTE OPTIMIZATION:")
    print("   • Greedy Nearest Neighbor: O(n²) - Fast, good approximation")
    print("   • Dijkstra: O(n²) - Optimal shortest path between two points")
    print("   • Recommendation: Greedy for multi-stop routes, Dijkstra for point-to-point")

    print("\n" + "=" * 90)
    print("All tests completed successfully!")
    print("Generated outputs: sorting_performance.png, searching_performance.png, route_optimization.png")
    print("=" * 90 + "\n")


if __name__ == "__main__":

    try:
        import openpyxl
    except ImportError:
        print("Installing openpyxl for Excel file support...")
        import subprocess
        import sys

        subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])

    main()
