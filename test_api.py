"""Test the enhanced PPT Builder — checks flowcharts and richer content."""
import requests
import json

BASE = "http://localhost:3000"

# Test: Generate richer slides
print("=== Test: Generate Enhanced Slides ===")
r = requests.post(f"{BASE}/api/generate", json={"topic": "Machine Learning in Healthcare", "mode": "academic"})
print(f"Status: {r.status_code}")
if r.status_code == 200:
    d = r.json()
    print(f"Title: {d.get('title', '?')}")
    print(f"Slides: {len(d.get('slides', []))}")
    has_flowchart = False
    has_comparison = False
    for s in d.get("slides", []):
        layout = s["layout"]
        if layout == "flowchart":
            has_flowchart = True
        if layout == "comparison":
            has_comparison = True
        flow = f" (flow_steps: {len(s.get('flow_steps', []))})" if s.get("flow_steps") else ""
        items = len(s.get("main_content", []))
        print(f"  [{layout}] {s['title']} — {items} items{flow}")
    print(f"\n  Has flowchart: {'YES ✅' if has_flowchart else 'NO ❌'}")
    print(f"  Has comparison: {'YES ✅' if has_comparison else 'NO ❌'}")

    # Test: Export
    print("\n=== Test: Export Enhanced PPTX ===")
    r2 = requests.post(f"{BASE}/api/export", json=d)
    print(f"Status: {r2.status_code}")
    print(f"File size: {len(r2.content)} bytes")
    if r2.status_code == 200:
        with open("test_enhanced.pptx", "wb") as f:
            f.write(r2.content)
        print("Saved to test_enhanced.pptx ✅")
    else:
        print(f"Error: {r2.text}")
else:
    print(f"Error: {r.text}")
