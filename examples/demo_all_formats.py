"""Demonstrate generating all output formats from a single example.

Takes one of the example PowerPoint files and generates:
1. Vega-Lite JSON
2. Observable notebook (.omd)
3. Dash app (.py)
4. PowerPoint (.pptx)
"""

import json
from pathlib import Path
from slidex import ingest, generate


def demo_all_formats(input_pptx: str = "examples/example_5_pie_chart.pptx"):
    """Generate all output formats from a PowerPoint file."""
    
    print("="*60)
    print("Slidex Multi-Format Generation Demo")
    print("="*60)
    print(f"\nInput: {input_pptx}\n")
    
    # Step 1: Ingest
    print("Step 1: Ingesting PowerPoint...")
    deck = ingest(input_pptx)
    print(f"  ✓ Loaded deck: {deck.name}")
    print(f"  ✓ Charts found: {len(deck.charts)}")
    
    if len(deck.charts) == 0:
        print("  ✗ No charts to process!")
        return
    
    chart = deck.charts[0]
    print(f"  ✓ Chart title: {chart.title or '(no title)'}")
    print(f"  ✓ Mark type: {chart.mark}")
    print(f"  ✓ Data points: {len(chart.data_values)}")
    
    # Step 2: Vega-Lite JSON
    print("\nStep 2: Generating Vega-Lite JSON...")
    output_dir = Path("examples/output")
    output_dir.mkdir(exist_ok=True)
    
    json_file = output_dir / f"{deck.name}_spec.json"
    with open(json_file, "w") as f:
        json.dump(chart.spec, f, indent=2)
    print(f"  ✓ Created: {json_file}")
    
    # Also save pure Vega-Lite (without x-* extensions)
    pure_json_file = output_dir / f"{deck.name}_spec_pure.json"
    with open(pure_json_file, "w") as f:
        json.dump(chart.pure_vegalite(), f, indent=2)
    print(f"  ✓ Created: {pure_json_file} (pure Vega-Lite)")
    
    # Step 3: Observable notebook
    print("\nStep 3: Generating Observable notebook...")
    observable_file = output_dir / f"{deck.name}.omd"
    generate(deck, "observable", str(observable_file))
    print(f"  ✓ Created: {observable_file}")
    print(f"    → Upload to https://observablehq.com")
    
    # Step 4: Dash app
    print("\nStep 4: Generating Dash app...")
    dash_file = output_dir / f"{deck.name}_dash.py"
    generate(deck, "dash", str(dash_file))
    print(f"  ✓ Created: {dash_file}")
    print(f"    → Run with: python {dash_file}")
    
    # Step 5: PowerPoint
    print("\nStep 5: Generating PowerPoint...")
    pptx_file = output_dir / f"{deck.name}_generated.pptx"
    generate(deck, "pptx", str(pptx_file))
    print(f"  ✓ Created: {pptx_file}")
    
    # Summary
    print("\n" + "="*60)
    print("Summary")
    print("="*60)
    print(f"\nGenerated {5} files in {output_dir}/:")
    print(f"  1. {json_file.name} - Extended Vega-Lite spec")
    print(f"  2. {pure_json_file.name} - Pure Vega-Lite spec")
    print(f"  3. {observable_file.name} - Observable notebook")
    print(f"  4. {dash_file.name} - Interactive Dash app")
    print(f"  5. {pptx_file.name} - PowerPoint presentation")
    
    # Show spec preview
    print("\n" + "="*60)
    print("Vega-Lite Spec Preview")
    print("="*60)
    spec_preview = {
        "$schema": chart.spec.get("$schema"),
        "mark": chart.mark,
        "encoding": chart.spec.get("encoding", {}),
        "data": {
            "values": chart.data_values[:3] if len(chart.data_values) > 3 else chart.data_values
        }
    }
    print(json.dumps(spec_preview, indent=2))
    
    if len(chart.data_values) > 3:
        print(f"\n  ... and {len(chart.data_values) - 3} more data points")
    
    print("\n" + "="*60)
    print("Next Steps")
    print("="*60)
    print("\n1. View the Vega-Lite spec:")
    print(f"   cat {json_file}")
    print("\n2. Test in Vega Editor:")
    print(f"   https://vega.github.io/editor/#/url/vega-lite")
    print("\n3. Run the Dash app:")
    print(f"   python {dash_file}")
    print("\n4. Upload Observable notebook:")
    print(f"   https://observablehq.com")
    print("\n5. Open PowerPoint:")
    print(f"   open {pptx_file}")
    print()


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1:
        demo_all_formats(sys.argv[1])
    else:
        print("Demonstrating with Example 5: Pie Chart")
        print("(You can also run: python demo_all_formats.py <path-to-pptx>)\n")
        demo_all_formats()
