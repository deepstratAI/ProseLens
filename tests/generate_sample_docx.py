#!/usr/bin/env python3
"""
Generates a realistic, domain-agnostic test .docx manuscript containing
deliberate examples of all three ProseLens buckets:
  - Section 1: Human Written (organic burstiness, concrete details, clean voice)
  - Section 2: AI-Written Proper (clean, informative, zero clichés, uniform cadence)
  - Section 3: AI-Written Slop (dense taxonomy crutches, bold-lead bullet stack,
               antithesis, banned verbs, fortune-cookie closer)
  - Section 4: Mixed Closing + Word Table (verifying clean table exclusion)
"""

from pathlib import Path
from docx import Document


def create_sample_docx(output_path: Path) -> Path:
    doc = Document()
    doc.add_heading("How Cities Adapt When Offices Empty Out", level=1)

    # --- Section 1: Human Written (varied rhythm, varied paragraph lengths, concrete details) ---
    doc.add_heading("1. The Tuesday Morning Coffee Test", level=2)
    doc.add_paragraph(
        "Walk down Market Street in San Francisco or Bishopsgate in London on a Monday at 8:30 a.m. "
        "and the sidewalks feel strangely wide. Come back twenty-four hours later. By Tuesday morning, "
        "sandwich shops have queues spilling past the awning, commuter trains run standing-room only, "
        "and dry cleaners flip their signs back to open. Friday? Half the storefronts pull down their shutters "
        "before three o'clock."
    )
    doc.add_paragraph(
        "That uneven three-day pulse broke an assumption urban planners treated as settled physics since 1955: "
        "downtown districts fill up five mornings a week like clockwork. When my cousin tried renewing a lease "
        "for his twelve-seat lunch counter near a commuter rail hub last spring, the landlord still quoted "
        "pre-2020 foot-traffic numbers from a glossy broker sheet. Two blocks over, three ground-floor bays had "
        "brown paper taped across the glass for eleven months straight. Nobody needed a consultant's forecast "
        "to see what had changed; you only had to count the espresso cups stacked beside the register at noon "
        "and compare them against Thursday's rush."
    )
    doc.add_paragraph(
        "Outer residential blocks absorbed the missing lunch crowd. A neighborhood bakery beside a suburban "
        "station now sells more sourdough on Wednesday midday than it moved on Saturdays six years ago."
    )

    # --- Section 2: AI-Written Proper (clean, informative, no clichés, uniform cadence/blocks) ---
    doc.add_heading("2. Commercial Real Estate Conversion Economics", level=2)
    doc.add_paragraph(
        "Converting older commercial office towers into residential apartments presents substantial engineering "
        "and financial challenges for municipal developers. Most buildings constructed during the late twentieth "
        "century feature deep floor plates that limit natural daylight penetration into interior rooms. Local "
        "housing codes typically require operable windows and secondary egress paths for every sleeping quarter "
        "within a residential unit. Meeting those requirements often forces architects to carve central light "
        "wells through existing concrete structural slabs."
    )
    doc.add_paragraph(
        "Plumbing and mechanical retrofits add further capital expense to adaptive reuse projects across major "
        "metropolitan areas. Office buildings normally concentrate restrooms and water risers around a central "
        "elevator core to maximize rentable workspace. Apartment layouts require distributed water supply lines, "
        "vent stacks, and individual climate control systems across every perimeter suite. Contractors must core "
        "hundreds of holes through post-tensioned slabs while avoiding hidden steel reinforcement cables."
    )
    doc.add_paragraph(
        "Financing structures also influence whether property owners pursue conversion or wait for leasing "
        "recovery. Commercial mortgages frequently carry covenants that restrict major physical alterations "
        "without lender consent and fresh equity injections. Municipal tax abatements can close portions of "
        "this funding gap when cities pair incentives with expedited zoning review timelines. Even with public "
        "support, only roughly fifteen percent of vacant downtown towers currently meet physical feasibility "
        "criteria for economical residential conversion."
    )

    # --- Section 3: AI-Written Slop (dense taxonomy triggers) ---
    doc.add_heading("3. Rethinking the Urban Future", level=2)
    doc.add_paragraph(
        "This article will not turn you into an urban planner. Instead, let's delve into the massive, "
        "staggering transformation quietly reshaping our metropolitan landscape. At its core, remote work "
        "is not just a scheduling perk; it is a fundamental paradigm shift, quietly eroding legacy tax bases "
        "and seamlessly unlocking an unprecedented tapestry of civic renewal."
    )
    doc.add_paragraph(
        "Pause for a moment and picture this: a vibrant downtown ecosystem forged over decades, now sitting "
        "at the heart of an immense structural interplay. Why? Because legacy zoning rules blindly clung to "
        "single-use towers before a single commuter changed habits. The catch? Without flexible zoning, "
        "districts stagnate; with it, neighborhoods effortlessly elevate daily life."
    )
    doc.add_paragraph(
        "This is where three critical shifts—economic resilience—cultural vitality—and transit agility—redefine "
        "how cities navigate tomorrow's complex machinery, relentlessly underscoring a double-edged sword that "
        "acts as a game-changer and a wake-up call for every mayor."
    )

    # Bold-lead bullet stack (3 consecutive bold-lead bullets -> triggers P-03)
    bullets = [
        ("Flexible Zoning Reform: ", "Municipalities seamlessly harness mixed-use permits to unlock dormant ground floors and foster thriving street life."),
        ("Transit Pricing Innovation: ", "Regional agencies effortlessly deploy off-peak fare passes, quietly boosting midweek ridership across suburban corridors."),
        ("Civic Space Activation: ", "Planners relentlessly transform empty plazas into vibrant beacons of community connection and economic synergy."),
    ]
    for lead, body in bullets:
        p = doc.add_paragraph(style="List Bullet")
        r1 = p.add_run(lead)
        r1.bold = True
        p.add_run(body)

    doc.add_paragraph("Everything changed.")
    doc.add_paragraph(
        "Concrete fades; adaptability endures."
    )

    # --- Section 4: Clean Practical Takeaway + Excluded Word Table ---
    doc.add_heading("4. Practical Benchmarks for City Planners", level=2)
    doc.add_paragraph(
        "Strip away the conference slogans and three measurable numbers tell you whether a downtown district "
        "is recovering: midweek transit turnstile swipes, ground-floor retail occupancy, and net residential "
        "permits issued within a one-mile radius. Dr. Elena Alvarez at the Metro Policy Lab tracked twelve "
        "mid-sized U.S. cities between Jan. 2022 and Oct. 2025. Districts that allowed residential infill "
        "above parking garages recovered retail foot traffic twice as fast as peers waiting on corporate "
        "return-to-office mandates."
    )

    # Add a Word table (ProseLens should cleanly exclude it from prose word counts!)
    tbl = doc.add_table(rows=3, cols=3)
    tbl.rows[0].cells[0].text = "Metric"
    tbl.rows[0].cells[1].text = "2019 Baseline"
    tbl.rows[0].cells[2].text = "2026 Target"
    tbl.rows[1].cells[0].text = "Midweek Transit Volume"
    tbl.rows[1].cells[1].text = "100%"
    tbl.rows[1].cells[2].text = "82%"
    tbl.rows[2].cells[0].text = "Ground-Floor Retail Occupancy"
    tbl.rows[2].cells[1].text = "94%"
    tbl.rows[2].cells[2].text = "90%"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


if __name__ == "__main__":
    out = Path(__file__).resolve().parent / "sample_mixed_draft.docx"
    create_sample_docx(out)
    print(f"Generated sample test .docx -> {out}")
