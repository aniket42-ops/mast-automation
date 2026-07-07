# Mast Design & BOM Automation Project

## Project Objective

Automate Telescopic Mast Design, BOM Generation and Cost Estimation.

The system should generate:
- Design Calculations
- Tube Configuration
- Complete BOM
- Cost Estimation
- Quotation

---

# Current Status

## Completed

✅ Customer Input Sheet

✅ Historical Database Integration

✅ Design Calculation Logic

✅ Tube Progression Generator

✅ Basic BOM Generator

✅ Costing Sheet

---

## Pending

🔲 Air Seal Logic

🔲 Guy Rope Logic

🔲 Packing Logic

🔲 Teflon Calculation

🔲 Fastener Mapping

🔲 Production Cost Calculation

🔲 Final Quotation Sheet

---

# Engineering Inputs

These are provided manually by Engineering Team:

- Top OD
- Number of Sections

The software should NOT calculate these.

---

# Customer Inputs

- Erected Height (EH)
- Retracted Height (RH)
- Head Load
- G/UG
- G/V
- Wind Speed
- Top OD
- Number of Sections
- Packing Type
- Guy Rope Type

---

# Tube Progression

Standard progression:

40
50
60
70
80
90
100
110
120
130
142
155
169
183
198
214
230
246
262

Example:

Top OD = 80
Sections = 8

Generate:

80
90
100
110
120
130
142
155

---

# Air Seal Rule

Air Seal Size = Piston OD + 4

Examples:

110 -> 114

100 -> 104

90 -> 94

Quantity = Sections - 1

---

# Guide Collar Rule

Quantity = Sections - 1

Top section excluded

---

# Locking Collar Rule

Quantity = Sections - 1

Base section excluded

---

# SS Ring Rule

Quantity = Sections - 1

SS Ring Stopper = 18

---

# Retainer Plate Rule

Quantity = Sections - 1

---

# Guide Key Rule

OD <= 130

Guide Key = 8 mm

OD > 130

Guide Key = 9.5 mm

---

# Guy Holder Rule

Qty = ROUNDUP((Sections + 1)/2)

OD <= 169

ID = OD + 22

OD > 169

ID = OD + 29

---

# Thumb Screw Rule

Qty = Locking Collar Qty × 2

---

# Hex Bush Rule

Qty = Locking Collar Qty × 2

---

# Locking Plate Rule

Qty = Locking Collar Qty × 2

---

# Hex Bolt Rule

Qty = Locking Plate Qty × 2

---

# Plain Washer Rule

Qty = Hex Bolt Qty + 4

---

# Spring Washer Rule

Qty = Hex Bolt Qty + 4

---

# Fastener Table

40-100 = 6

110-169 = 8

183-198 = 10

214-230 = 12

246-262 = 14

---

# Guy Rope Rule

Reference:

12m -> 3

18m -> 4

20m -> 5

Need configurable lookup table.

---

# Guy Rope Length

Radius = EH × (1/3)

Length = SQRT(EH² + Radius²) + 1.5

---

# Packing

Customer Selection:

- Wooden Box
- Wooden Crate

---

# Production Cost

Production Cost = 8% of Total Material Cost

---

# Files Uploaded

- Historical_DB.xlsx
- Mast_Automation.xlsx

---

# Instructions For AI

1. Do not rewrite completed modules.
2. Keep existing architecture.
3. Implement only pending rules.
4. Generate only modified files.
5. Explain every change.