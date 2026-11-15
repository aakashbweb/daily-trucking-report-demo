# Daily Trucking Report
### Fleet visibility for small and mid-sized trucking companies, with no software subscription

*A low-cost proof of concept, designed by Aakash Balasubramanian, built with AI-assisted tools.*

![Truck availability chart](screenshots/availability.png)

---

## The problem

Many small and medium trucking operators track their fleet in a patchwork of spreadsheets: one sheet per day, hundreds of linked formulas, new columns every time a coordinator or extra trip is added, and a new file every month. Management struggles to answer simple questions:

- Which trucks earned what yesterday, this month, this year?
- What did each truck cost to run, and what was the margin?
- Is a truck free this afternoon, or already booked or off the road?
- How much work is going to subcontractors, and at what margin?

Dedicated fleet management software answers these questions, but its subscription cost and complexity can be hard to justify for a company that is still deciding what it needs.

## The idea

**Prove the value first, spend later.** This project shows that a fleet team can get live visibility of bookings, costs, truck availability and profitability using only tools the company already has: a Google account, a Google Sheet and a web link.

| | Typical fleet software | This proof of concept |
|---|---|---|
| Licence fees | Usually subscription-based | None for the app itself |
| Servers or IT setup | Often vendor-managed or required | None |
| Time to first working version | Weeks to months | Days |
| Staff training | Formal | One link and a personal PIN |
| Works on a phone | Varies | Yes |
| Commitment | Contract | None; export your data any time |

*Costs depend on the Google account type and usage limits you already have. Check current Google quotas for your situation.*

## What it does

**For coordinators and operations staff**
- Record each booking once: customer, route, truck, driver, times and sales value
- Combine up to five shipments on one truck trip
- Record jobs given to subcontractors, with cost and margin
- Log fuel, GPS distance and tolls
- Block a truck for repairs, inspection or permits

**For everyone**
- A 24-hour availability chart per truck, so no one promises a truck that is already taken
- Automatic protection against double-booking

**For management**
- Live dashboard: sales, expenses, net, trips, distance and cost per km
- Rankings by truck, customer, coordinator and truck type
- Month-by-month trend
- A daily report that replaces the old daily sheet, printable as PDF
- A warning when a booked truck has no fuel or distance entry

## Design thinking behind it

The value of this project is in the decisions made about how the business should work:

1. **Record events, not sheets.** Every booking, fuel entry, toll and block is a single record. Daily, monthly and yearly views are calculated from them, so the "new file every month" problem disappears.
2. **Totals are never typed.** Sales, cost, net and cost per km are always calculated, which removes a major source of spreadsheet errors.
3. **Trips and shipments are different things.** Five shipments on one truck are one trip with five revenue lines. Reports count them separately, which is how an operator actually thinks.
4. **Subcontracting is first-class.** Subcontracted jobs report margin rather than inflating truck costs.
5. **Time blocks the truck.** Overlapping bookings and blocks are refused, which turns an availability chart into a reliable planning tool.
6. **Simple access.** One link, a personal PIN and two roles, so staff need no accounts and ops staff never see financial figures.
7. **Deliberately small.** It does a few things well and leaves repairs and servicing to the company's existing system.

## How it was built

I am a management and analytics professional. I defined the business problem, the rules, the data model and the screens, tested the results and iterated on them. I used AI as a development partner to produce the working code. This reflects the approach I advocate: **people who understand operations can now build and test practical tools quickly, at very low cost, before committing to a larger project.**

## Where this fits, and where it doesn't

**Good for:** micro, small and medium fleets that want visibility now, a trial period, or a proof of concept to define requirements before buying or commissioning a larger system.

**Honest limitations:**
- Corrections are made directly in the sheet; there is no edit button yet
- Access is by PIN, which is suitable for a pilot, not for highly sensitive data
- Jobs past midnight are entered as two bookings
- Distance and fuel are entered manually; no GPS integration yet
- Spreadsheet-based tools slow down at very large data volumes

**Natural next steps if the pilot succeeds:** automatic GPS import, edit and audit trail, maintenance reminders, stronger authentication, and migration to a full database and fleet platform.

## Documentation and files

- [`docs/`](docs/): full system documentation, user routine, maintenance and troubleshooting
- [`code/`](code/): the working application files (`Code.gs` and `Index.html`)
- [`screenshots/`](screenshots/): the app in use

This repository contains **fictional sample data only** (Truck 1 to 10, Customer 1 to 10, and so on).

## Interested in something similar?

I help operations teams turn spreadsheet pain points into simple, low-cost working prototypes.

📧 aakashb.web@gmail.com · 🔗 https://de.linkedin.com/in/aakash-balasubramanian

## Licence

© 2026 Aakash Balasubramanian. All rights reserved. Published for viewing and evaluation only; see [LICENSE](LICENSE). Contact me for permission to use or adapt.
