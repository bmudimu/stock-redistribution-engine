# Fairness Logic

## Problem
If allocation is purely demand-ranked, the top stores can absorb everything.
Fairness ensures distribution across eligible stores while still prioritizing demand.

## Fairness Strategy
This engine balances:
- Demand priority (who needs it most)
- Fair-share distribution (avoid starvation)
- Grade influence (A/B/C)

## Approach
### 1) Build an ordered receiver list
Receiver priority is determined by:
- demand_score
- grade_weight
- low coverage penalty/boost

### 2) Apply fairness constraint

#### Weighted fair share
- Allocate proportional to demand_score
- Apply caps per store (max share per cycle)
- Redistribute remainder iteratively

## Guardrails
- Never allocate below donor minimum stock
- Never allocate above receiver need cap
- Respect manual overrides

## Why this matters
Fairness improves adoption: store teams accept transfers when the logic feels equitable.