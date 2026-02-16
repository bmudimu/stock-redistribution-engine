# Stock Redistribution Engine

A stock redistribution tool that ranks store demand and balances fairness across stores to recommend stock transfers.

This repository contains a portfolio version of an Excel/VBA-based decision engine used to automate stock movement decisions.

## Project Structure

- excel/ : Excel interface
- src/vba/ : VBA modules
- data/ : sample datasets
- docs/ : documentation and diagrams
- output/ : sample outputs

## Status

Initial portfolio version. Python migration planned.

## Guide

Orchestrates the logic using all other classes.

## KEY METHODS:
- LoadStoresAndRequests(): Populate all stores with their respective available stock and receiver requests.

- AllocateStock(): Main orchestration method — drives the allocation logic using fairness, thresholds, and batching logic.

- ApplyFairnessCheck(): Returns the maximum qty this receiver is allowed to receive fairly.

- ShouldAllowDepletion(senderQty As Integer, receiverNeed As Integer, hasOtherHighPriorityReceivers As Boolean) As Boolean: Decides if a full depletion (even if < MinTransferQty) is allowed.
 
- GetBestSender(toStore As clsStore, allSenders As Collection) As clsStore : Select the best sending store for this receiver based on: _
  style coverage, Region/proximity, available stock

- GeneratePackingSummary(): Organize allocations by [FromStore ? ToStore] and list all styles + quantities for each shipment group.


## Flow in Practice:

- Load all data into clsStore objects (stock + requests)
- Instantiate clsAllocator, pass in all stores
- Call AllocateStock(), which:
- Loops through receiver stores
- Matches sender stores
- Allocates based on logic tree
- Creates clsAllocation records
- Output allocation summary + packing slips

- LoadStoresAndRequests
- Print
- AllocateStock
    +-- GetBestSender
    +-- ApplyFairnessCheck
    +-- ShouldAllowDepletion
    +-- RecordAllocation
    +-- AdjustStockLevels
    Print
- GeneratePackingSummary

# Stock Redistribution & Allocation Engine

A Python-based optimization tool designed to automate inventory balancing across retail locations. This project represents the evolution of a legacy VBA-driven system into a scalable, data-driven analytics engineering solution.

## 🚀 The Challenge
In a multi-unit retail environment, stock is often trapped in the wrong locations. Manual redistribution is time-consuming and prone to bias. This engine solves the "Fairness vs. Need" problem by mathematically allocating available stock from over-stocked "Senders" to under-stocked "Receivers."



## 🧠 Core Logic & Features
The engine replicates and improves upon complex commercial planning logic:

* **Priority-Based Allocation:** Uses store grading (AA, A, B, etc.) to ensure high-priority locations receive stock first during shortages.
* **Proportional Fairness Check:** When demand exceeds supply, the system calculates a `fair_share` ratio:
  $$FairQty = TotalAvailable \times \left( \frac{ReceiverDemand}{TotalDemand} \right)$$
* **Intelligent Sourcing (Best Sender):** Minimizes logistics costs by identifying "Best Senders"—stores that can fulfill the highest variety of styles for a specific receiver in a single shipment.
* **Threshold Management:** Enforces `MinTransferQty` and `ShouldAllowDepletion` logic to prevent economically unviable shipments (e.g., shipping a single unit).

## 🛠 Tech Stack Evolution

| Feature | Legacy System (VBA) | Modern System (Python) |
| :--- | :--- | :--- |
| **Data Handling** | Scripting.Dictionary / Collections | **Pandas DataFrames** |
| **Processing** | Row-by-row iteration (Slow) | **Vectorized operations** (Fast) |
| **Logic** | Imperative Class Modules | **Functional & Object-Oriented** |
| **I/O** | Excel Sheets | **CSV / SQL / JSON Support** |

## 📂 Project Structure
* `/src/models.py`: Defines the `Store`, `ProductItem`, and `Request` objects.
* `/src/allocator.py`: The orchestration engine containing the fairness and allocation algorithms.
* `/data`: Sample datasets (Stock levels, Store Grades, and Demand Requests).
* `/legacy`: Original VBA source code for reference.

## 📈 Performance Improvement
By moving the logic from VBA to Python, the system achieves:
1. **Speed:** Reduced processing time for 10,000+ SKU/Store combinations from minutes to seconds.
2. **Auditability:** Generates detailed "Allocation Logs" to explain *why* a specific transfer was recommended.
3. **Scalability:** Ready to be deployed as a microservice or integrated into a cloud-based dashboard (Streamlit/PowerBI).

---
*Developed by Brian — Focused on building tools that turn operational data into smarter decisions.*