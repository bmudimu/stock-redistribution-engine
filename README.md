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
 
- GetBestSender(toStore As clsStore, allSenders As Collection) As clsStore : Select the best sending store for this receiver based on style coverage, Region/proximity, available stock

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

- AllocateStock
    +-- GetBestSender
    +-- ApplyFairnessCheck
    +-- ShouldAllowDepletion
    +-- RecordAllocation
    +-- AdjustStockLevels

- GeneratePackingSummary
---
*Developed by Brian — Focused on building tools that turn operational data into smarter decisions.*