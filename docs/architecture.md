## System Architecture

```mermaid
flowchart LR;
    A[OLAP / Sales Data] --> B[Flattened Data Tables];
    B --> C[Excel Interface];
    C --> D[VBA Redistribution Engine (current)];
    D --> E[Transfer Recommendations];
    E --> F[CSV / Excel Output for Ops];

    C -. future .-> F[Python Calculation Engine];
    F -. future .-> E;
```