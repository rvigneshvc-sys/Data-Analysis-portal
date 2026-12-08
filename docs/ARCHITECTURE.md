# Enterprise Analytics Portal — System Architecture

```
+---------------------------------------------------------------------------------------------------+
|                                   CLIENT WORKSPACE (React 19 + Vite)                              |
|                                                                                                   |
|  +-----------------------+   +-----------------------+   +-------------------------------------+  |
|  | Zustand & React Query |   | Excel Formula Engine  |   | DuckDB-WASM + Arrow Web Worker      |  |
|  | - Filter Cascade      |   | - Lexer / AST Parser  |   | - Columnar Vector Execution         |  |
|  | - Multi-Model Views   |   | - Dependency Graph    |   | - 5M-50M Row Virtualized Windowing  |  |
|  +-----------+-----------+   +-----------+-----------+   +------------------+------------------+  |
|              |                           |                                  |                     |
|  +-----------v---------------------------v----------------------------------v------------------+  |
|  |                        PRESENTATION & INTERACTIVE ANALYTICS LAYER                           |  |
|  |  - AG Grid Virtualized Table (Column Pinning, Conditional Formatting, XLSX/CSV Export)      |  |
|  |  - Apache ECharts (Bar, Line, Pie, Heatmap, Waterfall, Treemap, Sankey)                     |  |
|  |  - Excel-Style Pivot Matrix (Expandable City -> Month -> FSN Drill-down)                    |  |
|  +----------------------------------------------+----------------------------------------------+  |
+-------------------------------------------------|-------------------------------------------------+
                                                  | HTTPS / Arrow IPC / JSON Stream (Bearer Token)
+-------------------------------------------------v-------------------------------------------------+
|                             API GATEWAY & COMPUTE SERVER (Node.js + Express)                      |
|                                                                                                   |
|  +-----------------------+   +-----------------------+   +-------------------------------------+  |
|  | Entra ID / RBAC Guard |   | Power BI DAX Builder  |   | Query Cache & Partition Streamer    |  |
|  | - MSAL / JWT Verify   |   | - SELECTCOLUMNS Gen   |   | - Columnar Projection & Pagination  |  |
|  | - Dataset Permissions |   | - INFO.TABLES() /     |   | - Redis L2 Cache / Partition Pool   |  |
|  | - Audit Log Stream    |   |   INFO.COLUMNS()      |   | - Parquet / Arrow Buffer Streaming  |  |
|  +-----------+-----------+   +-----------+-----------+   +------------------+------------------+  |
|              |                           |                                  |                     |
|  +-----------v-----------+   +-----------v-----------+   +------------------v------------------+  |
|  | Auto-Mailer Scheduler |   | Gemini AI Insight API |   | Metadata & View Store               |  |
|  | - Cron (Daily/Weekly) |   | - Server-Side GenAI   |   | - Saved Joins & Calculated Views    |  |
|  | - SMTP / Gmail / O365 |   | - NLQ -> Filter/Agg   |   | - PostgreSQL (Optional) / JSON      |  |
|  +-----------------------+   +-----------------------+   +-------------------------------------+  |
+-------------------------------------------------|-------------------------------------------------+
                                                  | OAuth2 Client Credentials (Entra ID)
+-------------------------------------------------v-------------------------------------------------+
|                         MICROSOFT POWER BI / FABRIC SEMANTIC MODELS                               |
|  [Loss Summary Model]   [Inventory Model]   [Disposal Model]   [Recovery Model]   [SR Model]      |
+---------------------------------------------------------------------------------------------------+
```
