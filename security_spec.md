# Security Specification (Public Shared Workspace)

## Data Invariants
1. Per explicit user request, `/workspaces/public-shared` is a publicly shared workspace accessible across any browser without login.
2. All other paths remain strictly denied (`match /{document=**} { allow read, write: if false; }`).
3. Every document write enforces strict schema allowlisting (`keys().hasAll(...) && keys().hasOnly(...)`), immutable `workspaceId == 'public-shared'`, strict ID validation (`^[a-zA-Z0-9_\-]+$`, `<= 128` chars), bounded arrays (`pulledOrderNos <= 2000`, `columns <= 50`, `selectedIds <= 2000`, `sourceOrder <= 20`, `rows <= 250`), bounded strings, server timestamps (`updatedAt == request.time`), and atomic parent consistency (`existsAfter`/`getAfter`).
4. List queries on `sources` and `chunks` require `resource.data.workspaceId == workspaceId` and `workspaceId == 'public-shared'`.
