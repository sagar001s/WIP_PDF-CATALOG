### 🧭 Use Case Diagram: Supplier Evaluation Flow

```mermaid
graph TD
    Buyer((Buyer))
    Eval[Evaluate Product Suppliers]
    Prod[Get Product Details]
    Price[Get Pricing Info]
    Inv[Check Inventory]
    Loc[Get Location Info]
    Deco[Check Decoration Capability]

    Buyer --> Eval
    Eval --> Prod
    Eval --> Price
    Eval --> Inv
    Eval --> Loc
    Eval --> Deco

```

## ✅ Class Diagram

```markdown
### 🏗 Class Diagram: Supplier Evaluation Classes
```

```mermaid
classDiagram
    class Supplier {
        +String id
        +String name
        +String location
        +float price
        +int inventory
        +boolean supportsDecoration
        +int turnaroundTime
    }

    class Evaluator {
        +List~Supplier~ suppliers
        +evaluate(): List~Supplier~
    }

    class ScoringStrategy {
        +scorePrice(price): float
        +scoreLocation(distance): float
        +scoreInventory(qty): int
        +scoreTurnaround(days): float
        +scoreDecoration(supports): int
    }

    Evaluator --> ScoringStrategy
```

## ✅ Sequence Diagram

```markdown
### 🔁 Sequence Diagram: API Interaction Flow
```
```mermaid
sequenceDiagram
    participant User
    participant Evaluator
    participant APIGateway
    participant PromoStandards

    User->>Evaluator: Request supplier evaluation
    Evaluator->>APIGateway: Fetch Product Details
    APIGateway->>PromoStandards: GET /ProductDataService
    PromoStandards-->>APIGateway: Product Data
    APIGateway-->>Evaluator: Product Data

    Evaluator->>APIGateway: Fetch Pricing
    APIGateway->>PromoStandards: GET /PricingAndConfigurationService
    PromoStandards-->>APIGateway: Pricing Info
    APIGateway-->>Evaluator: Pricing Info

    Evaluator->>APIGateway: Fetch Inventory
    APIGateway->>PromoStandards: GET /InventoryService
    PromoStandards-->>APIGateway: Inventory Data
    APIGateway-->>Evaluator: Inventory Data

    Evaluator->>APIGateway: Fetch Decoration Info
    APIGateway->>PromoStandards: GET /ProductDecorationService
    PromoStandards-->>APIGateway: Decoration Info
    APIGateway-->>Evaluator: Decoration Info

    Evaluator->>APIGateway: Fetch Location Info
    APIGateway->>PromoStandards: GET /ProductDataService
    PromoStandards-->>APIGateway: Location Info
    APIGateway-->>Evaluator: Location Info

    Evaluator-->>User: Return Ranked Suppliers

```

## ✅ Component Diagram

```markdown
### ⚙️ Component Diagram: System Architecture
```
```mermaid
graph LR
    UI[User Interface]
    API[Supplier Evaluation API]
    Logic[Scoring Engine & Logic]
    RESTClient[PromoStandards REST Client]
    Cache[Cache / Retry Mechanism]
    PSAPI[PromoStandards RESTful API]

    UI --> API
    API --> Logic
    Logic --> RESTClient
    RESTClient --> Cache
    RESTClient --> PSAPI

```