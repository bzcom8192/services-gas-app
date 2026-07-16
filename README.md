# services-gas-app


Sheet: `Tickets`
```csv
TicketID, Timestamp, SubmitterName, Department, Email, Tel, AssetName, Description, Location, Urgency, PhotoLink, Assignee, Status, PartUsed, PartQty, PendingVerificationTime, ClosedTime, CSATScore, UserComment
```
Sheet: `Inventory`
```csv
PartID, PartName, Quantity, ReorderPoint, Unit, LastUpdated
```
Sheet: `Technicians`
```csv
TechID, TechName, Specialization, NtfyTopic, AccountStatus
```
Sheet: `StatusHistoryLog`
```csv
LogID, TicketID, ChangedTimestamp, PreviousStatus, NewStatus, UpdatedBy, Remarks
```
Sheet: `Users`
```csv
UserID, Username, Password, FullName, Department, Email, Tel, RegisteredTimestamp
```
Sheet: `SystemConfig`
```csv
ConfigKey, ConfigValue, Description, LastUpdated
```