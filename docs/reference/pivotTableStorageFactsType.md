<!-- Generated from core metadata; do not edit. -->
# pivotTableStorageFactsType

## PivotTableStorageFacts

Stored pivot refresh intent, cache records and occupied report cells.

| Field | Requirement | Shape | Default |
| --- | --- | --- | --- |
| refreshOnOpen | REQUIRED | {"type":"SCALAR","scalarType":"BOOLEAN"} |  |
| cacheRecordCount | OPTIONAL | {"type":"SCALAR","scalarType":"NUMBER"} |  |
| nonBlankCellsInReportRange | REQUIRED | {"type":"SCALAR","scalarType":"NUMBER"} |  |

```json
{
  "id" : "PivotTableStorageFacts",
  "summary" : "Stored pivot refresh intent, cache records and occupied report cells.",
  "fields" : [ {
    "name" : "refreshOnOpen",
    "requirement" : "REQUIRED",
    "shape" : {
      "type" : "SCALAR",
      "scalarType" : "BOOLEAN"
    },
    "enumValues" : [ ]
  }, {
    "name" : "cacheRecordCount",
    "requirement" : "OPTIONAL",
    "shape" : {
      "type" : "SCALAR",
      "scalarType" : "NUMBER"
    },
    "enumValues" : [ ]
  }, {
    "name" : "nonBlankCellsInReportRange",
    "requirement" : "REQUIRED",
    "shape" : {
      "type" : "SCALAR",
      "scalarType" : "NUMBER"
    },
    "enumValues" : [ ]
  } ],
  "targetSelectors" : [ ]
}
```
