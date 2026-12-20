<!-- Generated from core metadata; do not edit. -->
# cellReadProjectionType

## CellReadProjection

Shared readback projection that selects which factual cell facets are included on cell-returning inspection surfaces. Facets default to VALUE when omitted by the enclosing query. The facets field publishes enumValueDocs so each facet token explains the response fields it unlocks. Catalog field descriptors publish facet-gated response fields through projectedByFacets so agents can derive the required facet directly from the machine contract. Date-like numeric cells retain type=NUMBER; TEMPORAL adds NOT_TEMPORAL, INTERPRETED or UNREPRESENTABLE without duplicating the VALUE fact.

| Field | Requirement | Shape | Default |
| --- | --- | --- | --- |
| facets | REQUIRED | {"type":"LIST","elementShape":{"type":"SCALAR","scalarType":"STRING"}} |  |

```json
{
  "id" : "CellReadProjection",
  "summary" : "Shared readback projection that selects which factual cell facets are included on cell-returning inspection surfaces. Facets default to VALUE when omitted by the enclosing query. The facets field publishes enumValueDocs so each facet token explains the response fields it unlocks. Catalog field descriptors publish facet-gated response fields through projectedByFacets so agents can derive the required facet directly from the machine contract. Date-like numeric cells retain type=NUMBER; TEMPORAL adds NOT_TEMPORAL, INTERPRETED or UNREPRESENTABLE without duplicating the VALUE fact.",
  "fields" : [ {
    "name" : "facets",
    "requirement" : "REQUIRED",
    "shape" : {
      "type" : "LIST",
      "elementShape" : {
        "type" : "SCALAR",
        "scalarType" : "STRING"
      }
    },
    "enumValues" : [ "VALUE", "STORED_VALUE", "STYLE", "FORMAT", "HYPERLINK", "COMMENT", "FORMULA", "RICH_TEXT_RUNS", "TEMPORAL" ],
    "enumValueDocs" : [ {
      "value" : "VALUE",
      "summary" : "Project the factual effective scalar in value, including formula results and blank values."
    }, {
      "value" : "STORED_VALUE",
      "summary" : "Project the stored scalar or an existing formula cache without evaluating."
    }, {
      "value" : "STYLE",
      "summary" : "Project the style report for each returned cell."
    }, {
      "value" : "FORMAT",
      "summary" : "Project displayValue using Excel's formatted display text."
    }, {
      "value" : "HYPERLINK",
      "summary" : "Project hyperlink metadata when the cell carries a hyperlink."
    }, {
      "value" : "COMMENT",
      "summary" : "Project comment metadata when the cell carries a comment."
    }, {
      "value" : "FORMULA",
      "summary" : "Project authored formula text for formula cells."
    }, {
      "value" : "RICH_TEXT_RUNS",
      "summary" : "Project rich-text runs where a text cell actually carries formatting runs."
    }, {
      "value" : "TEMPORAL",
      "summary" : "Project derived date, time, or date-time semantics for date-like numeric values."
    } ]
  } ],
  "targetSelectors" : [ ]
}
```
