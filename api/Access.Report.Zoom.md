---
title: Report.Zoom property (Access)
description: Read or set the runtime zoom percentage of an Access report in Report View through its Properties collection.
api_name:
- Access.Report.Zoom
ms.date: 12/16/2026
ms.localizationpriority: medium
---

# Report.Zoom property (Access)

Gets or sets the on-screen magnification of an open report in Report View as a percentage. Read/write **Long**.

## Syntax

_expression_.**Properties("Zoom").Value**

_expression_ A variable that represents a **[Report](Access.Report.md)** object.

## Remarks

Access this runtime property through the report's **[Properties](Access.Report.Properties.md)** collection.

The value is a percentage from 10 through 1000. For example, `150` represents 150% magnification. Set the value to `100` to restore normal magnification.

Use **[DoCmd.OpenReport](Access.DoCmd.OpenReport.md)** with **acViewReport** to open the report in Report View. If you omit the view argument, **OpenReport** uses **acViewNormal**, which prints the report instead.

Zoom changes the displayed size without changing the underlying report design. The runtime zoom value isn't saved with the report design. Reapply the setting after opening the report when a particular magnification is required.

## Example

The following example sets a report named **rptSales** that is already open in Report View to 150% magnification and prints its zoom percentage in the Immediate window.

```vb
With Reports("rptSales")
    .Properties("Zoom").Value = 150
    Debug.Print .Properties("Zoom").Value
End With
```

## See also

- [Zoom forms, tables, and reports by using VBA in Access](../access/Concepts/Forms-Design/zoom-forms-tables-and-reports.md)
- [Form.Zoom property](Access.Form.Zoom.md)

[!include[Support and feedback](~/includes/feedback-boilerplate.md)]
