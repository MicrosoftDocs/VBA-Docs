---
title: Form.Zoom property (Access)
description: Read or set the runtime zoom percentage of an open Access form or table datasheet through its Properties collection.
api_name:
- Access.Form.Zoom
ms.date: 12/16/2026
ms.localizationpriority: medium
---

# Form.Zoom property (Access)

Gets or sets the on-screen magnification of an open form or table datasheet as a percentage. Read/write **Long**.

## Syntax

_expression_.**Properties("Zoom").Value**

_expression_ A variable that represents a **[Form](Access.Form.md)** object.

## Remarks

Access this runtime property through the form's **[Properties](Access.Form.Properties.md)** collection.

The value is a percentage from 10 through 1000. For example, `150` represents 150% magnification. Set the value to `100` to restore normal magnification.

Zoom changes the displayed size without changing the underlying form or table design. Forms supported by this feature include continuous forms and popup forms.

For a table open in Datasheet View, use **[Screen.ActiveDatasheet](Access.Screen.ActiveDatasheet.md)** to obtain the **Form** object that represents the active datasheet. The setting applies to the open datasheet, not to a DAO **TableDef** property. Make sure the intended datasheet has the focus. Access raises an error if no datasheet is active.

The runtime zoom value isn't saved with the form or table design. Reapply the setting after opening the object when a particular magnification is required.

## Example

The following example sets an open form named **frmCustomers** to 150% magnification and prints its zoom percentage in the Immediate window.

```vb
With Forms("frmCustomers")
    .Properties("Zoom").Value = 150
    Debug.Print .Properties("Zoom").Value
End With
```

## See also

- [Zoom forms, tables, and reports by using VBA in Access](../access/Concepts/Forms-Design/zoom-forms-tables-and-reports.md)
- [Report.Zoom property](Access.Report.Zoom.md)
- [Screen.ActiveDatasheet property](Access.Screen.ActiveDatasheet.md)

[!include[Support and feedback](~/includes/feedback-boilerplate.md)]
