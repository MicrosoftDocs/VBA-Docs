---
title: Zoom forms, tables, and reports by using VBA in Access
description: Use VBA to read and set runtime zoom for Access forms, table datasheets, and reports in Report View.
ms.date: 12/16/2026
ms.localizationpriority: medium
---

# Zoom forms, tables, and reports by using VBA in Access

Use Visual Basic for Applications (VBA) to change the on-screen magnification of forms, including continuous forms and popup forms, table datasheets, and reports in Report View. Zoom changes the displayed size without changing the underlying design.

The runtime **Zoom** property is accessed through an open object's **Properties** collection. Set its value to a percentage from 10 through 1000, or read its value to get the current percentage. For example, `150` represents 150% magnification.

The examples in this article require existing objects named **frmCustomers**, **Customers**, and **rptSales**. Replace these names with the names of objects in your database. Place the public procedures in a standard module.

## Zoom a form

Use the [OpenForm](../../../api/Access.DoCmd.OpenForm.md) method to open the form, and then set its [Zoom](../../../api/Access.Form.Zoom.md) property through the **Properties** collection.

```vb
Public Sub OpenCustomersAt150Percent()
    DoCmd.OpenForm "frmCustomers", acNormal
    With Forms("frmCustomers")
        .Properties("Zoom").Value = 150
        Debug.Print "Form zoom: " & .Properties("Zoom").Value & "%"
    End With
End Sub
```

To let users change zoom from a button on the form, add a command button named **cmdZoom150**. Set its **On Click** property to **[Event Procedure]**, and add the following procedure to the form's module.

```vb
Private Sub cmdZoom150_Click()
    Me.Properties("Zoom").Value = 150
End Sub
```

## Zoom a table datasheet

Open the table in Datasheet View and select it before using [Screen.ActiveDatasheet](../../../api/Access.Screen.ActiveDatasheet.md). This property returns a **Form** object representing the datasheet that currently has the focus.

```vb
Public Sub OpenCustomersTableAt125Percent()
    Dim datasheet As Access.Form

    DoCmd.OpenTable "Customers", acViewNormal
    DoCmd.SelectObject acTable, "Customers", False
    Set datasheet = Screen.ActiveDatasheet
    datasheet.Properties("Zoom").Value = 125
    Debug.Print "Table zoom: " & datasheet.Properties("Zoom").Value & "%"
End Sub
```

The zoom setting applies to the open datasheet, not to a DAO **TableDef** property. Explicitly selecting the table ensures that **Screen.ActiveDatasheet** refers to the intended datasheet.

> [!NOTE]
> Access raises error 2484 if you refer to **Screen.ActiveDatasheet** when no datasheet is active. If you adapt this example to use an already open datasheet, handle that error. For an error-handling example, see [Screen.ActiveDatasheet](../../../api/Access.Screen.ActiveDatasheet.md).

## Zoom a report

Use the [OpenReport](../../../api/Access.DoCmd.OpenReport.md) method with **acViewReport**, and then set the report's [Zoom](../../../api/Access.Report.Zoom.md) property through the **Properties** collection.

```vb
Public Sub OpenSalesReportAt150Percent()
    DoCmd.OpenReport "rptSales", acViewReport
    With Reports("rptSales")
        .Properties("Zoom").Value = 150
        Debug.Print "Report zoom: " & .Properties("Zoom").Value & "%"
    End With
End Sub
```

> [!IMPORTANT]
> Specify **acViewReport** explicitly to open the report in Report View. If you omit the view argument, **OpenReport** uses **acViewNormal**, which prints the report instead.

## Restore zoom to 100%

Set **Zoom** to `100` to restore normal magnification. Use the statements appropriate to the objects that are open.

```vb
Forms("frmCustomers").Properties("Zoom").Value = 100
Reports("rptSales").Properties("Zoom").Value = 100
```

For a table datasheet, make sure the intended datasheet has the focus before running the following statement.

```vb
Screen.ActiveDatasheet.Properties("Zoom").Value = 100
```

The runtime zoom value isn't saved with the form, table, or report design. Reapply the setting after opening an object when your application requires a particular magnification.

## See also

- [Form.Zoom property](../../../api/Access.Form.Zoom.md)
- [Report.Zoom property](../../../api/Access.Report.Zoom.md)
- [Screen.ActiveDatasheet property](../../../api/Access.Screen.ActiveDatasheet.md)

[!include[Support and feedback](~/includes/feedback-boilerplate.md)]
