# Better-Access-Gantt-Chart
Gantt charts in Access with JavaScript

## Why Better Access Gantt Chart?

Microsoft Access includes several chart types, but one essential project management visualization is missing: the Gantt chart. This project aims to fill that gap.

Many JavaScript libraries provide Gantt chart functionality, including several high-quality open-source options. In this project, we use [Frappe Gantt](https://github.com/frappe/gantt), an open-source JavaScript library.

Project tasks are stored in a Microsoft Access table. The application automatically generates a Gantt chart using Frappe Gantt and displays it within the built-in Edge Browser Control.

The chart is fully interactive. Changes made directly in the Gantt view are automatically synchronized back to the underlying Access task table.

## Features
* Interactive Gatt charts directly within Microsof Access
* Powered by the open-source Frappe Gantt library
* Two-way snchronization between the chart an Access tables
* Native integration with the Microsoft Edge Browser Control
* Fully VBA-based implementation
* Easy integration into existing Acess applications
* No extenal server or cloud service required

## Want to see it in action?
1. Download the [latest release](https://github.com/team-moeller/better-access-gantt-chart/releases/latest)
2. Extract the files to a trusted local folder
3. Run the database
4. Push the button: "Create Gantt Chart"

## How do I integrate the Gantt chart into my own database?
**1. Import the Required Class Modules**

First, the class module "cls_Better_Access_Gantt_Chart" and all related class modules whose names begin with "cls_Gantt_" must be imported from the demo database into your Access database.

**2. Add an Edge Browser Control to a Form**

The second step is to add an edge browser control to display the chart on a form. Assign a meaningful name to the control. This is required later in the VBA code. I like to use the name "ctlEdgeBrowser" for this.

**3. Add VBA Code to Generate the Gantt Chart**

Add a button that triggers the chart generation process. In the click event, paste the following code:

```vba
Dim myGantt As cls_Better_Access_Gantt_Chart  
Set myGantt = New cls_Better_Access_Gantt_Chart
Set myGantt.Control = Me.ctlEdgeBrowser
' Add chart properties.
' The code in frm_Demo demonstrates the available features and provides practical examples.
myGantt.ShowGanttChart  
```
