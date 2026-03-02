
Attribute VB_Name = "DashboardModule"

Sub RefreshDashboard()
    Call CalculateMetrics
    MsgBox "Dashboard Refreshed Successfully!", vbInformation
End Sub

Sub CalculateMetrics()
    Sheets("Summary").Calculate
End Sub
