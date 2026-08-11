Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports LiveChartsCore
Imports LiveChartsCore.SkiaSharpView
Imports LiveChartsCore.SkiaSharpView.Painting
Imports SkiaSharp

Public Class InventoryAuditDashboardViewModel
    Implements INotifyPropertyChanged

    Public Event PropertyChanged As PropertyChangedEventHandler Implements INotifyPropertyChanged.PropertyChanged

    Private Sub OnPropertyChanged(propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

    ' --- Summary KPI Metrics ---
    Private _totalAuditableCount As Integer = 0
    Public Property TotalAuditableCount As Integer
        Get
            Return _totalAuditableCount
        End Get
        Set(value As Integer)
            _totalAuditableCount = value
            OnPropertyChanged(NameOf(TotalAuditableCount))
        End Set
    End Property

    Private _availableCount As Integer = 0
    Public Property AvailableCount As Integer
        Get
            Return _availableCount
        End Get
        Set(value As Integer)
            _availableCount = value
            OnPropertyChanged(NameOf(AvailableCount))
        End Set
    End Property

    Private _notAvailableCount As Integer = 0
    Public Property NotAvailableCount As Integer
        Get
            Return _notAvailableCount
        End Get
        Set(value As Integer)
            _notAvailableCount = value
            OnPropertyChanged(NameOf(NotAvailableCount))
        End Set
    End Property

    Private _pendingCount As Integer = 0
    Public Property PendingCount As Integer
        Get
            Return _pendingCount
        End Get
        Set(value As Integer)
            _pendingCount = value
            OnPropertyChanged(NameOf(PendingCount))
        End Set
    End Property

    Private _highRiskMissingCalibratedCount As Integer = 0
    Public Property HighRiskMissingCalibratedCount As Integer
        Get
            Return _highRiskMissingCalibratedCount
        End Get
        Set(value As Integer)
            _highRiskMissingCalibratedCount = value
            OnPropertyChanged(NameOf(HighRiskMissingCalibratedCount))
        End Set
    End Property

    Private _completionRatePercent As Double = 0.0
    Public Property CompletionRatePercent As Double
        Get
            Return _completionRatePercent
        End Get
        Set(value As Double)
            _completionRatePercent = value
            OnPropertyChanged(NameOf(CompletionRatePercent))
        End Set
    End Property

    ' --- Charts: Overall Status Donut Chart ---
    Private _statusPieSeries As ISeries()
    Public Property StatusPieSeries As ISeries()
        Get
            Return _statusPieSeries
        End Get
        Set(value As ISeries())
            _statusPieSeries = value
            OnPropertyChanged(NameOf(StatusPieSeries))
        End Set
    End Property

    ' --- Charts: Monthly Audit Trend Line Chart ---
    Private _monthlyTrendSeries As ISeries()
    Public Property MonthlyTrendSeries As ISeries()
        Get
            Return _monthlyTrendSeries
        End Get
        Set(value As ISeries())
            _monthlyTrendSeries = value
            OnPropertyChanged(NameOf(MonthlyTrendSeries))
        End Set
    End Property

    Private _monthlyTrendXAxes As Axis()
    Public Property MonthlyTrendXAxes As Axis()
        Get
            Return _monthlyTrendXAxes
        End Get
        Set(value As Axis())
            _monthlyTrendXAxes = value
            OnPropertyChanged(NameOf(MonthlyTrendXAxes))
        End Set
    End Property

    Private _monthlyTrendYAxes As Axis() = {
        New Axis With {
            .MinStep = 1,
            .MinLimit = 0
        }
    }
    Public Property MonthlyTrendYAxes As Axis()
        Get
            Return _monthlyTrendYAxes
        End Get
        Set(value As Axis())
            _monthlyTrendYAxes = value
            OnPropertyChanged(NameOf(MonthlyTrendYAxes))
        End Set
    End Property

    ' --- Charts: Department Wise Stacked Bar Chart ---
    Private _departmentSeries As ISeries()
    Public Property DepartmentSeries As ISeries()
        Get
            Return _departmentSeries
        End Get
        Set(value As ISeries())
            _departmentSeries = value
            OnPropertyChanged(NameOf(DepartmentSeries))
        End Set
    End Property

    Private _departmentXAxes As Axis() = {
        New Axis With {
            .MinStep = 1,
            .MinLimit = 0
        }
    }
    Public Property DepartmentXAxes As Axis()
        Get
            Return _departmentXAxes
        End Get
        Set(value As Axis())
            _departmentXAxes = value
            OnPropertyChanged(NameOf(DepartmentXAxes))
        End Set
    End Property

    Private _departmentYAxes As Axis()
    Public Property DepartmentYAxes As Axis()
        Get
            Return _departmentYAxes
        End Get
        Set(value As Axis())
            _departmentYAxes = value
            OnPropertyChanged(NameOf(DepartmentYAxes))
        End Set
    End Property

    ' --- Charts: Gauge Type Audit Row Bar Chart ---
    Private _gaugeTypeSeries As ISeries()
    Public Property GaugeTypeSeries As ISeries()
        Get
            Return _gaugeTypeSeries
        End Get
        Set(value As ISeries())
            _gaugeTypeSeries = value
            OnPropertyChanged(NameOf(GaugeTypeSeries))
        End Set
    End Property

    Private _gaugeTypeXAxes As Axis() = {
        New Axis With {
            .MinStep = 1,
            .MinLimit = 0
        }
    }
    Public Property GaugeTypeXAxes As Axis()
        Get
            Return _gaugeTypeXAxes
        End Get
        Set(value As Axis())
            _gaugeTypeXAxes = value
            OnPropertyChanged(NameOf(GaugeTypeXAxes))
        End Set
    End Property

    Private _gaugeTypeYAxes As Axis()
    Public Property GaugeTypeYAxes As Axis()
        Get
            Return _gaugeTypeYAxes
        End Get
        Set(value As Axis())
            _gaugeTypeYAxes = value
            OnPropertyChanged(NameOf(GaugeTypeYAxes))
        End Set
    End Property

    ' --- Details Collections ---
    Private _missingCalibratedTools As New ObservableCollection(Of MissingCalibratedToolItem)()
    Public Property MissingCalibratedTools As ObservableCollection(Of MissingCalibratedToolItem)
        Get
            Return _missingCalibratedTools
        End Get
        Set(value As ObservableCollection(Of MissingCalibratedToolItem))
            _missingCalibratedTools = value
            OnPropertyChanged(NameOf(MissingCalibratedTools))
        End Set
    End Property

    Private _departmentSummaryList As New ObservableCollection(Of DepartmentAuditSummaryItem)()
    Public Property DepartmentSummaryList As ObservableCollection(Of DepartmentAuditSummaryItem)
        Get
            Return _departmentSummaryList
        End Get
        Set(value As ObservableCollection(Of DepartmentAuditSummaryItem))
            _departmentSummaryList = value
            OnPropertyChanged(NameOf(DepartmentSummaryList))
        End Set
    End Property

    Private _gaugeTypeSummaryList As New ObservableCollection(Of GaugeTypeAuditSummaryItem)()
    Public Property GaugeTypeSummaryList As ObservableCollection(Of GaugeTypeAuditSummaryItem)
        Get
            Return _gaugeTypeSummaryList
        End Get
        Set(value As ObservableCollection(Of GaugeTypeAuditSummaryItem))
            _gaugeTypeSummaryList = value
            OnPropertyChanged(NameOf(GaugeTypeSummaryList))
        End Set
    End Property

    Public Sub New()
        StatusPieSeries = Array.Empty(Of ISeries)()
        MonthlyTrendSeries = Array.Empty(Of ISeries)()
        MonthlyTrendXAxes = {New Axis With {.TextSize = 11}}
        DepartmentSeries = Array.Empty(Of ISeries)()
        DepartmentYAxes = {New Axis With {.TextSize = 11}}
        GaugeTypeSeries = Array.Empty(Of ISeries)()
        GaugeTypeYAxes = {New Axis With {.TextSize = 11}}
    End Sub

End Class

Public Class MissingCalibratedToolItem
    Public Property ControlNo As String
    Public Property InstrumentName As String
    Public Property Department As String
    Public Property CycleName As String
    Public Property CalibratedDate As String
    Public Property DueDate As String
    Public Property Status As String
End Class

Public Class DepartmentAuditSummaryItem
    Public Property DepartmentName As String
    Public Property TotalCount As Integer
    Public Property AvailableCount As Integer
    Public Property NotAvailableCount As Integer
    Public Property PendingCount As Integer
    Public Property CompletionRate As String
End Class

Public Class GaugeTypeAuditSummaryItem
    Public Property GaugeTypeName As String
    Public Property TotalCount As Integer
    Public Property AvailableCount As Integer
    Public Property NotAvailableCount As Integer
    Public Property CompletionRate As String
End Class
