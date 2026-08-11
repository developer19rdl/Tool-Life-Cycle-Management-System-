Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports LiveChartsCore
Imports LiveChartsCore.SkiaSharpView
Imports LiveChartsCore.SkiaSharpView.Painting
Imports SkiaSharp

Public Class CalibrationDashboardViewModel
    Implements INotifyPropertyChanged

    Public Event PropertyChanged As PropertyChangedEventHandler Implements INotifyPropertyChanged.PropertyChanged

    Private Sub OnPropertyChanged(propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

    ' --- Summary Metrics ---
    Private _totalItemsCount As Integer = 0
    Public Property TotalItemsCount As Integer
        Get
            Return _totalItemsCount
        End Get
        Set(value As Integer)
            _totalItemsCount = value
            OnPropertyChanged(NameOf(TotalItemsCount))
        End Set
    End Property

    Private _calibratedCount As Integer = 0
    Public Property CalibratedCount As Integer
        Get
            Return _calibratedCount
        End Get
        Set(value As Integer)
            _calibratedCount = value
            OnPropertyChanged(NameOf(CalibratedCount))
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

    Private _overdueNGCount As Integer = 0
    Public Property OverdueNGCount As Integer
        Get
            Return _overdueNGCount
        End Get
        Set(value As Integer)
            _overdueNGCount = value
            OnPropertyChanged(NameOf(OverdueNGCount))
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

    ' --- Status Pie Chart ---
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

    ' --- Department Wise Calibration Bar Chart ---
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

    Private _departmentXAxes As Axis()
    Public Property DepartmentXAxes As Axis()
        Get
            Return _departmentXAxes
        End Get
        Set(value As Axis())
            _departmentXAxes = value
            OnPropertyChanged(NameOf(DepartmentXAxes))
        End Set
    End Property

    Private _departmentYAxes As Axis() = {
        New Axis With {
            .MinStep = 1,
            .MinLimit = 0
        }
    }
    Public Property DepartmentYAxes As Axis()
        Get
            Return _departmentYAxes
        End Get
        Set(value As Axis())
            _departmentYAxes = value
            OnPropertyChanged(NameOf(DepartmentYAxes))
        End Set
    End Property

    ' --- Gauge Type Wise Calibration Chart ---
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

    Private _gaugeTypeXAxes As Axis()
    Public Property GaugeTypeXAxes As Axis()
        Get
            Return _gaugeTypeXAxes
        End Get
        Set(value As Axis())
            _gaugeTypeXAxes = value
            OnPropertyChanged(NameOf(GaugeTypeXAxes))
        End Set
    End Property

    Private _gaugeTypeYAxes As Axis() = {
        New Axis With {
            .MinStep = 1,
            .MinLimit = 0
        }
    }
    Public Property GaugeTypeYAxes As Axis()
        Get
            Return _gaugeTypeYAxes
        End Get
        Set(value As Axis())
            _gaugeTypeYAxes = value
            OnPropertyChanged(NameOf(GaugeTypeYAxes))
        End Set
    End Property

    ' --- Daily Calibration Trend Graph ---
    Private _trendSeries As ISeries()
    Public Property TrendSeries As ISeries()
        Get
            Return _trendSeries
        End Get
        Set(value As ISeries())
            _trendSeries = value
            OnPropertyChanged(NameOf(TrendSeries))
        End Set
    End Property

    Private _trendXAxes As Axis()
    Public Property TrendXAxes As Axis()
        Get
            Return _trendXAxes
        End Get
        Set(value As Axis())
            _trendXAxes = value
            OnPropertyChanged(NameOf(TrendXAxes))
        End Set
    End Property

    Private _trendYAxes As Axis() = {
        New Axis With {
            .MinStep = 1,
            .MinLimit = 0
        }
    }
    Public Property TrendYAxes As Axis()
        Get
            Return _trendYAxes
        End Get
        Set(value As Axis())
            _trendYAxes = value
            OnPropertyChanged(NameOf(TrendYAxes))
        End Set
    End Property

    ' --- Details Collections ---
    Private _departmentDetails As New ObservableCollection(Of DepartmentCalibDetailItem)()
    Public Property DepartmentDetails As ObservableCollection(Of DepartmentCalibDetailItem)
        Get
            Return _departmentDetails
        End Get
        Set(value As ObservableCollection(Of DepartmentCalibDetailItem))
            _departmentDetails = value
            OnPropertyChanged(NameOf(DepartmentDetails))
        End Set
    End Property

    Private _gaugeTypeDetails As New ObservableCollection(Of GaugeTypeCalibDetailItem)()
    Public Property GaugeTypeDetails As ObservableCollection(Of GaugeTypeCalibDetailItem)
        Get
            Return _gaugeTypeDetails
        End Get
        Set(value As ObservableCollection(Of GaugeTypeCalibDetailItem))
            _gaugeTypeDetails = value
            OnPropertyChanged(NameOf(GaugeTypeDetails))
        End Set
    End Property

    Public Sub New()
        ' Initialize empty defaults
        StatusPieSeries = Array.Empty(Of ISeries)()
        DepartmentSeries = Array.Empty(Of ISeries)()
        DepartmentXAxes = {New Axis With {.TextSize = 11}}
        GaugeTypeSeries = Array.Empty(Of ISeries)()
        GaugeTypeXAxes = {New Axis With {.TextSize = 11}}
        TrendSeries = Array.Empty(Of ISeries)()
        TrendXAxes = {New Axis With {.TextSize = 11}}
    End Sub

End Class

Public Class DepartmentCalibDetailItem
    Public Property DepartmentName As String
    Public Property TotalCount As Integer
    Public Property CalibratedCount As Integer
    Public Property PendingCount As Integer
    Public Property CompletionRate As String
End Class

Public Class GaugeTypeCalibDetailItem
    Public Property GaugeTypeName As String
    Public Property TotalCount As Integer
    Public Property CalibratedCount As Integer
    Public Property PendingCount As Integer
    Public Property CompletionRate As String
End Class
