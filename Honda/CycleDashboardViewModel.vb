Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports LiveChartsCore
Imports LiveChartsCore.SkiaSharpView
Imports LiveChartsCore.SkiaSharpView.Painting
Imports SkiaSharp

Public Class CycleDashboardViewModel
    Implements INotifyPropertyChanged

    Public Event PropertyChanged As PropertyChangedEventHandler Implements INotifyPropertyChanged.PropertyChanged

    Private Sub OnPropertyChanged(propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

    ' --- Department Interchange Performance ---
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
            .MinLimit = 0,
            .TextSize = 11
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

    ' --- Issue Status (Pie Chart) ---
    Private _issuePieSeries As ISeries()
    Public Property IssuePieSeries As ISeries()
        Get
            Return _issuePieSeries
        End Get
        Set(value As ISeries())
            _issuePieSeries = value
            OnPropertyChanged(NameOf(IssuePieSeries))
        End Set
    End Property

    Private _issuePieTotal As Double
    Public Property IssuePieTotal As Double
        Get
            Return _issuePieTotal
        End Get
        Set(value As Double)
            _issuePieTotal = value
            OnPropertyChanged(NameOf(IssuePieTotal))
        End Set
    End Property

    ' --- Receive Status (Pie Chart) ---
    Private _receivePieSeries As ISeries()
    Public Property ReceivePieSeries As ISeries()
        Get
            Return _receivePieSeries
        End Get
        Set(value As ISeries())
            _receivePieSeries = value
            OnPropertyChanged(NameOf(ReceivePieSeries))
        End Set
    End Property

    Private _receivePieTotal As Double
    Public Property ReceivePieTotal As Double
        Get
            Return _receivePieTotal
        End Get
        Set(value As Double)
            _receivePieTotal = value
            OnPropertyChanged(NameOf(ReceivePieTotal))
        End Set
    End Property

    ' --- Daily Cycle Status (Trend Chart) ---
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

    Public Property TrendYAxes As Axis() = {
        New Axis With {
            .MinStep = 1,
            .MinLimit = 0
        }
    }

    ' --- Issue Gauge Types (Horizontal Bar Chart) ---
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

    Private _departmentDetails As New ObservableCollection(Of DepartmentDetailItem)()
    Public Property DepartmentDetails As ObservableCollection(Of DepartmentDetailItem)
        Get
            Return _departmentDetails
        End Get
        Set(value As ObservableCollection(Of DepartmentDetailItem))
            _departmentDetails = value
            OnPropertyChanged(NameOf(DepartmentDetails))
        End Set
    End Property

    Private _recentActivities As New ObservableCollection(Of RecentActivityItem)()
    Public Property RecentActivities As ObservableCollection(Of RecentActivityItem)
        Get
            Return _recentActivities
        End Get
        Set(value As ObservableCollection(Of RecentActivityItem))
            _recentActivities = value
            OnPropertyChanged(NameOf(RecentActivities))
        End Set
    End Property

    Public Sub New()
        ' Initialize with empty data to prevent null reference errors on binding
        DepartmentSeries = Array.Empty(Of ISeries)()
        DepartmentXAxes = {New Axis With {
            .MinStep = 1,
            .MinLimit = 0,
            .TextSize = 12
        }}
        
        IssuePieSeries = Array.Empty(Of ISeries)()
        ReceivePieSeries = Array.Empty(Of ISeries)()
        
        TrendSeries = Array.Empty(Of ISeries)()
        TrendXAxes = {New Axis()}
        
        GaugeTypeSeries = Array.Empty(Of ISeries)()
        GaugeTypeYAxes = {New Axis()}
    End Sub

End Class

Public Class DepartmentDetailItem
    Public Property DepartmentName As String
    
    ' Issue
    Public Property IssueOperational As Integer
    Public Property IssuedCount As Integer
    Public Property IssuePendingCount As Integer
    Public Property IssueEligible As Integer
    Public Property IssueWopWor As Integer
    
    ' Receive
    Public Property ReceiveOperational As Integer
    Public Property ReceivedCount As Integer
    Public Property ReceivePendingCount As Integer
    Public Property ReceiveWopWor As Integer
End Class

Public Class RecentActivityItem
    Public Property ToolId As String
    Public Property Description As String
    Public Property Status As String
    Public Property StatusColor As String
    Public Property DateString As String
End Class
