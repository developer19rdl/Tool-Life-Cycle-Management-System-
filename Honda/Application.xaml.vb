Class Application

    Protected Overrides Sub OnStartup(e As StartupEventArgs)
        MyBase.OnStartup(e)
        AddHandler AppDomain.CurrentDomain.ProcessExit, AddressOf OnProcessExit
    End Sub

    Protected Overrides Sub OnExit(e As ExitEventArgs)
        BackendManager.StopRfidBackend()
        MyBase.OnExit(e)
    End Sub

    Private Shared Sub OnProcessExit(sender As Object, e As EventArgs)
        BackendManager.StopRfidBackend()
    End Sub

End Class
