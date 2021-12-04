These are the MetaTests located in the mTests module. They are listed here for convenience:

    Private Sub MetaTests()
        Dim Fluent As IFluent
        Dim testFluent As IFluent
        Dim testResult As Boolean
        
        Set testFluent = New cFluent
        Set Fluent = New cFluent
        
        testFluent.TestValue = True
        Fluent.TestValue = testFluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = True
        Fluent.TestValue = testFluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
    
        testFluent.TestValue = False
        Fluent.TestValue = testFluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = False
        Fluent.TestValue = testFluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
    End Sub
    
