These are the MetaTests located in the mTests module. These tests are used by the framework to test itself. The testFluent is assigned a boolean value to its TestValue property. This value is then checked using Should.Be.EqualTo() which returns a boolean. The returned boolean for the testFluent is then assigned to the non-test Fluent's TestValue property. Finally this testValue is checked using the ShouldNot.Be.EqualTo(). The tests are listed here for convenience:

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