These tests are used by the framework to test itself. 

The testFluent is assigned a boolean value to its TestValue property. This value is then checked using Should.Be.EqualTo() which returns a boolean. The returned boolean for the testFluent is then assigned to the non-test Fluent's TestValue property. Finally this testValue is checked using the ShouldNot.Be.EqualTo():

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

I've also rewritten these tests to use the new IFluentOf interface. This was mostly done to provide additional testing documentation to tests using the IFluentOf interface:

    Private Sub MetaTests2()
        Dim Fluent As IFluent
        Dim Value As IFluentOf
        Dim testResult As Boolean
        
        Set Fluent = New cFluent
        Set Value = New cFluent
        
        Fluent.TestValue = True
        testResult = Fluent.Should.Be.EqualTo(True)
        Debug.Assert Value.Of(testResult).Should.Be.EqualTo(True)
        Debug.Assert Value.Of(testResult).ShouldNot.Be.EqualTo(False)
        
        Fluent.TestValue = True
        testResult = Fluent.Should.Be.EqualTo(False)
        Debug.Assert Value.Of(testResult).Should.Be.EqualTo(False)
        Debug.Assert Value.Of(testResult).ShouldNot.Be.EqualTo(True)
    
        Fluent.TestValue = False
        testResult = Fluent.Should.Be.EqualTo(True)
        Debug.Assert Value.Of(testResult).Should.Be.EqualTo(False)
        Debug.Assert Value.Of(testResult).ShouldNot.Be.EqualTo(True)
        
        Fluent.TestValue = False
        testResult = Fluent.Should.Be.EqualTo(False)
        Debug.Assert Value.Of(testResult).Should.Be.EqualTo(True)
        Debug.Assert Value.Of(testResult).ShouldNot.Be.EqualTo(False)
    End Sub

These are the MetaTests located in the mTests module.  The tests are listed here for convenience