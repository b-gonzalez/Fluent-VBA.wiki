A list of the various tests that document usage of the API. These are located in the mTests module and are listed here for convenience:

    Private Sub documentationTests()
        Dim Fluent As IFluent
        Dim testFluent As IFluent
        Dim testResult As Boolean
        
        Set testFluent = New cFluent
        Set Fluent = New cFluent
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.EqualTo(10)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.GreaterThan(9)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.LessThan(9)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.LessThan(11)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.GreaterThan(11)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Contain(1)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Contain(0)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Contain(10)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Contain(2)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.StartWith(1)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.StartWith(2)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.EndWith(0)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.EndWith(2)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Have.LengthOf(2)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Have.LengthOf(1)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Have.MaxLengthOf(3)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Have.MaxLengthOf(1)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Have.MinLengthOf(3)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.GreaterThanOrEqualTo(9)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.GreaterThanOrEqualTo(10)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.GreaterThanOrEqualTo(11)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.LessThanOrEqualTo(9)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.LessThanOrEqualTo(10)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.Should.Be.LessThanOrEqualTo(11)
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        '---------negative test go here------------
        
        testFluent.TestValue = True
        Fluent.TestValue = testFluent.ShouldNot.Be.EqualTo(False) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = True
        Fluent.TestValue = testFluent.ShouldNot.Be.EqualTo(True) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
    
        testFluent.TestValue = False
        Fluent.TestValue = testFluent.ShouldNot.Be.EqualTo(False) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = False
        Fluent.TestValue = testFluent.ShouldNot.Be.EqualTo(True) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.EqualTo(10) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.GreaterThan(9) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.LessThan(9) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.LessThan(11) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.GreaterThan(11) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Contain(1) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Contain(0) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Contain(10) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Contain(2) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.StartWith(1) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.StartWith(2) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.EndWith(0) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.EndWith(2) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Have.LengthOf(2) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Have.LengthOf(1) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Have.MaxLengthOf(3) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Have.MaxLengthOf(1) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Have.MinLengthOf(3) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.GreaterThanOrEqualTo(9) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.GreaterThanOrEqualTo(10) ''
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.GreaterThanOrEqualTo(11) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.LessThanOrEqualTo(9) ''
        Debug.Assert Fluent.Should.Be.EqualTo(True)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(False)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.LessThanOrEqualTo(10)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
        
        testFluent.TestValue = 10
        Fluent.TestValue = testFluent.ShouldNot.Be.LessThanOrEqualTo(11)
        Debug.Assert Fluent.Should.Be.EqualTo(False)
        Debug.Assert Fluent.ShouldNot.Be.EqualTo(True)
    End Sub