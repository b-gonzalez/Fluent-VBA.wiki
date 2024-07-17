The sub below includes lots of different examples on how you might use Fluent VBA.

```vba
Option Explicit

Sub aTourOfFluentVBA()
    '//To get started with VBA, you need to declare variables as IFluent or IFluent like this
    Dim fluent As IFluent
    Dim testFluent As IFluentOf
    
    '//Once you've done that, you can create new instances of them like so
    
    Set fluent = New cFluent
    Set testFluent = New cFluentOf
    
    '//You can also use the MakeFluent and MakeFluentOf functions like so
    
    Set fluent = MakeFluent
    Set testFluent = MakeFluentOf
    
    '//Those functions are required if the FluentObjects are being created in an external project.
    '//But they can be used optionally if you write your code within the fluent VBA files as well.
    '//Once you've created an instance of these files, you can get started by setting a test value.
    
    '//In Fluent objects, test values are set using the TestValue property like so
    
    fluent.TestValue = True
    
    '//In Fluent objects, once a test value is set, you can write a test. Some testing
    '//methods, like the Numeric method, do not require parameters.
    
    fluent.Should.Be.Numeric '//false
    
    '//Other testing methods, like EqualTo, do require parameters. For the methods where one parameter
    '//is required, that parameter is referred to as the testing input. You can write a test using the
    '//testing input like so:
    
    fluent.Should.Be.EqualTo (True)
    
    '//For redundancy purposes, you can also write an inverse test using the
    '//ShouldNot object like so:
    
    Debug.Assert fluent.ShouldNot.Be.EqualTo(False)
    
    '//Some methods will have multiple testing inputs like between. You can see an example below:
    
    fluent.TestValue = 10
    Debug.Assert fluent.Should.Be.Between(9, 11)
    
    '//In addition to Be objects, Fluent and FluentOf objects also have testing methods
    '//in their have and should objects. You can see an example using Have below
    
    fluent.TestValue = True
    Debug.Assert fluent.Should.Have.SameTypeAs(True)
    
    '//Unlike most unit testing frameworks, the testing methods do not just return a boolean.
    '//In addition to booleans, Fluent VBA also returns Null and Empty values.
    
    '//Null is returned when a test does not make any sense. As an example, the Something method
    '//is meant to apply to objects. It returns true if an object is an instance of a class. And
    '//it returns false if the object reference is Nothing. You can see an example below
    
    Dim col As VBA.Collection
    Set fluent.TestValue = col
    Debug.Print fluent.Should.Be.Something '//False (because col is nothing)
    
    Set col = New Collection
    Set fluent.TestValue = col
    Debug.Print fluent.Should.Be.Something '//True
    
    '//But if a non-object value is supplied, then the test returns null like in the example below:
    
    fluent.TestValue = True
    Debug.Print fluent.Should.Be.Something '//Null
    
    '//if the testing value is ommitted, then the testing methods return empty like in the example
    '//below:
    
    Set fluent = New cFluent
    Debug.Print Information.IsEmpty(fluent.Should.Be.Something) '//true
    
    '//Data structures are well supported in the library. Fluent VBA has data structure methods like
    '//InDataStructure. This method returns true if a value is in a data structure like in the example
    '//below:
    
    Set col = New Collection
    col.Add 5
    col.Add 10
    col.Add 15
    fluent.TestValue = 10
    Debug.Print fluent.Should.Be.InDataStructure(col) '//True
    
    '//Nested data structures are also supported like so:
    
    Set col = New Collection
    col.Add Array(5)
    col.Add Array(10)
    col.Add Array(15)
    fluent.TestValue = 10
    Debug.Print fluent.Should.Be.InDataStructure(col) '//True
    
    '//InDataStructure uses a recursive algorithm by default. But the user
    '//can set InDataStructure to use the iterative algorithm like so:
    
    fluent.Meta.Tests.Algorithm = flIterative
    fluent.TestValue = 10
    Debug.Print fluent.Should.Be.InDataStructure(col) '//True
    
    '//In FluentOf objects, testvalues are set using the Of method. Unlike Fluent
    '//objects, the FluentOf objects typically have their testing value provided
    '//at the same time of the test like so:
    
    Debug.Assert testFluent.Of(True).Should.Be.EqualTo(True)
    
    '//Like fluent objects, you can also provide inverse tests using the ShouldNot
    '//object
    
    Debug.Assert testFluent.Of(True).ShouldNot.Be.EqualTo(False)
    
    '//Both Fluent and FluentOf objects can be combined to create tests like so:
    
    Set fluent = New cFluent
    Set testFluent = New cFluentOf
    
    fluent.TestValue = testFluent.Of(True).Should.Be.EqualTo(True)
    Debug.Assert fluent.Should.Be.EqualTo(True)
    
    '//Once you've completed a test, you can get access to various testing attributes.
    '//Those attributes can be accessed through the Tests objects. And test objects
    '//can be accessed in the Meta property like so:
    
    ' testFluent.Meta.Tests //This code is for example purposes. It will not run.
    
    '//Tests has an item property. This item property is the default member and can be
    '//accessed using an index (one based). Once you've provided the testing index, you
    '//can access various testing attributes like so:
    
    Debug.Print testFluent.Meta.Tests(1).Result
    
    '//At this point, we can run another test using objects like so:
    
    Set col = New Collection
    col.Add Array(5)
    col.Add Array(10)
    col.Add Array(15)
    fluent.TestValue = testFluent.Of(10).Should.Be.InDataStructure(col)
    Debug.Assert fluent.Should.Be.EqualTo(True)
    
    '//We can also run the inverse of our first test like so
    
    fluent.TestValue = testFluent.Of(True).ShouldNot.Be.EqualTo(False)
    Debug.Assert fluent.Should.Be.EqualTo(True)
    
    '//Since we've now run a few tests, we can access the test objects in a few different
    '//ways. To access the last test, we can hard code the testing index like so:
    
    Debug.Print testFluent.Meta.Tests(3).Result
    
    '//Since the third test is also the last test, we can also use the test count to
    '//dynamically access it like so:
    
    Debug.Print testFluent.Meta.Tests(testFluent.Meta.Tests.Count).Result
    
    '//While that last test works, it's a bit long. We can shorten it using the With statement
    '//like so
    
    With testFluent.Meta
        Debug.Print .Tests(.Tests.Count).Result
    End With
    
    '//If you want to loop over all of the tests you can also use a for loop with the test index
    '//and test count properties like so:
    
    Dim i As Long
    
    With testFluent.Meta
        For i = 1 To .Tests.Count
            Debug.Print .Tests(i).Result
        Next i
    End With
    
    '//You could also iterate through the objects using ForEach loops like so:
    
    Dim test As ITest
    
    For Each test In testFluent.Meta.Tests
        Debug.Print test.Result
    Next test
    
    '//You could also iterate through other properties like each test's fluent path
    
    For Each test In testFluent.Meta.Tests
        Debug.Print test.FluentPath
    Next test
    
    '//In the fluent path of the second test, we can see that the collection data structure
    '//of array values has been converted to a string. This is the result of the fluent path:
    
    'Testing value: 10;
    'Testing input: Collection(Variant(5), Variant(10), Variant(15));
    'Expectation: Testing value should be in data structure Collection(Variant(5), Variant(10), Variant(15));
    'Result: True
    
    '//the functionality that converts this to a string with a library also uses supports both
    '//recurisve and iterative algorithms. These algorithms are set by the same Algorithm
    '//property that was discussed earlier.
    
    '//You can access the underlying data structure that was provided as a test input in the
    '//second test like so:
    
    Debug.Print Information.IsObject(testFluent.Meta.Tests(2).testingInput) '//true
    
    '//You can access the string version of that data structure like so:
    
    Debug.Print testFluent.Meta.Tests(2).StrTestInput
    
    '//You can also use the Printing object to output various testing information:
    
    '//The following method prints testing information to the immediate window:
    
    testFluent.Meta.Printing.PrintToImmediate
    
    '//If you wanted to see the output in an Excel spreadsheet, you could do that like so:
    
'    testFluent.Meta.Printing.PrintToSheet
    
    Debug.Print "All tests finished!"
End Sub
```