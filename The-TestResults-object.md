The TestResults object contains a few methods and three user-defined events. 

In addition to a constructor, it implements a CheckTest method and a NewEnum method.

And the events that it implements are called TestCompleted, TestPassed, and TestFailed.

## CheckTest method

The CheckTest method takes one parameter called TestResult which is a TestResult object. You can read more about TestResult objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-TestResult-object)

The TestResult object is added to a private collection within the TestResults object.

The CheckTest method always raises the TestCompleted event. The TestPassed and TestFailed method will be raised conditionally based on the value of TestResult's Result prpoerty.

If Result is true, the TestPassed user-defined event is raised. Otherwise, the TestFailed user-defined event is raised.

#Item property

The TestResults object has an item property. This Property returns TestResult objects if provided with an index (one-index based). While this property can be referenced explicitly, the Item property implements the `Attribute Item.VB_UserMemId = 0` directive. So it does not need to be referenced explicitly since it is the default member. You can see that in the examples below:

```vba
Option Explicit

Sub subby1()
    Dim fluent As cFluent
    Dim tr As cTestResult
    Dim i As Long
    
    Set fluent = New cFluent
    
    fluent.TestValue = 10
    
    fluent.Should.Be.EqualTo 10
    fluent.Should.Be.GreaterThan 9
    
    'Iterate through TestResult objects using for loop with explicit Items property
    
    With fluent.Meta.TestResults
        For i = 1 To .Count
            Debug.Assert .Item(i).Result
        Next i
    End With

    'Iterate through TestResult objects using for loop with using Items property as default member
    
    With fluent.Meta.TestResults
        For i = 1 To .Count
            Debug.Assert .Result
        Next i
    End With
End Sub
```

## NewEnum

The NewEnum method is used to enable custom iteration of the TestResult objects held by TestResults. In order for this to work, this required manually exporting the .cls file, applying the `Attribute NewEnum.VB_UserMemId = -4` directive, and reimporting the file to the VBA project. With this attribute working, code can now be written like in the example below:

```vba
Option Explicit

Sub subby2()
    Dim fluent As cFluent
    Dim tr As cTestResult
    Dim i As Long
    
    Set fluent = New cFluent
    
    fluent.TestValue = 10
    
    fluent.Should.Be.EqualTo 10
    fluent.Should.Be.GreaterThan 9

    'Iterate through tests using for each loop
    
    For Each tr In fluent.Meta.TestResults
        Debug.Assert tr.Result
    Next tr
End Sub
```

The TestResults object is accessible through the Meta object's getTestResults method. Once you assign this object to a variable that's declared with WithEvents, you can listen to the events in the TestResults object. You can see an example of how the to use these user-defined events using the UserDefinedEventExample in mTests. This creates an instance of the zUDE class which implements and raises these user-defined events.