The Tests class contains properties, methods and user-defined events. 

The Tests property is not capable of implementing an interface.

# Properties and methods

## Count property

Returns the count associated with the number of Test objects

## Item property

The Tests object has an item property. This Property returns Test objects if provided with an index (one-index based). While this property can be referenced explicitly, the Item property implements the `Attribute Item.VB_UserMemId = 0` directive. So it does not need to be referenced explicitly since it is the default member. You can see that in the examples below:

```vba
Option Explicit

Sub subby1()
    Dim fluent As cFluent
    Dim i As Long
    
    Set fluent = New cFluent
    
    fluent.TestValue = 10
    
    fluent.Should.Be.EqualTo 10
    fluent.Should.Be.GreaterThan 9
    
    'Iterate through Test objects using for loop with explicit Items property
    
    With fluent.Meta
        With .Tests
            For i = 1 To .Count
                Debug.Assert .Item(i).Result
            Next i
        End With

    'Iterate through Test objects using for loop with using Items property as default member
    
        For i = 1 To .Tests.Count
            Debug.Assert .Tests(i).Result
        Next i
    End With
End Sub
```

## NewEnum property

The NewEnum method is used to enable custom iteration of the Test objects held by Tests. In order for this to work, this required manually exporting the .cls file, applying the `Attribute NewEnum.VB_UserMemId = -4` directive, and reimporting the file to the VBA project. With this attribute working, code can now be written like in the example below:

```vba
Option Explicit

Sub subby2()
    Dim fluent As cFluent
    Dim Test As cTest
    
    Set fluent = New cFluent
    
    fluent.TestValue = 10
    
    fluent.Should.Be.EqualTo 10
    fluent.Should.Be.GreaterThan 9

    'Iterate through tests using for each loop
    
    For Each tr In fluent.Meta.Tests
        Debug.Assert Test.Result
    Next tr
End Sub
```

The Test object is accessible through the Meta object's getTests method. Once you assign this object to a variable that's declared with WithEvents, you can listen to the events in the Tests object. You can see an example of how the to use these user-defined events using the UserDefinedEventExample in mTests. This creates an instance of the zUDE class which implements and raises these user-defined events.

## TestDictCounter property

This property contains a dictionary that keeps track of how many times each testing function has been run.

## CheckTest method

The CheckTest method takes one parameter called Test which is a Test object. You can read more about Test objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Test-object)

The Test object is added to a private collection within the Tests object.

The CheckTest method always raises the TestCompleted event. The TestPassed and TestFailed method will be raised conditionally based on the value of Test's  Result property.

If Result is true, the TestPassed user-defined event is raised. Otherwise, the TestFailed user-defined event is raised.

## ResetCounter method

Resets the counter associated with the testing objects to zero.

# Events

## TestCompleted

This event is always raised for every test.

## TestPassed

This event is raised if the test result is True

## TestFailed

This event is raised if the test result is False

## TestUnexpected

This event is raised if the testing value is Null.