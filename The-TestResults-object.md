The TestResults object contains one method and three user-defined events. The method that it implements is called CheckTest. And the events that it implements are called TestCompleted, TestPassed, and TestFailed.

## CheckTest method

The CheckTest method takes two parameters: The first is a boolean parameter called Result that represents whether the test succeeded or failed. 

The second is an object called TestDict which is expected to be a dictionary object. The TestDict object contains a variety of key-value pairs containing test information.

The CheckTest method always raises the TestCompleted event. The TestPassed and TestFailed method will be raised conditionally based on the value of Result.

If Result is true, the TestPassed user-defined event is raised. Otherwise, the TestFailed user-defined event is raised. Both events have the TestDict passed as a parameter.

The TestResults object is accessible through the Meta object's getTestResults method. Once you assign this object to a variable that's declared with WithEvents, you can listen to the events in the TestResults object. You can see an example of how the to use these user-defined events using the UserDefinedEventExample in mTests. This creates an instance of the zUDE class which implements and raises these user-defined events.