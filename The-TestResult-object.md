The TestResult object contains one method and two user-defined events. The method is called CheckResult and the events are called TestPassed and TestFailed

## CheckResult method

The method is called CheckResult. It takes two parameters: The first is a boolean parameter called result that represents whether the test succeeded or failed. 

The second is an object called TestDict which is expected to be a dictionary object. The TestDict object contains a variety of key-value pairs containing test information.

If the result boolean parameter is true, the TestPassed user-defined event is raised. Otherwise, the TestFailed user-defined event is raised. Both events have the TestDict passed as a parameter.

The TestResult object is accessible through the Meta object's getTestResult method. Once you assign this object to a variable that's declared with WithEvents, you can listed to the events in the TestResult object.