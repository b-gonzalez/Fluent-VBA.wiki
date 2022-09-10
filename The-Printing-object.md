# The cPrinting object

The printing object has various properties and methods related to printing the results of the tests. I will discuss them in detail below:

## Default printing value

The default value printed by the test is something I call the "fluent path". The fluent path is the chain of objects / methods that were invoked to reach the testing method. So if the specific path taken was something like

`Fluent.TestValue = 5`

`Fluent.Should.Be.EqualTo(5)`

Then the string returned by the FluentPath for printing will be:

`Should be Equal To 5. Acutual: 5`

## TestName property

The testName is used to give a test name to the tests. When the testName property is assigned a non-blank value, it's value is concatenated to the fluentPath that's printed. So if you had code like this:

`Value.Meta.Printing.Testname = "Result"`

`Value.Of(5).Should.Be.EqualTo(5)`

Then the string returned by the FluentPath for printing will be:

`Result Should be Equal To 5. Actual: 5`

## Category property

The category can be used to set an optional category for the tests. This can be useful if you'd like to assign a category to group various tests. Or if you'd like to provide an additional description to the tests. Or both. This value is concatenated to the Fluent Path. So if you had code like this:

`Fluent.Meta.Printing.Category = "Example 1"`

`Fluent.Meta.Printing.TestName = "Result"`

`Fluent.TestValue = 5`

`Fluent.Should.Be.EqualTo(5)`

Then the string returned by the FluentPath for printing will be:

`Example 1 - Result should be Equal To 5. Acutual: 5`

## PassedMessage

A custom string that can set to update the fluent path if a test is successful. This defaults to PASSED if it is not set by the user.

## FailedMessage

A custom string that can set to update the fluent path if a test is unsuccessful. This defaults to FAILED if it is not set by the user.

## PrintToImmediate

The PrintToImmediate prints the previously run tests in the Fluent object to the immediate Window. So if you had code like:

`Value.Of(5).Should.Be.EqualTo(5)`

`Value.Of(5).Should.Be.GreaterThan(4)`

`Value.Of(5).Should.Be.LessThanOrEqualTo(6)`

These tests would all be printed when you called the PrintToImmediate method like so:

Value.Meta.Printing.PrintToImmediate

## PrintToSheet

The PrintToSheet method works in a similar way to the PrintToImmediate method. As the name implies, the results are printed onto an Excel worksheet. The results are printed to an Excel table. The Excel table comes with conditional formatting. Tests that are successful and pass will have green conditional formatting and checkmarks. Tests that fail will have red conditional formatting and have Red Xs. You can also do any operations you would normally do be able to do on an Excel table (e.g. filtering.)  Please see the example below:

![PrintToSheetExample](https://user-images.githubusercontent.com/75147430/166119329-d45bac07-a053-45df-8bad-6e85a762a16a.PNG)

One thing to note is that the immediate window only supports 199 lines to be printed. So if you have more than 199 tests to print, you have to use the PrintToSheet method. After 199 lines, the immediate window will begin to replace the oldest lines with the newest ones.