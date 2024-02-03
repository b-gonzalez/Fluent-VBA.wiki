The Test object is an object meant to store attributes from each unit test that a fluent object executes. It has four properties: ActualValue, ExpectedValue, FluentPath, and Result

## TestingValue

A variant property containing the testing value that was used within a test.

## TestingInput

A variant property containing the testing input that was used with a testing method.

**Note**: Most tests have one testing input. But some have none (e.g. [Something](https://github.com/b-gonzalez/Fluent-VBA/wiki/Be-and-NotBe-objects#something)) and some have more than one e.g. ([Between](https://github.com/b-gonzalez/Fluent-VBA/wiki/Be-and-NotBe-objects#between))

## LowerVal

A double type property that is a type of testing input. It will only have a value when used with methods that require a lowerValue and a higherValue e.g. Between, LengthBetween, etc.

## HigherVal

A double type property that is a type of testing input. It will only have a value when used with methods that require a lowerValue and a higherValue e.g. Between, LengthBetween, etc.

## FluentPath

A string property containing the value for the fluent path that was used within a test.

## Result

A boolean property containing the value for the result of the test.

## Function name

A string property that holds the name of the function that was used in the fluent path.