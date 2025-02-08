The TestingFunctionsInfo class is used to store attributes from each testing function that is called in the API. It can be used as a custom iterable with the TestingFunctionsInfos class. It has several properties that I discuss below:

## Count

A long property that returns a count that corresponds to the number of times each testing function was called.

## Passed

A long property that returns a count that corresponds to the number of times each testing function returned `True`.

## Failed

A long property that returns a count that corresponds to the number of times each testing function returned `False`.

## Unexpected

A long property that returns a count that corresponds to the number of times each testing function returned `Null` or `Empty`.

## Name

A string property that returns the name of the testing function.