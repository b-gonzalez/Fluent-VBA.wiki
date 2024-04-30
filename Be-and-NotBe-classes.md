The cBe and cNotBe classes both implement the IBe interface. I will provide a breakdown of the methods in each interface below. If the methods pass the test, they will return true. Otherwise they will return false. The value returned may be negated if the cNotBe object was used.

## Alphabetic()

Checks to see if the test value is alphabetic.

## Alphanumeric()

Checks to see if the test value is alphanumeric.

## Between()

Checks to see if the test value is between two testing inputs (lowerVal, higherVal) provided to the method.

## Erroneous()

Checks to see if the test value evaluates to an error

## EqualTo()

Checks to see if the test value is equal to the value provided in the method. Checks for strict equality by default. Truthyness can be checked for by the function by using the ApproximatelyEqual property in the cMeta object. 

## GreaterThan()

Checks to see if the testValue is greater than the value provided to the method.

## GreaterThanOrEqualTo()

Checks to see if the test value is greater than or equal to the value provided to the method.

## IdneticalTo()

Checks to see if the data structure provided as a test value is identical to the data structure provided as the test input.

For IdenticalTo to evaluate to true, the data structure type, the data structure elements, and the order of those elements must all match.

## InDataStructure()

Checks to see if the test value is located in a data structure provided to this method. The current data structures I've confirmed are supported (and have written tests for) include:

1. Arrays: jagged arrays, single dimensional, two dimensional and three-dimensional. More dimensions may be supported but three dimensions were as far as I tested. 
2. Collections
3. Dictionaries
4. Arraylist

Under the hood, InDataStructure uses a helper method that checks whether the DataStructure parameter provided is iterable. If the iteration attempt does not raises any errors, then the method return true. Otherwise it returns false. Future version of Fluent VBA may incorporate tests for different data structures.

In data structure can also search for the test value in nested data structures. It can use recursive or iterative methods to check for a value in nested data structures. It uses recursive by default but it can be changed to use an iterative function. This can be done by setting the optional method parameter in the function to the value `flItertive`

**Note:** For the dictionary object, InDataStructure checks the `items` property by default. If you need to check for the keys, explicitly reference the `keys` property when the dictionary is provided to InDataStructure.

## LessThan()

Checks to see if the test value is less than the value provided to the method.

## LessThanOrEqualTo()

Checks to see if the test value is less than or equal to the value provided to the method.

## Numeric

Check to see if the test value is numeric.

## OneOf()

Checks to see if the test value is one a list of values provided to provided to the parameter array. It supports checking for both values and objects simultaneously.

## Something()

Checks to see if an object is not nothing. Using this method or more natural than using VBA's double negative `Not object is Nothing` pattern
