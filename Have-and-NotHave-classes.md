The cHave and cHave classes both implement the IHave interface. I will provide a breakdown of the methods in each interface below. If the methods pass the test, they will return true. Otherwise they will return false. The value returned may be negated if the cNotHave object was used.

## ErrorDescriptionOf()

Checks to see if the error provided as a test value matches the description provided as a parameter to the function.

## ErrorNumberOf()

Checks to see if the error provided as a test value matches the number provided as a parameter to the function.

## ExactSameElementsAs()

Checks to see if the data structure provided in the testing value has the exact same elements as the data structure provided in the testing input

For ExactSameElementsAs to evaluate to true, both data structures much have the same elements in the same order.

## LengthBetween()

Checks to see if the test value has a length between two values provided to the method. Internally, `LengthBetween()` uses both the `MinLengthOf()` and `MaxLengthOf()` methods to accomplish this.

## LengthOf()

Checks to see whether the test value has a length that's equal to the value provided to the method.

## MaxLengthOf()

Checks to see whether the test value has a length that's less than the value provided to the method.

## MinLengthOf()

Checks to see whether the test value has a length that's greater than the value provided to the method.

## SameElementsAs() 

Checks to see if the data structure provided in the testing value has the same elements as the data structure provided in the testing input

For SameElementsAs to evaluate to true, both data structures much have the same elements.

## SameTypeAs() 
    
Check to see if the testing value has the same type as the testing input.

## SameUniqueElementsAs() 

Checks to see if the Testing Value has the same unique elements as the testing inputs

For SameUniqueElementsAs to evaluate to true, the testing input must have at least one corresponding element for each unique element that is in the testing value.