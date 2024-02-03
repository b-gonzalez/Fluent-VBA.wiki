The cHave and cHave classes both implement the IHave interface. I will provide a breakdown of the methods in each interface below. If the methods pass the test, they will return true. Otherwise they will return false. The value returned may be negated if the cNotHave object was used.

## ErrorDescriptionOf()

Checks to see if the error provided as a test value matches the description provided as a parameter to the function.

## ErrorNumberOf()

Checks to see if the error provided as a test value matches the number provided as a parameter to the function.

## LengthBetween()

Checks to see if the test value has a length between two values provided to the method. Internally, `LengthBetween()` uses both the `MinLengthOf()` and `MaxLengthOf()` methods to accomplish this.

## LengthOf()

Checks to see whether the test value has a length that's equal to the value provided to the method.

## MaxLengthOf()

Checks to see whether the test value has a length that's less than the value provided to the method.

## MinLengthOf()

Checks to see whether the test value has a length that's greater than the value provided to the method.