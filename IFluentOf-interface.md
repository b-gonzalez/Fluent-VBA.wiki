# Using the IFluentOf interface

Using the IFluentOf interface has several advantages: 

1. It removes the need for you to assign the test value using the TestValue property. This arguably adds to the "fluency" of the tests.
2. Writing the test value in the same line as the test can make debugging easier
3. Writing the test value in the test this way can also can read more naturally for certain types of tests.

For you to be able to use this, you need to use the IFluentOf interface for the cFluent object instead of the IFluent interface. You can see an example of the difference between the two interfaces below:

    Sub FluentOfExample()
        Dim Result As IFluentOf
        Dim Result2 As IFluent

        Set Result = New cFluent
        Set Result2 = New cFluent
        Result2.TestValue = True

        Debug.Assert Result2.Should.Be.EqualTo(True) '//true
        Debug.Assert Result.Of(True).Should.Be.EqualTo(True) '//true
        Debug.Assert Result.Of(True).Should.Be.EqualTo(False) '//false
    End Sub