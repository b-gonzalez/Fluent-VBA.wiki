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


# Integrating the IFluent and IFluentOf interfaces in the cFluent class

There's potentially some discussion on whether it's a good idea or not to implement both the IFluent and IFluentOf interfaces in the way that I did in both of the classes. The main advantage of doing this is that I significantly expanded functionality with very little change required from the user. All they need to do is declare the same object under a new interface. There are potentially downsides to this approach however. While externally, the changes were simple and small, internally the changes were larger and more complex. I had to implement multiple new interfaces, new private methods, refactor other methods, and so on to integrate this new functionality. These additional changes and complexity make this project more difficult to refactor in the future. Overall, I feel that the external simplicity and productivity benefits outweigh the cons brought by the larger and more complex internal changes. I may be wrong about that, but that's how I feel anyway.