There are some things related to the project design that I'd like to discuss. So I thought I'd create a page to put them here:

## Using Debug.Assert with the testing methods

Previously in order for the tests to stop on the line they fail on, they had to be used with VBA's Debug.Assert. All of the tests I've written are written to use Debug.Assert. There are now multiple ways to check if a test has failed without using Debug.Assert on each line.

You can listen to the TestFailed event in the Tests object to do this. After that's done, you would have to work through the call stack to find the line the test failed on. the zUDE class module shows examples of how to do this. You can read more about how to do that with the Tests object [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Tests-object)

Tests is also iterable. So you can iterate through Tests using either a for loop or a for each loop with a Test object. From there, you'd Debug.Assert the Result property of the cTest object. All of the main tests have been updated to use both for and for each loops for this. You can see examples of the for loop [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Tests-object#item-property) and the for each loop [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Tests-object#newenum).

## Auto-instancing objects in the API

When I was initially working on this project, I submitted [a post](https://codereview.stackexchange.com/questions/267836/a-fluent-unit-testing-framework-in-vba) detailing how it worked on StackExchange's Code Review. I received a good amount of feedback. Some of it I implemented and some I did not. I re-read the post recently to and re-read some of the suggestions. One of the things previously suggested to me was setting the predeclare ID value of the CLS files to true. This makes the classes static and provide a default instance. This can then be used with some public method the class implements to provide a new instance of the class. This approach is used to get around the fact that VBA doesn't have parameterized constructors. While it works, I think the method itself is obscure. It would be very confusing if you didn't know about it and didn't know what to look for. So I decided not to implement it in the projects. While I don't want to implement it for the reasons I listed above, it did remind me that I can use auto-instanced variables.

Auto-instanced variables are created on an as-needed basis. The constructor for those objects runs when the first line of code using the underlying object is encountered. They are useful in scenarios where objects are created conditionally. So in some scenarios they're created and in others they are not. And those are the exact type of scenario I have in this project. I have various objects (Should, Have, Be) and their negative equivalents. If I test if something Should.Be, there are various other objects I'm not creating. Some of these objects are ShouldNot, Have, NotHave, and NotBe. So in a project like this one auto-instancing could be a good design choice. The downside with auto-instanced variables is that it's impossible to check if the object is nothing. But I don't think that would be an issue for any of the classes in the project.

I don't think it's something very important that should be prioritized. But perhaps it's minor internal update I can make to the project at some point in the future.

## Implementing both EvaluteTo() and EqualTo() methods in the Fluent VBA API

On first glance one may wonder why I implemented both EvaluteTo() and EqualTo() methods in the Fluent VBA API. Aren't these methods the same? If I write

`Fluent.TestValue = 5 + 5`

Should both of the below return true?

`Fluent.Should.Be.EqualTo(10)`

`Fluent.Should.EvaluateTo(10)`

It is true that the methods may have some overlap. However, the example above is not one of those cases. By default, EqualTo() checks for strict equality. So the test above using EqualTo() would return false since the test value of 5+5 is not identical to 10. And it is not identical to 10 in the same way that 9 Or "Hello world!" are not identical to 10. What 5+5 _evaluates to_ is identical to 10. Even with the ApproximateEqual property set to true, EqualTo() still returns false if 5+5 is provided as the test value..

In addition to that, EvaluateTo() also supports the ability to check for errors. You can provide a division by zero expression as a string in the test value. And you can check to see if that evaluates to xlErrDiv0. You can't do that with EqualTo.

EqualTo() can also do things evaluate to cannot. EvaluateTo cannot handle expressions which aren't meant to be evaluated to something else. E.g. a simple expression like:

`Fluent.Should.EvaluateTo("hello world!")`

would return an error. But that would not be the case using the EqualTo() method. The EqualTo method can also alternate between strict and approximate equality using the ApproximatelyEqual property. EvaluateTo() does not support such functionality.

Factoring these differences into account, see if your usage falls better into one of the methods than the other. If there's no difference, feel free to use either method.

## Separating cFluent and cFluentOf into their own classes

**EDIT:** cFluent and cFluentOf now implement default members. So variables of this type no longer need to be declared as IFluent and IFluentOf respectively.

After some relatively difficult work, cFluent and cfluent of were separated into their own classes. Previously, there was only one main class which was cFluent. cFluent initially implemented no interface on its design. So to create a fluent object, you'd just create a new instance of cFluent. Later, it was suggested that I add new functionality to extend how the tests could be written. I ended up doing this by implementing a number of new interfaces. I forgot the exact count, but at least three new interfaces were implemented. All of these interfaces were implemented in the cFluent object. And the two that are relevant for this discussion are IFluent and IFluentOf. 

IFluent became essentially what cFluent used to be. And IFluentOf was expanded with the new functionality. Making this change internally made cFluent a bit of a mess. But externally, the benefit was fairly substantial. The user gained expanded flexibility with how the tests could be written. What change did they need to make to use this new functionality? All they needed to do was declare the same object they'd been using under a new interface.

As I noted earlier, internally cFluent was kind of a mess. I ended up needing to implement multiple interfaces to hide functionality based on the interface that was being returned. While this worked perfectly fine and there was nothing wrong with it, I do think it was difficult to maintain. In addition to that, there was an issue related to casting. Both interfaces used the same underlying object under the hood. So it was very easy to set an instance of an object under one interface. And then set that exact same instance of the object under another interface. Doing this is obviously not a good idea and could lead to unexpected results. But it was certainly possible under the previous implementation of the API.

To work around these problems, I made some changes to the API. The class that was previously cFluent was renamed to cUnit. Two new classes were added: cFluent and cFluentOf. The functionality that was previously used by the IFluent and IFluentOf interfaces in cUnit was removed. And that functionality was implemented in the cFluent and cFluentOf classes. I also removed the previous interfaces that were needed to work with cUnit.

Casting between the cFluent and cFluentOf objects is now not possible. So the data of one object can no longer be used and shared by two different interfaces. I also think that separating it out into different classes simplifies the design. While the initial implementation didn't take advantage of the simplified design, the new version now does. The current version uses cFluent and cFluentOf much like IFluent and IFluentOf were used initially.

I made an update to the internal API to add interfaces to every class where possible. So now cFluent and cFluentOf implement IFluent and IFluentOf interfaces just like cFluent did originally.

## addFluentPathNew

addFluentPathNew() is a method in the cExpressions object. It is used to create and add the FluentPath for the test.

I had to play around a lot with the design of creating and adding the FluentPath. Ultimately, I settled on a design where each of the testing methods call a method called addToDictAndFluentPath(). The testing methods provide a variety of testing information to this method. The testing information is then added to a dictionary. And the dictionary is passed to addFluentPathNew() for further processing. I think that this design is about is good as it could be. However, if I'm being honest, I'm not completely in love with addFluentPathNew()

addFluentPathNew() is very difficult to read. I'm not sure if it could be read in any meaningful type of way without debugging. The function is essentially a string builder. The complexity stems from the variety of expressions that it is able to build. The difficulty comes in merging various conditional properties that could be set by the user, are set by the FluentPath followed (e.g. should, should not, etc.), elements added to it for parsing, and other factors. So while the method is complex, I'm not sure if it could really be improved given everything that it tries to do. Perhaps it could be simplified by splitting it into smaller more simplified methods for everything that it tries to do. Perhaps that's an area I'll try to explore in the future.

## Using a four-valued logic.

Initially the testing methods in this project only supported booleans. And so it only supported a two-valued logic system. I later added the additional return types of `Null` and `Empty` (I think in that order.) My thinking when I did that was that `Null` would be used when the tests didn't make sense for some reason. (e.g. You were trying to use a testing method that expected a numeric input but you supplied an object.) And `Empty` would be used for the a specific test where the test made no sense. i.e. no testing value had been supplied. At the time I thought that these were the only two scenarios that could be encountered. I later learned that this was incorrect. As a result of this, I thought it would have been better to have had a three-valued logic system. And simply list the reason why the test was invalid in some type of property. Fixing this would involve a not insignificant amount of work. But perhaps it is something I will change in the future.

## Outstanding work remaining

Just when I thought development on this project had finished, I thought of a new client API to add. This wasn't the first time I've thought of a new client API. But I didn't feel any of the previous client API ideas that I had were good enough to warrant their development. But that changed when I thought of the `cFluentFunction` API. I instantly felt like it was a great idea and that it was something that should be added to the project.

Unforntunately, just getting this new API integrated into the existing codebase took a significant amount of work. And this work detracted from work that would have otherwise gone into developing the new API. Although I'm not sure how much that would have mattered if I'm being honest. As an example, one of the algorithms that I worked on for this new API was extremely difficult and took me a long time to complete. So I'm not sure that I would have completed it even if I had that extra time.

With this new API, I estimate that there's about one year of additional development work remaining. Unfortunately, I do not have the time to do it at the moment. But I hope to come back to this project at some point and finish the last bits of remaining development. Regardless, the `cFluent` and `cFluentOf` APIs should be completely stable, usable, and unaffected by this additional remaining work.

A bit of additional work remains outside of work related to `cFluentFunction`. But I don't think that this additional work is significant. And it should be able to be completed within the one year timeline.