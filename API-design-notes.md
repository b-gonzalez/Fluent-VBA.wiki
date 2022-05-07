There's a few things related to API design I'd like to discuss. So I thought I'd create a page to put them here:

## Using debug.assert within the API so it is not explicitly required by the user

In order for the tests to stop on the line they fail on, they must be used with VBA's Debug.Assert line. It's possible to put this line in each of the testing methods. This would remove the need for the user to write this line themselves. However, I avoided this because this would take the user into the class module where the test is false. I wanted to avoid hiding the internals of the API for simplicity. So that's why I didn't implement the API this way.

There are ways to get around writing Debug.Assert multiple times. One option is to put the tests an array. After that you could just iterate through that array in a loop (I documented this in some of the examples.) In addition to that, you can use the PrintToSheet() method. This will tell you whether a test passes or fails. You can also put a test (or a set of tests) within a method. And the method name can be assigned to the category property. This will further simplify where the error occurred.

## Auto-instancing objects in the API

When I was initially working on this project, I submitted a post detailing how it worked on StackExchange's Code Review. I received a good amount of feedback. Some of it I implemented and some I did not. I re-read the post recently to and re-read some of the suggestions. One of the things previously suggested to me was setting the predeclare ID value of the CLS files to true. This makes the classes static and provide a default instance. I decided against doing that because it strikes me as being "clever" or "hacky". It requires you to export the CLS files, manually modify predeclare ID attribute in the text editor, and then reimport the CLS files into the VBE. 

I did not want to make a type of change which is hidden and not able to be modified within the visual basic editor. I could put a comment detailing how such functionality works in the module. But the comment could always removed while the functionality remains. And such functionality would be very confusing to anyone reading the code who was not familiar with using the predeclare ID this way.

While I didn't implement it, the suggestion was well intentioned. In many of the classes, I check if a variable is nothing. If it is, I create an instance of an object for that variable. So this suggestion was partially provided as an alternative to doing that. While I don't want to implement it for the reasons I listed above, it did remind me that I can use auto-instanced variables.

Auto-instanced variables are created on an as-needed basis. The constructor for those objects runs when the first line of code using the underlying object is encountered. They are useful in scenarios where objects are created conditionally. So in some scenarios they're created and in others they are not. And those are the exact type of scenario I have in this project. I have various objects (Should, Have, Be) and their negations. If I test if something Should.Be, there are various other objects I'm not creating. Some of these objects are ShouldNot, Have, NotHave, and NotBe. So in a project like this one auto-instancing could be a good design choice. The downside with auto-instanced variables is that it's impossible to check if the object is nothing. But I don't think that would be an issue for any of the classes in the project.

I don't think it's something very important that should be prioritized. But perhaps it's minor internal update I can make to the project at some point in the future.

## implementing both EvaluteTo() and EqualTo() methods in the Fluent VBA API

On first glance one may wonder why I implemented both EvaluteTo() and EqualTo() methods in the Fluent VBA API. Aren't these methods the same? If I write

`Fluent.TestValue = 5 + 5`

Should both of the below return true?

`Fluent.Should.Be.EqualTo(10)`

`Fluent.Should.EvaluateTo(10)`

It is true that the methods may have some overlap. However, the example above is not one of those cases. By default, EqualTo() checks for strict equality. So the test above using EqualTo() would return false since the test value of 5+5 is not identical to 10. It is important to note that 5+5 is not equal to 10. And it is not identical to 10 in the same way that 9 is not identical to 10. Or "Hello world!" is not identical to 10. What 5+5 _evaluates to_ is identical to 10. Even with the ApproximateEqual property set to true, EqualTo() still returns false if "5+5" is provided as the test value..

In addition to that, EvaluateTo() also supports the ability to check for errors. You can provide a division by zero expression as a string in the test value. And you can check to see if that evaluates to xlErrDiv0. You can't do that with EqualTo.

EqualTo() can also do things evaluate to cannot. EvaluateTo cannot handle expressions which aren't meant to be evaluated to something else. E.g. a simple expression like:

`Fluent.Should.EvaluateTo("hello world!")`

would return an error. But that would not be the case using the EqualTo() method. The EqualTo method can also alternate between strict and approximate equality using the ApproximatelyEqual property. EvaluateTo() does not support such functionality.

Factoring these differences into account, see if your usage falls better into one of the methods than the other. If there's no difference, feel free to use either method.

## Separating cFluent and cFluentOf into their own classes

After some relatively difficult work, cFluent and cfluent of were separated into their own classes. Previously, there was only one main class which was cFluent. cFluent initially implemented no interface on its design. So to create a fluent object, you'd just create a new instance of cFluent. Later, it was suggested that I add new functionality to extend how the tests could be written. I ended up doing this by implementing a number of new interfaces. I forgot the exact count, but at least three new interfaces were implemented. All of these interfaces were implemented in the cFluent object. And the two that are relevant for this discussion are IFluent and IFluentOf. 

IFluent became essentially what cFluent used to be. And IFluentOf was expanded with the new functionality. Making this change internally made cFluent a bit of a mess. But externally, the benefit was fairly substantial. The user gained expanded flexibility with how the tests could be written. What change did they need to make to use this new functionality? All they needed to do was declare the same object they'd been using under a new interface.

As I noted earlier, internally cFluent was kind of a mess. I ended up needing to implement multiple interfaces to hide functionality based on the interface that was being returned. While this worked perfectly fine and there was nothing wrong with it, I do think it was difficult to maintain. In addition to that, there was an issue related to casting. Both interfaces used the same underlying object under the hood. So it was very easy to set an instance of an object under one interface. And then set that exact same instance of the object under another interface. Doing this is obviously not a good idea and could lead to unexpected results. But it was certainly possible under the previous implementation of the API.

To work around these problems, I made some changes to the API. The class that was previously cFluent was renamed to cUnit. Two new classes were added: cFluent and cFluentOf. The functionality that was previously used by the IFluent and IFluentOf interfaces in cUnit was removed. And that functionality was implemented in the cFluent and cFluentOf classes. I also removed the previous interfaces that were needed to work with cUnit.

Casting between the cFluent and cFluentOf objects is now not possible. So the data of one object can no longer be used and shared by two different interfaces. I also think that separating it out into different classes potentially simplifies the design. I'm currently not taking advantage of that due to how the refactor was implemented. But refactoring the code using a simpler design is planned for some point in the future.

The downside to making this change is that it was a breaking change. Breaking changes are never good. But given the low adoption of the project at this time, I think doing so was fine. I think the benefits gained outweigh the cons of making a breaking change. The API is now robust, solid, and well designed. And I don't anticipate making any additional type of breaking changes in the future.