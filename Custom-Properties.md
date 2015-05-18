# Custom Properties


### Namespace

	VisioAutomation.CustomProperties

### Key Classes

* CustomPropertyHelper

This static class contains the core helper methods.

### The CustomPropertyCells Object

This holds the shapesheet values for the custom properties:

* Calendar
* Format
* Invisible
* Label
* LangId
* Prompt
* SortKey
* Type
* Value
* Verify

### Retrieving the Custom Properties for a single shape

	var s1 = page.DrawRectangle(0, 0, 1, 1);
	var props = VA.CustomProperties.CustomPropertyHelper.Get (s1);


This will return a dictionary. The keys of the dictionary are the custom property names, the values are CustomPropertyCells objects.


### Retrieving the Custom Properties for a multiple shapes

	var s1 = page.DrawRectangle(0, 0, 1, 1);
	var s2 = page.DrawRectangle(2, 2, 3, 3);
	var shapes = new[] {s1, s2};
	var props = VA.CustomProperties.CustomPropertyHelper.Get (page, shapes);


### Setting a custom property

	
	var cp = new VA.CustomProperties.CustomPropertyCells();
	cp.Value = "Hello World";
	VA.CustomProperties.CustomPropertyHelper.Set (s1,"CP1",cp);

### Deleting a custom property


	VA.CustomProperties.CustomPropertyHelper.Delete (s1,"CP1");


### Finding out how many custom properties a shape has


	int count = VA.CustomProperties.CustomPropertyHelper.GetCount(s1);


### Getting the names of all the custom properties


	string [] names = VA.CustomProperties.CustomPropertyHelper.GetNames(s1);

