# Dropping Shapes

### Namespace
	None

### Key Classes
	VisioAutomation.Extensions

### Extension Methods
* Documents.OpenStencil
* Page.Drop
* Page.DropManyU


### Drop a Single Shape

	var stencil = docs.OpenStencil("basic_u.vss");
	var rectmaster = stencil.Masters["Rectangle"];
	var shape = page.Drop(rectmaster, 5.0, 4.0);

For simplicity, VisioAutomation.Extensions allows you to use Point structures directly...

	using VisioAutomation.Extensions;
	var p = new VA.Drawing.Point( 5.0, 4.0 );
	var shape = page.Drop(rectmaster, p);

### Dropping Multiple Shapes
This makes dropping muiltiple shapes very easy

	using VisioAutomation.Extensions;
	var stencil = docs.OpenStencil("basic_u.vss");
	var rectmaster = stencil.Masters["Rectangle"];
	var centerpoints = new [] {
	                                       new VA.Drawing.Point(0, 0),
	                                       new VA.Drawing.Point(2, 3),
	                                       new VA.Drawing.Point(4, 5)
	                                   };
	var masters = new[] {rectmaster, rectmaster, rectmaster};
	short [] shapeids = page.DropManyU(masters, centerpoints);
