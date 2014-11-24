The Todo List will search your code looking for special comments and display them for you. Double-clicking on any item in the list will jump you to that line of code.

Out of the box, Rubber duck looks for the following three comments:

    TODO:
    BUG:
    NOTE:

The search is not case sensitive, but spelling will obviously matter.

The comment markers are configurable and stored in the `Rubberduck.config` file that is installed along with the add-in to the `C:\Users\Username\AppData\Roaming\Rubberduck\` directory.

	﻿<?xml version="1.0" encoding="utf-8" ?> 
	<Configuration>
		<UserSettings>
			<ToDoListSettings>
				<ToDoMarkers>
					<ToDoMarker Text="NOTE:" Priority="0" />
					<ToDoMarker Text="TODO:" Priority="1" />
					<ToDoMarker Text="BUG:" Priority="2" />
				</ToDoMarkers>
			</ToDoListSettings>
		</UserSettings>
	</Configuration>

To add new markers to look for, just add a new `ToDoMarker` entry. 

	<?xml version="1.0" encoding="utf-8" ?> 
	<Configuration>
		<UserSettings>
			<ToDoListSettings>
				<ToDoMarkers>
					<ToDoMarker Text="NOTE:" Priority="0" />
					<ToDoMarker Text="TODO:" Priority="1" />
					<ToDoMarker Text="BUG:" Priority="2" />
					<ToDoMarker Text="HACK:" Priority="1" />
					<ToDoMarker Text="@todo" Priority="1" />
				</ToDoMarkers>
			</ToDoListSettings>
		</UserSettings>
	</Configuration>

**Note:** While the case of the *Text* is unimportant, the case of the XML attributes matters. Anything other than `Text` and `Priority` will cause issues with parsing the comments.