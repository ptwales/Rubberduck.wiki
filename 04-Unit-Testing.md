# Test Explorer

The *Test Explorer* allows browsing/finding, running, and adding unit tests to the active VBProject:

![Test Explorer window](http://i.imgur.com/iNpuaJR.png)

##QuickStart

The **Refresh** command synchronizes the test methods with the code in the IDE, but if test methods are added from within the Text Explorer then the new tests will appear automatically.

The **Run** menu makes running the tests as convenient as in the .NET versions of Visual Studio:

![Test Explorer 'Run' menu](http://i.imgur.com/cC6cYGg.png)

"Selected Tests" refer to the selection in the grid, not in the IDE.

The **Add** menu makes it easy to add new tests:

![Test Explorer 'Add' menu](http://i.imgur.com/6mFRlQE.png)

Adding a *Test Module* ensures the active VBProject has a reference to the add-in's type library, then adds a new standard code module with this content:

    '@TestModule
    Option Explicit
    Private Assert As New RetailCoderVBE.AssertClass

Adding a *Test Method* adds this template snippet at the end of the active test module:

    '@TestMethod
    Public Sub TestMethod1() 'TODO: Rename test
        On Error GoTo TestFail
    
        'Arrange
    
        'Act

        'Assert
        Assert.Inconclusive
        
    TestExit:
        Exit Sub
    TestFail:
        If Err.Number <> 0 Then
            Assert.Fail "Test raised an error: " & Err.Description
        End If
        Resume TestExit
    End Sub
    
Adding a *Test Method (expected error)* adds this template snippet at the end of the active test module:

    '@TestMethod
    Public Sub TestMethod2() 'TODO: Rename test
        Const ExpectedError As Long = 0 'TODO: Change to expected error number
        On Error GoTo TestFail
        
        'Arrange
    
        'Act
    
        'Assert
        Assert.Fail "Expected error was not raised."
        
    TestExit:
        Exit Sub
    TestFail:
        Assert.AreEqual ExpectedError, Err.Number
        Resume TestExit
    End Sub

The number at the end of the generated method name depends on the number of test methods in the test module.

## The Assert Class

<p>The AssertClass type exposes the following members.</p>
<table id="memberList" class="members">
	<tr>
		<th>Name</th>
		<th>Description</th>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>AreEqual</td>
		<td>
			<div class="summary">
				Verifies that two specified objects are equal. The assertion fails if the objects are not equal.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>AreNotEqual</td>
		<td>
			<div class="summary">
				Verifies that two specified objects are not equal. The assertion fails if the objects are equal.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>AreNotSame</td>
		<td>
			<div class="summary">
				Verifies that two specified object variables refer to different objects. The assertion fails if they refer to the same object.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>AreSame</td>
		<td>
			<div class="summary">
				Verifies that two specified object variables refer to the same object. The assertion fails if they refer to different objects.
			</div>
		</td>
	</tr>
	<tr data="public;inherited;notNetfw;">
		<td>Equals</td>
		<td>
			<div class="summary">Determines whether the specified Object is equal to the current Object</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>Fail</td>
		<td>
			<div class="summary">
				Fails the assertion without checking any conditions.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>Inconclusive</td>
		<td>
			<div class="summary">
				Indicates that the assertion cannot be verified.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>IsFalse</td>
		<td>
			<div class="summary">
				Verifies that the specified condition is <span class="code">false</span>. The assertion fails if the condition is <span class="code">true</span>.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>IsNothing</td>
		<td>
			<div class="summary">
				Verifies that the specified object is <span class="code">Nothing</span>. The assertion fails if it is not <span class="code">Nothing</span>.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>IsNotNothing</td>
		<td>
			<div class="summary">
				Verifies that the specified object is not <span class="code">Nothing</span>. The assertion fails if it is <span class="code">Nothing</span>.
			</div>
		</td>
	</tr>
	<tr data="public;declared;notNetfw;">
		<td>IsTrue</td>
		<td>
			<div class="summary">
				Verifies that the specified condition is <span class="code">true</span>. The assertion fails if the condition is <span class="code">false</span>.
			</div>
		</td>
	</tr>
</table>


##Discovery

Rubberduck will only attempt to find test methods in **standard code modules** (.bas) that have a `'@TestModule` marker comment.

Test methods must be `Public`, parameterless procedures (`Sub`). Public parameterless procedures in a test module will only be considered as test methods with either:

 - Method name starting with `Test`, like `TestMethod1`
 - Signature is immediately preceded by a `'@TestMethod` marker comment; this allows for more flexibility in naming.