##Rubberduck.Extension

This class is the add-in's entry point; it implements the `Extensibility.IDTExtensibility2` interface, and is responsible for instantiating the `App` class and properly disposing of the add-in resources; this class is COM-visible and registered with ProgId `Rubberduck.Extension`, and ClassId `8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66`.

##Rubberduck.App

This class is responsible for loading configurations, acts as a *composition root* by instantiating components' dependencies (such as the *grammar* for the `Parser` class), and creates the "Rubberduck" menu.

---

##Rubberduck.VBA.Parser

This namespace contains the `Parser` and `SyntaxTreeNode` classes. To better understand how VBA code starts in a `CodeModule` and ends up in a `ModuleNode` that contains a number of child nodes that represent the code in the module, I'd start with introducing the `LogicalCodeLine` and `Instruction` structures.

###Rubberduck.VBA.Parser.LogicalCodeLine

Code in a VBA `CodeModule` is extracted as a `string[]`, where each element in the array is a "physical" code line; that would suffice, if the VBA language didn't allow for *line continuation*. The role of a `LogicalCodeLine` is to "connect" all *continuated lines* into a single "logical code line".

This immutable value type exposes members that facilitate finding a specific code line in the VBE:

 - ProjectName
 - ComponentName
 - StartLineNumber
 - EndLineNumber
 - IsMultiline
 - Content

As of this writing, the type also exposes a `SplitInstructions` method, which returns an `IEnumerable<Instruction>` - the `Parser` uses this method to extract all instructions from a code line.

###Rubberduck.VBA.Parser.Instruction

Each code line may contain multiple *instructions*, separated by an *instruction separator* (`:`). The `Instruction` structure also exposes members that facilitate locating it in a code module:

 - Line (the `LogicalCodeLine` that contains the instruction)
 - StartColumn
 - EndColumn
 - Content
 - Instruction
 - Comment

`Content` returns the entire instruction, as it appears in the code module; `Instruction` returns only the actual instruction string, without any trailing comment. `Comment` returns the trailing comment, if there's one.

###Rubberduck.VBA.Parser.SyntaxTreeNode

This abstract class is at the base of the parsing inheritance hierarchy. There are many types of *syntax tree nodes*, but they all share these members:

 - Instruction
 - Scope
 - ChildNodes
 - HasChildNodes
 - RegexMatch

Where *Instruction* is the `Instruction` that was picked up; `Scope` determines, literally, the *scope* of the node - e.g. for a `ProcedureNode` that's `Public`, scope will be the name of the VBA Project; for a `ProcedureNode` that's `Private`, scope will be the qualified name of the code module (like `VBProject.Module1`); child nodes of that procedure node will be scoped to the qualified name of the procedure (like `VBProject.Module1.Procedure1`).

`HasChildNodes` returns `true` if the node type *can* have child nodes, *regardless of whether it actually has child nodes or not*.

`ChildNodes` returns all child nodes, and `RegexMatch` returns the regular expression match that allowed spawning the node.

##Rubberduck.VBA.Parser.Grammar.VBAGrammar

This special class exposes a number of regular expression patterns that are used to parse *regular syntax*. There are two in particular, that are used by almost every other:

 - IdentifierSyntax
 - ReferenceSyntax

The `IdentifierSyntax` is used whenever an *identifier* is part of a syntax - e.g. the `EnumSyntax` uses it to pick up the name of the enum type:

        public static string EnumSyntax
        {
            get { return @"^((?<accessibility>Private|Public|Global)\s)?Enum\s" + IdentifierSyntax; }
        }

The `ReferenceSyntax` is used whenever a syntax requires a *reference* to an identifier, which may or may not be qualified - e.g. the `AssignmentSyntax` uses it to pick up the identifier being assigned to:

        public static string AssignmentSyntax
        {
            get { return ReferenceSyntax + @"\s=\s(?<expression>.*)"; }
        }

All regular expression patterns make extensive use of *named capture groups*, which makes it easy for `SyntaxTreeNode` implementations to consume the `RegexMatch` object exposed by the base class - for example the `EnumMemberNode` exposes a `Value` property that gets the value of the `value` capture group:

        public string Value
        {
            get
            {
                var value = RegexMatch.Groups["value"];
                return value.Success 
                    ? value.Value 
                    : string.Empty;
            }
        }

###SyntaxBase

Implementations of this abstract class are responsible for evaluating whether a given string matches a particular syntax, and to create the appropriate `SyntaxTreeNode` when that's the case.

Every time a class is derived from `SyntaxBase`, it can pass a `SyntaxType` value to its base constructor, and must implement `MatchesSyntax` and `CreateNode` methods.

The `SyntaxType` enumeration is used by the parser to determine when a syntax is applicable:

 - **SyntaxType.Syntax** is the default value being used, if none is passed down to the base constructor.
 - **SyntaxType.HasChildNodes** instructs the parser to enter a recursive parse, looking for child nodes.
 - **SyntaxType.IsChildNodeSyntax** instructs the parser to ignore that syntax, unless the parent node is of a particular type. This is how the parser can process a `UserDefinedTypeSyntax` and tell its members from an `AssignmentNode`.

###ExpressionNode

When the parser has exhausted all applicable implemented `SyntaxBase` types, and none of them matched an instruction, it generates an `ExpressionNode`, which is nothing more than a tree node for an `Instruction`.

###CodeBlockNode

Nodes that can have child nodes, are `CodeBlockNode` implementations - note that `ProcedureNode` inherits this class. Instructions in child nodes of a `CodeBlockNode` are expected to be indented.

A code block usually has one or more keywords that denote the end of the code block - `For` loops end with a `Next` statement, `Select` blocks end with an `End Select` statement; functions end with an `End Function` statement; the different ways a code block can be terminated, must be passed to the constructor.

---

##Implementing a syntax: walkthrough to `IfBlockNode`

The first step when implementing a new syntax, is to determine how a regular expression can capture it. Consider the following VBA snippets:

    If foo Then DoSomething

<!-- -->

    If foo Then
        DoSomething
    End If

<!-- -->
    If foo Then
        DoSomething
    ElseIf bar Then
        DoSomethingElse
    Else
        'something else
    End If

We're not going to implement a different syntax for `If` and `ElseIf`, and then yet another code block node for `Else` blocks - the simple thing to do, is to make the regular expression capture all these possibilities:

    public static string IfBlockSyntax
    {
        get { return @"(?<!End\s)(?:If|Else|Else\sIf\s)(?<condition>.*)\sThen(?:\s(?<expression>.*))?"; }
    }

This regular expression matches anything that *does not start with* `End`, followed by `If`, `Else`, or `ElseIf`. We don't need more than a `condition` capture group to pick up the *Boolean expression* that makes the condition evaluate to `True` or `False` - expressions are not evaluated by regular expressions - as long as there's a `Then` *and maybe* another expression on the same line after that, we're looking at a matching `IfBlockSyntax`.

Remember that each `CodeBlockNode` indicates an indentation level: we're going to pick up the `If` part as one, and `Else`, `ElseIf` and `End If` are going to termine that block. The `IfBlockNode` class starts like this:

    [ComVisible(false)]
    public class IfBlockNode : CodeBlockNode
    {
        public IfBlockNode(Instruction instruction, string scope, Match match, IEnumerable<SyntaxTreeNode> nodes)
            : base(instruction, scope, match, match.Groups["expression"].Success ? new string[]{} : new[] {ReservedKeywords.End+" "+ReservedKeywords.If, ReservedKeywords.Else, ReservedKeywords.ElseIf}, null, nodes)
        {
        }
    }

All `SyntaxTreeNode` implementations take at least an `instruction`, a `scope` and a `match` - here we're also passing child `nodes`, and the base class receives an array of strings representing every possible way of terminating an `If` block.

The `null` parameter is the `ChildSyntaxType` - if we were implementing, say, an `EnumNode`, we would pass a `typeof(EnumMemberSyntax` here, to indicate that the only instructions we're going to find until the end of that block, will be instances of matching `EnumMemberSyntax`; obviously an `If` block can contain just about anything, so we're passing a `null` here.

The regular expression has `condition` and `expression` named capture groups - the `IfBlockNode` class can use them and expose two `Expression` properties:

        /// <summary>
        /// Gets a <c>Boolean</c> <see cref="Expression"/>.
        /// </summary>
        public Expression Condition { get { return new Expression(RegexMatch.Groups["condition"].Value); } }

        /// <summary>
        /// Gets an <see cref="Expression"/>
        /// </summary>
        public Expression Expression { get { return new Expression(RegexMatch.Groups["expression"].Value); } }

The last piece that's left to implement, is the `IfBlockSyntax` class. With the `SyntaxBase` abstract class doing most of the work, this part is pretty straightforward:

    [ComVisible(false)]
    public class IfBlockSyntax : SyntaxBase
    {
        public IfBlockSyntax()
            : base(SyntaxType.HasChildNodes)
        {
        }

        protected override bool MatchesSyntax(string instruction, out Match match)
        {
            match = Regex.Match(instruction, VBAGrammar.IfBlockSyntax);
            return match.Success;
        }

        protected override SyntaxTreeNode CreateNode(Instruction instruction, string scope, Match match)
        {
            return new IfBlockNode(instruction, scope, match, new List<SyntaxTreeNode>());
        }
    }

We pass a specific `SyntaxType` value down to the base constructor, to let the parser know that whatever nodes are found on the next few lines, are going to be child nodes of this one.

`MatchesSyntax` simply assigns the `match` out parameter, and returns `true` if the match succeeds; `CreateNode` passes the `instruction`, the `scope` and the `match` to a new `IfBlockNode` instance.

That's all there is to it!
