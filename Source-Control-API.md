#Overview

The source control library not only gives you the ability to interact with Git repositories by cloning, branching, committing, pushing, etc., but also takes care of the ugly business of getting your code modules into and out of your VBA Project for you. 

*It is recommended that you not pass the Active VBProject to the SourceControlProvider.* It becomes a race condition of sorts where you're actively modifying the very code that is currently executing. 

**The API is a beta at this point and still subject to change.**

Example usage of the API:

    Dim factory As New Rubberduck.SourceControlClassFactory
    Dim repo As Rubberduck.IRepository
    Dim git As ISourceControlProvider

    Dim xl As New Excel.Application
    xl.Visible = true
    Dim wb As Excel.Workbook

    Set wb = xl.Workbooks.Open("C:\Path\to\workbook.xlsm")
    
    ' create class instances to work with
    Set repo = factory.CreateRepository(wb.VBProject.Name, "C:\Path\to\local\repository\SourceControlTest", "https://github.com/ckuhn203/SourceControlTest.git")
    Set git = factory.CreateGitProvider(wb.VBProject, repo, "userName", "passWord")

    ' Create new branch to modify.
    git.CreateBranch "NewBranchName"

    ' It is automatically checked out.
    Debug.Print "Current Branch: " & git.CurrentBranch

    ' add a new standard (.bas) code module and a comment to that file
    wb.VBProject.VBComponents.Add(vbext_ct_StdModule).CodeModule.AddFromString "' Hello There"

    ' add any new files to tracking
    Dim fileStat As Rubberduck.FileStatusEntry
    For Each fileStat In git.Status
        If fileStat.Status = Rubberduck.FileStatus.Added Then
            git.AddFile fileStat.FilePath
        End If
    Next

    git.Commit "commit all modified files" 
    
    ' Revert the last commit, throwing away the changes we just made.
    git.Revert

#Classes

##SourceControlClassFactory
###Methods
<table>
    <tr>
	<th>Name</th>
	<th>Returns</th>
        <th>Remarks</th>
    </tr>
    <tr>
        <td>CreateGitProvider</td>
        <td>A new GitProvider of type ISourceControlProvider.</td>
        <td>Repository must be supplied if also passing user credentials.</td>
    </tr>
    <tr>
        <th colspan = "3">Signature</th>
    </tr>
    <tr>
        <td colspan = "3">CreateGitProvider(VBProject project, [Optional] IRepository repository, [Optional] string userName, [Optional] string passWord)</td>
</table>

##ISourceControlProvider
###Members
###Methods

##Repository

##FileStatusEntry

#Enums