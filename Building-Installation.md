Rubberduck is a COM Add-In, so it needs to be registered with the VBA Editor. There are several other components that need to be registered as well. All of the necessary registry keys are stored in one of two files in the root directory of the project. 

* For the 32 bit version of Office use the [Rubberduck_x86.reg][x86] file.
* For the 64 bit version of Office use the [Rubberduck_x64.reg][x64] file.

[x86]:https://github.com/retailcoder/Rubberduck/blob/master/Rubberduck_x86.reg
[x64]:https://github.com/retailcoder/Rubberduck/blob/master/Rubberduck_x64.reg

---

In order to be configurable, you will also need to create a `Rubberduck` directory in your roaming profile, and copy the default configuration file (`rubberduck.config`) from the [resources directory][res] into that new directory.

`C:\Users\[username]\AppData\Roaming\Rubberduck\rubberduck.config`

[res]:https://github.com/retailcoder/Rubberduck/tree/master/RetailCoder.VBE/Resources