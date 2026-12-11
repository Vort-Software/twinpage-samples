# Local package folder

The samples restore `Twinpage` from nuget.org. `nuget.config` in the parent folder looks for the `Twinpage` package in this folder
too: put a `Twinpage.<version>.nupkg` you received as a file here and build with `dotnet build -p:TwinpageVersion=<version>` to try
it (by default the samples take the newest version found). The `.nupkg` files are not tracked by git (`.gitignore`).
