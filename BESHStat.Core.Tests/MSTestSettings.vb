Imports Microsoft.VisualStudio.TestTools.UnitTesting

<Assembly: Parallelize(Scope:=ExecutionScope.MethodLevel)>

' This fixture temporarily replaces the shared CoreServices.Regression callbacks.
' Keep it isolated in the standalone Core assembly; the Windows policy
' already excludes its linked copy.
<DoNotParallelize>
Partial Public Class GlmFitLifecycleTests
End Class
<DoNotParallelize>
Partial Public Class HsuMcbTests
End Class
