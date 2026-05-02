' File: App/Program.vb — point d'entrée ; logique dans ApplicationBootstrap.vb.
Option Strict On
Option Explicit On
Option Infer On

Friend Module Program
    <STAThread>
    Sub Main()
        ApplicationBootstrap.RunWpfApplication()
    End Sub
End Module
