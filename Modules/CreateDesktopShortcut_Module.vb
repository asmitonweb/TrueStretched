Imports System.Windows.Forms
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.IO

Module CreateDesktopShortcut_Module
    ' {-Summary-}
    '
    ' Creates a Desktop shorcut used with "AutoStretch" to automaticlly launch a game in stretched without interacticing with the TrueStretched UI
    '
    ' Usage: 
    '
    ' {-Summary-}


    Public Sub CreateDesktopShortcut(ByVal gameName As String)
        Dim ShortcutName As String = gameName + " (Stretched).lnk"
        Dim iconPath As String = Path.Combine(Path.GetDirectoryName(Application.ExecutablePath), "icons\" + gameName + ".ico")

        ' Get desktop path
        Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)

        ' Define shortcut path
        Dim shortcutPath As String = Path.Combine(desktopPath, ShortcutName)

        ' Get path to the running executable
        Dim exePath As String = Application.ExecutablePath

        ' Arguments to pass to the program
        Dim arguments As String = ShortcutArgs(gameName)

        ' Create WScript.Shell through late binding, so the build needs no COM type library (tlbimp)
        Dim wshType As Type = Type.GetTypeFromProgID("WScript.Shell", True)
        Dim wsh As Object = Activator.CreateInstance(wshType)
        Dim shortcut As Object = Nothing

        Try
            ' Create the shortcut
            shortcut = ComInvoke(wsh, "CreateShortcut", BindingFlags.InvokeMethod, shortcutPath)
            ComInvoke(shortcut, "TargetPath", BindingFlags.SetProperty, exePath)
            ComInvoke(shortcut, "Arguments", BindingFlags.SetProperty, arguments)
            ComInvoke(shortcut, "WorkingDirectory", BindingFlags.SetProperty, Path.GetDirectoryName(exePath))
            ComInvoke(shortcut, "IconLocation", BindingFlags.SetProperty, iconPath)
            ComInvoke(shortcut, "Description", BindingFlags.SetProperty, gameName + " (True Stretched)")
            ComInvoke(shortcut, "Save", BindingFlags.InvokeMethod)
        Finally
            If shortcut IsNot Nothing Then Marshal.FinalReleaseComObject(shortcut)
            Marshal.FinalReleaseComObject(wsh)
        End Try

    End Sub

    Private Function ComInvoke(ByVal target As Object, ByVal member As String, ByVal flags As BindingFlags, ByVal ParamArray args() As Object) As Object
        Return target.GetType().InvokeMember(member, flags, Nothing, target, args)
    End Function

    Private Function ShortcutArgs(ByVal gameName As String) As String
        Dim ShortcutArgsGenenerated As String = ""

        Select Case gameName
            Case "Apex Legends"
                ShortcutArgsGenenerated = "--AutoDisable --AutoStretch ApexLegends"
            Case "Farlight 84"
                ShortcutArgsGenenerated = "--AutoDisable --AutoStretch Farlight84"
            Case "Fortnite"
                ShortcutArgsGenenerated = "--AutoDisable --AutoStretch Fortnite"
            Case "Valorant"
                ShortcutArgsGenenerated = "--AutoDisable --AutoStretch Valorant"
            Case "XDefiant"
                ShortcutArgsGenenerated = "--AutoDisable --AutoStretch XDefiant"
        End Select

        Return ShortcutArgsGenenerated

    End Function

End Module
