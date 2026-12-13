Dim CurrentPath
Dim WordToFind
Dim EditFind_Form
Dim WordToFind_TextBox
Dim FindButton_Find
Dim CancelButton_Find
Dim EditReplace_Form
Dim WordToReplace_TextBox
Dim WordReplaced_TextBox
Dim ReplaceButton_Replace
Dim CancelButton_Replace
Dim EditFind_Form_Loaded
Dim EditReplace_Form_Loaded
Dim EditGoto_Form
Dim LineToGo_TextBox
Dim EditGoto_Form_Loaded

Set System=CreateObject("KiXtart.System")
Set fso=CreateObject("Scripting.FileSystemObject")

Set Form=System.Form()
Form.Text="VPaperPad"
Form.Height=512
Form.Width=1024
Form.Center
Set TextBox=Form.Controls.Add("TextBox")
TextBox.MultiLine=True
TextBox.WordWrap=False
TextBox.ScrollBars=3
TextBox.Anchor=15
TextBox.Height=Form.ClientHeight
TextBox.Width=Form.ClientWidth
TextBox.HideSelection=False
TextBox.SetFocus

Set MainMenu=System.MainMenu()
Set FileMenu=MainMenu.MenuItems.Add()
FileMenu.Text="File"
Set FileNewMenu=FileMenu.MenuItems.Add()
FileNewMenu.Text="New"
Set FileOpenMenu=FileMenu.MenuItems.Add()
FileOpenMenu.Text="Open"
Set FileSaveMenu=FileMenu.MenuItems.Add()
FileSaveMenu.Text="Save"
Set FileSaveAsMenu=FileMenu.MenuItems.Add()
FileSaveAsMenu.Text="Save As"
Set FileExitMenu=FileMenu.MenuItems.Add()
FileExitMenu.Text="Exit"
Set EditMenu=MainMenu.MenuItems.Add()
EditMenu.Text="Edit"
Set EditSelectAllMenu=EditMenu.MenuItems.Add()
EditSelectAllMenu.Text="SelectAll"
Set EditGotoMenu=EditMenu.MenuItems.Add()
EditGotoMenu.Text="Goto"
Set EditCopyMenu=EditMenu.MenuItems.Add()
EditCopyMenu.Text="Copy"
Set EditCutMenu=EditMenu.MenuItems.Add()
EditCutMenu.Text="Cut"
Set EditPasteMenu=EditMenu.MenuItems.Add()
EditPasteMenu.Text="Paste"
Set EditDeleteMenu=EditMenu.MenuItems.Add()
EditDeleteMenu.Text="Delete"
Set EditFindMenu=EditMenu.MenuItems.Add()
EditFindMenu.Text="Find"
Set EditFindNextMenu=EditMenu.MenuItems.Add()
EditFindNextMenu.Text="Find Next"
Set EditReplaceMenu=EditMenu.MenuItems.Add()
EditReplaceMenu.Text="Replace"
Set OptionsMenu=MainMenu.MenuItems.Add()
OptionsMenu.Text="Options"
Set OptionsWordWrapMenu=OptionsMenu.MenuItems.Add()
OptionsWordWrapMenu.Text="Word Wrap"
Set HelpMenu=MainMenu.MenuItems.Add()
HelpMenu.Text="Help"
Set HelpAboutMenu=HelpMenu.MenuItems.Add()
HelpAboutMenu.Text="About"
Form.Menu=MainMenu

FileNewMenu.OnClick="FileNewMenu_Click()"
FileOpenMenu.OnClick="FileOpenMenu_Click()"
FileSaveMenu.OnClick="FileSaveMenu_Click()"
FileExitMenu.OnClick="Wscript.Quit"
HelpAboutMenu.OnClick="HelpAboutMenu_Click()"
TextBox.OnTextChanged="TextChanged()"
EditSelectAllMenu.OnClick="EditSelectAllMenu_Click()"
EditGotoMenu.OnClick="EditGotoMenu_Click()"
EditCopyMenu.OnClick="TextBox.Copy"
EditCutMenu.OnClick="TextBox.Cut"
EditPasteMenu.OnClick="TextBox.Paste"
EditDeleteMenu.OnClick="EditDeleteMenu_Click()"
EditFindMenu.OnClick="EditFindMenu_Click()"
OptionsWordWrapMenu.OnClick="OptionsWordWrapMenu_Click()"
FileSaveAsMenu.OnClick="FileSaveAsMenu_Click()"
EditFindNextMenu.OnClick="EditFindNextMenu_Click()"
EditReplaceMenu.OnClick="EditReplaceMenu_Click()"

Form.Visible="True"

Do While Form.Visible
    Wscript.Sleep 1
    Execute(Form.DoEvents)
Loop

Sub FileOpenMenu_Click()
    Set Form.OpenFileDialog=System.OpenFileDialog()
    Form.OpenFileDialog.Filter="txt files (*.txt)|*.txt|All files (*.*)|*.*"
    Form.OpenFileDialog.ShowDialog()
    If Form.OpenFileDialog.Filename<>"" Then
        Set File=fso.OpenTextFile(Form.OpenFileDialog.Filename)
        FileSize=fso.GetFile(Form.OpenFileDialog.Filename).Size
        If FileSize>0 Then
            TextBox.Text=File.ReadAll
        Else
            TextBox.Text=""
        End If
    End If
    Form.Text="VPaperPad"
    CurrentPath=Form.OpenFileDialog.Filename
End Sub

Sub FileSaveMenu_Click()
    If CurrentPath="" Then
        Set Form.SaveFileDialog=System.SaveFileDialog()
        Form.SaveFileDialog.Filter="txt files (*.txt)|*.txt|All files (*.*)|*.*"
        Form.SaveFileDialog.ShowDialog()
        If Form.SaveFileDialog.Filename<>"" Then
            Set File=fso.CreateTextFile(Form.SaveFileDialog.Filename)
            File.Write TextBox.Text
        End If
        Form.Text="VPaperPad"
        CurrentPath=Form.SaveFileDialog.Filename
    Else
        Set File=fso.CreateTextFile(Form.SaveFileDialog.Filename)
        File.Write TextBox.Text
        Form.Text="VPaperPad"
    End If
End Sub

Sub HelpAboutMenu_Click()
    Wscript.Echo "VPaperPad v0.1"
End Sub

Sub FileNewMenu_Click()
    Wscript.Sleep 10
    If TextBox.Text<>"" Then
        TextBox.Text=""
    End If
    Form.Text="VPaperPad"
    CurrentPath=""
End Sub

Sub TextChanged()
    Wscript.Sleep 10
    If Form.Text <> "*VPaperPad" Then
        Form.Text="*VPaperPad"
    End If
End Sub

Sub EditSelectAllMenu_Click()
    Wscript.Sleep 10
    TextBox.SelectionStart=0
    TextBox.SelectionLength=Len(TextBox.Text)
End Sub

Sub EditGotoMenu_Click()
    If EditGoto_Form_Loaded=0 Then
        Call Load_EditGoto_Form()
    End If
    If LineToGo_TextBox.Text<>"" Then
        LineToGo_TextBox.SelectionStart=0
        LineToGo_TextBox.SelectionLength=Len(LineToGo_TextBox.text)
        LineToGo_TextBox.SetFocus
    End If
    EditGoto_Form.Visible=True
End Sub

Sub EditDeleteMenu_Click()
    TextBox.SelectedText=""
End Sub

Sub EditFindMenu_Click()
    If EditFind_Form_Loaded=0 Then
        Call Load_EditFind_Form()
    End If
    If EditReplace_Form_Loaded=1 Then
        WordToFind_TextBox.Text=WordToReplace_TextBox.Text
    End If
    If WordToFind_TextBox.Text<>"" Then
        WordToFind_TextBox.SelectionStart=0
        WordToFind_TextBox.SelectionLength=Len(WordToFind_TextBox.Text)
    End If
    EditFind_Form.Text="Find"
    EditFind_Form.Visible=True
    WordToFind_TextBox.SetFocus
End Sub

Sub OptionsWordWrapMenu_Click()
    If TextBox.WordWrap=0 Then
        TextBox.WordWrap=1
    ElseIf TextBox.WordWrap=-1 Then
        TextBox.WordWrap=0
    End If
End Sub

Sub FileSaveAsMenu_Click()
    Set Form.SaveFileDialog=System.SaveFileDialog()
    Form.SaveFileDialog.Filter="All files (*.*)|*.*|txt files (*.txt)|*.txt"
    Form.SaveFileDialog.ShowDialog()
    If Form.SaveFileDialog.Filename<>"" Then
        Set File=fso.CreateTextFile(Form.SaveFileDialog.Filename)
        File.Write TextBox.Text
    End If
    Form.Text="VPaperPad"
    CurrentPath=Form.SaveFileDialog.Filename
    Form.Text="VPaperPad"
End Sub

Sub EditFindNextMenu_Click()
    If EditFind_Form_Loaded=0 Then
        Call Load_EditFind_Form()
        
        EditFind_Form.Text="Find Next"
        EditFind_Form.Visible=True
    Else
        If WordToFind_TextBox.Text<>"" Then
            If Mid(TextBox.Text, TextBox.SelectionStart+1, TextBox.SelectionLength)=WordToFind_TextBox.Text Then
                WordFound=Instr(TextBox.SelectionStart+1+TextBox.SelectionLength, TextBox.Text, WordToFind_TextBox.Text)
            Else
                WordFound=Instr(TextBox.SelectionStart+1, TextBox.Text, WordToFind_TextBox.Text)
            End If
            If WordFound>0 Then
                TextBox.SelectionStart=WordFound-1
                TextBox.SelectionLength=Len(WordToFind_TextBox.Text)
            Else
                Wscript.Echo "Word not found."
            End If
        Else
            EditFind_Form.Text="Find Next"
            EditFind_Form.Visible=True
        End If
    End If
End Sub

Sub EditReplaceMenu_Click()
    If EditReplace_Form_Loaded=0 Then
        Call Load_EditReplace_Form()
    End If
    If EditFind_Form_Loaded=1 Then
        WordToReplace_TextBox.Text=WordToFind_TextBox.Text
        WordToReplace_TextBox.SelectionStart=0
        WordToReplace_TextBox.SelectionLength=Len(WordToReplace_TextBox.Text)
        WordToReplace_TextBox.SetFocus
    End If
    EditReplace_Form.Visible=True
End Sub


Sub FindWord()
    If WordToFind_TextBox.Text<>"" Then
        If Mid(TextBox.Text, TextBox.SelectionStart+1, TextBox.SelectionLength)=WordToFind_TextBox.Text Then
            WordFound=Instr(TextBox.SelectionStart+1+TextBox.SelectionLength, TextBox.Text, WordToFind_TextBox.Text)
        Else
            WordFound=Instr(TextBox.SelectionStart+1, TextBox.Text, WordToFind_TextBox.Text)
        End If
        If WordFound>0 Then
            TextBox.SelectionStart=WordFound-1
            TextBox.SelectionLength=Len(WordToFind_TextBox.Text)
        Else
            Wscript.Echo "Word not found."
        End If
    End If
End Sub

Sub ReplaceWord()
    If WordToReplace_TextBox.Text<>"" Then
        If Mid(TextBox.Text, TextBox.SelectionStart+1, TextBox.SelectionLength)=WordToReplace_TextBox.Text Then
            WordFound=Instr(TextBox.SelectionStart+1+TextBox.SelectionLength, TextBox.Text, WordToReplace_TextBox.Text)
        Else
            WordFound=Instr(TextBox.SelectionStart+1, TextBox.Text, WordToReplace_TextBox.Text)
        End If
        If WordFound>0 Then
            TextBox.SelectionStart=WordFound-1
            TextBox.SelectionLength=Len(WordToReplace_TextBox.Text)
            TextBox.SelectedText=WordReplaced_TextBox.Text
            TextBox.SelectionStart=TextBox.SelectionStart-Len(WordReplaced_TextBox.Text)
            TextBox.SelectionLength=Len(WordReplaced_TextBox.Text)
        Else
            Wscript.Echo "Word not found."
        End If
    End If
End Sub

Sub Load_EditFind_Form
    Set EditFind_Form=System.Form()
    Set WordToFind_TextBox=EditFind_Form.Controls.Add("TextBox")
    Set FindButton_Find=EditFind_Form.Controls.Add("Button")
    Set CancelButton_Find=EditFind_Form.Controls.Add("Button")

    EditFind_Form.Height=80
    EditFind_Form.Width=290

    WordToFind_TextBox.Width=140

    FindButton_Find.Left=200
    FindButton_Find.Text="Find"
    FindButton_Find.OnClick="FindWord()"

    CancelButton_Find.Left=200
    CancelButton_Find.Top=30
    CancelButton_Find.Text="Cancel"
    CancelButton_Find.OnClick="EditFind_Form.Visible=False"
    EditFind_Form_Loaded=1
End Sub

Sub Load_EditReplace_Form
    Set EditReplace_Form=System.Form()
    Set WordToReplace_TextBox=EditReplace_Form.Controls.Add("TextBox")
    Set WordReplaced_TextBox=EditReplace_Form.Controls.Add("TextBox")
    Set ReplaceButton_Replace=EditReplace_Form.Controls.Add("Button")
    Set CancelButton_Replace=EditReplace_Form.Controls.Add("Button")

    EditReplace_Form.Text="Replace"
    EditReplace_Form.Height=80
    EditReplace_Form.Width=290

    WordToReplace_TextBox.Width=140

    WordReplaced_TextBox.Width=140
    WordReplaced_TextBox.Top=20

    ReplaceButton_Replace.Left=200
    ReplaceButton_Replace.Text="Replace"
    ReplaceButton_Replace.OnClick="ReplaceWord()"

    CancelButton_Replace.Left=200
    CancelButton_Replace.Top=30
    CancelButton_Replace.Text="Cancel"
    CancelButton_Replace.OnClick="EditReplace_Form.Visible=False"
    EditReplace_Form_Loaded=1
End Sub

Sub Load_EditGoto_Form()
    Set EditGoto_Form=System.Form()
    Set LineToGo_TextBox=EditGoto_Form.Controls.Add("TextBox")
    Set GoButton_Goto=EditGoto_Form.Controls.Add("Button")
    Set CancelButton_Goto=EditGoto_Form.Controls.Add("Button")

    EditGoto_Form.Text="Goto"
    EditGoto_Form.Height=80
    EditGoto_Form.Width=290

    LineToGo_TextBox.Width=140

    GoButton_Goto.Left=200
    GoButton_Goto.Text="Go"

    CancelButton_Goto.Left=200
    CancelButton_Goto.Top=30
    CancelButton_Goto.Text="Cancel"

    CancelButton_Goto.OnClick="EditGoto_Form.Visible=False"
    GoButton_Goto.OnClick="GotoLine()"
    EditGoto_Form_Loaded=1
End Sub

Sub GotoLine()
    If LineToGo_TextBox.Text<>"" Then
        LineToGo=CInt(LineToGo_TextBox.Text)
        Loops=1
        If LineToGo>1 Then
            Do
                NextLineBreak=Instr(NextLineBreak+1, TextBox.Text, Chr(13) & Chr(10))
                If NextLineBreak=0 Or Loops>=LineToGo-1 Then
                    If NextLineBreak<>0 Then
                        TextBox.SelectionStart=NextLineBreak+1
                    Else
                        Wscript.Echo "Out of range!"
                    End If
                    Exit Do
                End If
                Loops=Loops+1
            Loop
        Else
            TextBox.SelectionStart=0
        End If
    End If
End Sub
