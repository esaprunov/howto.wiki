1. Открываем Excel 
> структура Листа
```
|Received time|Sender Name|Subject|Body|
```

> Разработчик (риббон) > Visual Basic

2. Insert Module

```
Sub ExtractMail()
    
    Dim OutApp As New Outlook.Application
    Dim OutNamespace As Namespace, OutFolder As Folder
    Dim OutItem As Object, Outmail As MailItem
    
    Set OutNamespace = OutApp.GetNamespace("MAPI")
    Set OutFolder = OutNamespace.GetDefaultFolder(olFolderInbox).Folders("FromSite")
    
    r = 1
    For Each OutItem In OutFolder.Items
        If TypeName(OutItem) = "MailItem" Then
            Set Outmail = OutItem
            r = r + 1
            Range("A" & r).Value = Outmail.ReceivedTime
            Range("B" & r).Value = Outmail.SenderEmailAddress
            Range("C" & r).Value = Outmail.Subject
            Range("D" & r).Value = Outmail.Body
        End If
    Next OutItem

End Sub
```

3. Set OutFolder = OutNamespace.GetDefaultFolder(olFolderInbox).**Folders("FromSite")** # Указываем папку откуда брать почту. в случае, если берем непосредственно из inbox, не используем детализацию до папки

