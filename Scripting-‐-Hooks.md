
# 📄 Hook-Dokumentation für AnGeL-Bot

Diese Dokumentation beschreibt alle Script-Hooks im AnGeL-Bot, inklusive ihrer Aufrufbedingungen.

---

## Struktur eines Hooks

Ein Hook ist eine Subroutine mit einem bestimmten Namen und einer definierten Signatur. Der Bot ruft diese automatisch auf, wenn bestimmte IRC- oder Dateiverwaltungsereignisse eintreten.

```vbscript
Sub HookName(Parameter1, Parameter2, ...)
```

---

## 🔹 Vollständige Liste der Hooks

### `AddedHost`
```vbscript
Sub AddedHost(RegUser, HostToAdd)
```
**Wann:** Wenn ein Host zu einem registrierten Benutzer hinzugefügt wurde.

**Beispiel:**
```vbscript
Sub AddedHost(RegUser, HostToAdd)
  Log RegUser & " hat folgenden Host hinzugefügt: " & HostToAdd
End Sub
```

### `AddedUser`
```vbscript
Sub AddedUser(UserName)
```
**Wann:** Wenn ein Benutzer neu registriert wurde.

**Beispiel:**
```vbscript
Sub AddedUser(UserName)
  Log "Neuer Benutzer registriert: " & UserName
End Sub
```

### `BN_Msg`
```vbscript
Sub BN_Msg(OnBot, Flags, Message)
```
**Wann:** Wenn eine Nachricht über das BotNet empfangen wird.

**Beispiel:**
```vbscript
Sub BN_Msg(OnBot, Flags, Message)
  Log "BotNet-Nachricht von " & OnBot & ": " & Message
End Sub
```

### `Ban`
```vbscript
Sub Ban(Nick, RegNick, Chan, Hostmask)
```
**Wann:** Wenn ein Benutzer gebannt wird.

**Beispiel:**
```vbscript
Sub Ban(Nick, RegNick, Chan, Hostmask)
  Log Nick & " wurde gebannt. Grund: " & Hostmask
End Sub
```

### `Chan_act`
```vbscript
Sub Chan_act(ChanName, Nick, RegNick, Rest)
```
**Wann:** Wenn eine Aktion (z. B. /me) im Channel stattfindet.

**Beispiel:**
```vbscript
Sub Chan_act(ChanName, Nick, RegNick, Rest)
  Log Nick & " macht etwas in " & ChanName & ": " & Rest
End Sub
```

### `Chan_msg`
```vbscript
Sub Chan_msg(ChanName, Nick, RegNick, Rest)
```
**Wann:** Wenn eine normale Nachricht im Channel gesendet wird.

**Beispiel:**
```vbscript
Sub Chan_msg(ChanName, Nick, RegNick, Rest)
  If InStr(LCase(Rest), "hilfe") > 0 Then
    SendChannelMessage ChanName, "Braucht jemand Hilfe?"
  End If
End Sub
```

### `ChangedNick`
```vbscript
Sub ChangedNick(OldNick, NewNick)
```
**Wann:** Wenn ein Benutzer seinen Nick ändert.

**Beispiel:**
```vbscript
Sub ChangedNick(OldNick, NewNick)
  Log OldNick & " heißt jetzt " & NewNick
End Sub
```

### `Deop`
```vbscript
Sub Deop(ChanName, Nick, RegNick, UserFlags, KNick, KRegNick, KUserFlags, ReOpped)
```
**Wann:** Wenn jemand entoppt wurde.

**Beispiel:**
```vbscript
Sub Deop(ChanName, Nick, RegNick, UserFlags, KNick, KRegNick, KUserFlags, ReOpped)
  Log Nick & " hat " & KNick & " entoppt."
End Sub
```

### `fa_uploadbegin`
```vbscript
Sub fa_uploadbegin(Nick, RegUser, FileName, FileSize)
```
**Wann:** Wenn ein Upload beginnt.

**Beispiel:**
```vbscript
Sub fa_uploadbegin(Nick, RegUser, FileName, FileSize)
  Log "Upload gestartet: " & FileName & " (" & FileSize & " Bytes)"
End Sub
```

### `fa_uploadcomplete`
```vbscript
Sub fa_uploadcomplete(IRCNick, RegNick, FileName, FileSize)
```
**Wann:** Wenn ein Upload abgeschlossen wurde.

**Beispiel:**
```vbscript
Sub fa_uploadcomplete(IRCNick, RegNick, FileName, FileSize)
  Log "Upload fertig von " & IRCNick & ": " & FileName
End Sub
```

### `fa_userjoin`
```vbscript
Sub fa_userjoin(vsock, RegNick)
```
**Wann:** Wenn ein Benutzer sich mit dem FileArea-Server verbindet.

**Beispiel:**
```vbscript
Sub fa_userjoin(vsock, RegNick)
  SendPrivateMessage RegNick, "Willkommen in der FileArea!"
End Sub
```

### `fa_userleft`
```vbscript
Sub fa_userleft(vsock, RegNick)
```
**Wann:** Wenn ein Benutzer die FileArea verlässt.

**Beispiel:**
```vbscript
Sub fa_userleft(vsock, RegNick)
  Log RegNick & " hat die FileArea verlassen."
End Sub
```

### `seen`
```vbscript
Sub seen(Nick, Chan, Query)
```
**Wann:** Wenn ein Benutzer `!seen` verwendet.

**Beispiel:**
```vbscript
Sub seen(Nick, Chan, Query)
  SendChannelMessage Chan, "Ich habe " & Query & " zuletzt vor 3 Tagen gesehen."
End Sub
```

### `UnBan`
```vbscript
Sub UnBan(Nick, RegNick, Chan, Hostmask)
```
**Wann:** Wenn ein Benutzer entbannt wird.

**Beispiel:**
```vbscript
Sub UnBan(Nick, RegNick, Chan, Hostmask)
  Log Nick & " wurde von " & Chan & " entbannt."
End Sub
```

### `Whois`
```vbscript
Sub Whois(vsock, RegNick, Flags, Line)
```
**Wann:** Wenn eine WHOIS-Abfrage verarbeitet wird.

**Beispiel:**
```vbscript
Sub Whois(vsock, RegNick, Flags, Line)
  Log "WHOIS-Ergebnis für " & RegNick & ": " & Line
End Sub
```

### `Unload`
```vbscript
Sub Unload()
```
**Wann:** Wenn das Skript entladen wird.

**Beispiel:**
```vbscript
Sub Unload()
  Log "Script entladen."
End Sub
```

### `Resolves`
```vbscript
Sub Resolves(Host, GetIPResult)
```
**Wann:** Wenn ein Hostname ausgelöst wurde.

**Beispiel:**
```vbscript
Sub Resolves(Host, GetIPResult)
  Log "Der Hostname " & Host & " wurde zu " & GetIPResult & " aufgelöst"
End Sub
```
