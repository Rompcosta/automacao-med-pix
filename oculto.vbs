' Roda o .bat passado como argumento sem abrir janela (usado pelo agendador)
Set sh = CreateObject("WScript.Shell")
sh.Run """" & WScript.Arguments(0) & """", 0, True
