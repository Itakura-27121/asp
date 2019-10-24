<%

'-- FormºÚ¸¼®Ý ¾¯Ä --
For Each name in Request.Form
	Session(name) = trim(Request.Form(name))
next

%>
