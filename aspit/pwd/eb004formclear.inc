<!-- ‰Šú‰»ˆ— -->
<%
' Ã·½ÄÎÞ¯¸½(1s)
for i = 1 to Session("Text_Cnt")
	Session("text" & i) = ""
next
		
' Ã·½ÄÎÞ¯¸½(•¡”s)
for i = 1 to Session("TextArea_Cnt")
	Session("textarea" & i) = ""
next

' ×¼ÞµÎÞÀÝ
for i = 1 to Session("RadioBtn_Cnt")
	Session("radiobtn" & i) = ""
next

' Áª¯¸ÎÞ¯¸½
for i = 1 to Session("CheckBox_Cnt")
	Session("checkbox" & i) = ""
	for j = 1 to Session("Check_Cnt" & i)
		Session("Group" & i & j) = ""
	next
next

' Ø½ÄÎÞ¯¸½
for i = 1 to Session("ListBox_Cnt")
	Session("listbox" & i) = ""
next

' ÄÞÛ¯ÌßÀÞ³ÝÎÞ¯¸½
for i = 1 to Session("DropDown_Cnt")
	Session("dropdown" & i) = ""
next

' ±¯ÌßÛ°ÄÞ
for i = 1 to Session("UpLoad_Cnt")
	Session("upload" & i) = ""
next

' ”ñ•\Ž¦
for i = 1 to Session("Hidden_Cnt")
	Session("Hidden" & i) = ""
next
%>
