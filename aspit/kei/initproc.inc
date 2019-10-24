<%
'ﾌﾟﾛｸﾞﾗﾑIDをｾｯﾄ(ｳｨｻﾞｰﾄﾞで決定項目)
Const MyAppID = "KEI"
Const MyAppName = "掲示板"

'ポータル経由でログイン済みの場合は、そのログインIDをセット
if Session("UserID") = "" then
	Session("UserID") = Session("LogonID")
end if

' UserIDﾁｪｯｸ
if Application(MyAppID & "SecurityWay") = "1" then
	if Session("UserID") = "" then
		Session("ReturnURL") = Application(MyAppID & "StartURL")
		if Application("portal") = "" then
			response.write("<SCRIPT LANGUAGE=""JavaScript"" onFocus>parent.top.location.href = """ & "./Secure/" & Application(MyAppID & "NinshoURL") & """</SCRIPT>")
			response.end
		else
			response.write("<SCRIPT LANGUAGE=""JavaScript"" onFocus>parent.top.location.href = """ & Application("portal") & """</SCRIPT>")
			response.end
		end if
	end if
end if

' URLﾁｪｯｸ用に設定
Session("BeforeURL") = Request.ServerVariables("URL")
%>
