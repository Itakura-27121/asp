<%
	'vErrorIDに初期値をセット
	vErrorID = ""

    '	set EBaprs = server.createobject("adodb.recordset")

	sql = "Select ﾒｰﾙｱﾄﾞﾚｽ from M_ユーザ where 企業CD =" & Session("ComCD") & " and 店舗CD =" & Session("BrcCD")
       set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbconnection"),adOpenStatic,adLockReadOnly

       '選択レコードが削除されている場合はエラー表示を行う	
	if rs.eof then
		rs.close
		set rs = nothing
		Session("MessageFLG") = "USER"
		Response.Redirect "../MessageCom.asp"
	end if

	if err.Number <> 0 then
	    Session("ErrorSql") = sql
	    Session("ErrorNumber") = err.Number
	    Session("ErrorDescription") = err.Description
		Session("ErrorID") = ErrDBConnection
		rs.close
		set rs = nothing
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if

	'表示読み込み
	rs.movefirst

	do while (not rs.eof)
			EmailAddress = rs.fields("ﾒｰﾙｱﾄﾞﾚｽ")
		rs.movenext
	loop

	'クローズ処理
	rs.Close
	set rs = nothing
%>