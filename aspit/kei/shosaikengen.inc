<%
	'vErrorIDに初期値をセット
	vErrorID = ""

	sql = "Select * from M_掲示板新規 where 投稿番号 = '" & Session("ShosaiItemKey") & "' and 企業CD =" & Session("ComCD") & " and 店舗CD =" & Session("BrcCD")

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbconnection"),adOpenStatic,adLockReadOnly

       '選択レコードが削除されている場合はエラー表示を行う	
	if rs.eof then
		KengenFlag = "1"
		rs.close
		set rs = nothing
	else 
             	'クローズ処理
		rs.Close
		set rs = nothing
      	end if
%>