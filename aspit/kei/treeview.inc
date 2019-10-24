<%
	'vErrorIDに初期値をセット
	vErrorID = ""

	sql = "Select * from M_掲示板回答 where 投稿番号 = '" & wKey(i) & "' and 企業CD =" & Session("ComCD")  & " and 店舗CD =" & Session("BrcCD")

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbconnection"),adOpenStatic,adLockReadOnly

       '選択レコードが削除されている場合はエラー表示を行う	
	if rs.eof then
		viewFlag = "1"
		rs.close
		set rs = nothing
	else 
             	'クローズ処理
		viewFlag = "0"
		rs.Close
		set rs = nothing
      	end if
%>