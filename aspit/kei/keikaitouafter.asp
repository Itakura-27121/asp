<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%

'-------------------------------------------------------------------------------
' ?^?C?g??  ?FDB?o?^?i?f?|?A)
' ?t?@?C?????FKEIKaitouAfter.asp
' ?????a?e  ?F?n???a?e?dDB?E?o?^?・?e
' ?o?l      ?F 
' ???i??    ?FAll Rights Reserved. Copyright (C) 2001 ?u?{???j?V?X???R?i?D
'-------------------------------------------------------------------------------
%>
<!-- #include file="./InitProc.inc" -->
<!-- #include file="./EBSSIFormSave.inc" -->
<!-- #include file="./BizFunc.inc" -->
<!-- #include file="./Adovbs.inc" -->
<!-- この行はＡＰ生成ウィザードで作成される -->
<%
MyAppSubID = "KEI"
MyAppSubName = "掲示板"
MyContentID = "KEI"
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<title><%= Session("LinkType") %></title>
<link REL="stylesheet" TYPE="text/css" HREF="../Ichiran.css">
</head>

<body style="margin:0px;">

<%	
	on error resume next

	ErrDBConnection = "E00T001"						' DBｱｸｾｽｴﾗｰ
	ErrNoRecord = "E00T002"							' ﾃﾞｰﾀ存在ｴﾗｰ(0件)
	ErrDBUpdate = "E00T003"							' DB更新ｴﾗｰ
	ErrMaxBangou = "E0T0004"						' 最新番号最大値ｴﾗｰ

	Session("KaitouFlag") = "OK"					' 最大文字数ﾁｪｯｸフラグ
	Session("ErrItemLen") = ""			            ' ｴﾗｰ項目(最大文字数ﾁｪｯｸ用)

    Set objNTFile = Server.CreateObject("IBFT.NTFile")

    '*** フォームのデータをセット ***
    objNTFile.FormName = "text1"
    Session("KaitouTitle") = objNTFile.GetFormData
    objNTFile.FormName = "textarea1"
    Session("KaitouNaiyou") = objNTFile.GetFormData

    set objNTFile = nothing

	'---------------------------
	' 最大文字数ﾁｪｯｸ
	'---------------------------  
	Set objStringCheck = Server.CreateObject("StringCheck.EBComStringCheck")
  
	' 回答タイトル
	TitleLength = 100
	ObjStringCheck.chkString = Session("KaitouTitle")
	chkByte = ObjStringCheck.chkByte

	if cint(chkByte) > cint(TitleLength) then
		if Session("ErrItemLen") = "" then
			Session("ErrItemLen") = "回答タイトル"
		else
			Session("ErrItemLen") = Session("ErrItemLen") & ", " & "回答タイトル"
		end if
		Session("KaitouFlag") = "NG"
	end if

	' 回答内容
	NaiyouLength = 2048
	ObjStringCheck.chkString = Session("KaitouNaiyou")
	chkByte = ObjStringCheck.chkByte

	if cint(chkByte) > cint(NaiyouLength) then
		if Session("ErrItemLen") = "" then
			Session("ErrItemLen") = "回答内容"
		else
			Session("ErrItemLen") = Session("ErrItemLen") & ", " & "回答内容"
		end if
		Session("KaitouFlag") = "NG"
	end if

	set ojbStringCheck = nothing
	
	ItemValue = Session("KaitouTitle")
	wItemValue = ChangeForDB(ItemValue)
	
	'----------------
	' 最大文字数ﾁｪｯｸ
	'----------------
	Set objStringCheck = Server.CreateObject("StringCheck.EBComStringCheck")
	ObjStringCheck.chkString = ReturnFromHTML(ItemValue)
	chkByte = ObjStringCheck.chkByte

	if cint(chkByte) > cint(TitleLength) then
		Session("KaitouFlag") = "NG"
	end if
	set ojbStringCheck = nothing

	wTextAreaValue = Session("KaitouNaiyou")
	wItemValue = ChangeForDB(wTextAreaValue)
	ItemValue = ""
	if LenB(wTextAreaValue) > 0 then
		ItemValue = Replace(wItemValue,Chr(13),"<BR>")
	end if
	
	'----------------
	' 最大文字数ﾁｪｯｸ
	'----------------
	Set objStringCheck = Server.CreateObject("StringCheck.EBComStringCheck")
	ObjStringCheck.chkString = ReturnFromHTML(ItemValue)
	chkByte = ObjStringCheck.chkByte

	if cint(chkByte) > cint(NaiyouLength) then
		Session("KaitouFlag") = "NG"
	end if
	set ojbStringCheck = nothing

	if Session("KaitouFlag") = "NG" then
		Response.Redirect Application(MyAppSubID & "KaitouURL")
	end if

	' ﾃｰﾌﾞﾙ項目名の設定
	sql_Item = "企業CD,店舗CD,回答者名称,ﾀｲﾄﾙ,内容,ﾕｰｻﾞID" 
	' 項目値の設定
	sql_Value = session("ComCD") & "," & session("BrcCD") & ",'" & session("Kaitousha") & "','" & session("text1") & "','" & session("textarea1") & "','" & session("LogonID") & "'"

	' 削除済みﾌﾗｸﾞの初期値をSQL文に追加する
	' ﾃｰﾌﾞﾙ項目名の設定
	'sql_Item = "削除ﾌﾗｸﾞ," & sql_Item
	' 項目値の設定
	'sql_Value = "'0'," & sql_Value

	' 投稿日付をSQL文に追加する
	' ﾃｰﾌﾞﾙ項目名の設定
	sql_Item = "投稿日,更新日付," & sql_Item
	' 項目値の設定
	wValue = now
	set objFormat = Server.CreateObject("EBCheck.EBComFormat")
	objFormat.Value = wValue
	objFormat.VarType = VarType(wValue)
	objFormat.FormatJoken = "YYYY/MM/DD HH:NN:SS"
	
	nowValue = ""
	nowValue = objFormat.FormatChange

	sql_Value = "'" & nowValue & "','" & nowValue & "'," & sql_Value

	' ｴﾗｰID設定
	ErrDBConnection = "E00T001"				' DBｱｸｾｽｴﾗｰ
	ErrNoRecord = "E00T002"					' ﾃﾞｰﾀ存在ｴﾗｰ(0件)
	ErrDBUpdate = "E00T003"					' DB更新ｴﾗｰ
	ErrMaxBangou = "E00T005"				' 最新番号最大値ｴﾗｰ
	

	'==========
	' 登録処理
	'==========
	' ﾄﾗﾝｻﾞｸｼｮﾝ開始
	Session(MyAppID & "UDbConnection").BeginTrans

	'-----------------------------------
	' M_掲示板回答ﾃｰﾌﾞﾙ更新処理
	'-----------------------------------
	if Session("updateflag") then

		' 項目値の設定
		wToukouNO = Session("ShosaiItemKey")
		wRenban = Session("Renban")
		wKaitouTitle = Session("KaitouTitle")
		wKaitouNaiyou = Session("KaitouNaiyou")
	
		'==============
		' 更新チェック
		'==============	
		' 更新するデータが存在するかチェック
		sql = "select * from " & Application(MyAppSubID & "ChildDataTableName") & _
			  " where 投稿番号 = '" & wToukouNO & "'" & _
			  " and 連番 = '" & wRenban & "'"
	
		set rs = server.createobject("adodb.recordset")
		rs.open sql,Session(MyAppID & "UDbConnection"),1,3

		if rs.EOF then
			rs.close
			set rs = nothing
			Session("MessageFLG") = "SYU"
			Response.Redirect "../MessageCom.asp"
		else
			rs.close
			set rs = nothing
		end if
%>

<%
		' 日付編集
		set objFormat = Server.CreateObject("EBCheck.EBComFormat")
		objFormat.Value = now
		objFormat.VarType = VarType(now)
		objFormat.FormatJoken = "YYYY/MM/DD HH:NN:SS"
		ValueChange = ""
		ValueChange = objFormat.FormatChange
		wKoushinHizuke = ValueChange

		' set文の設定
		sql_set = "ﾀｲﾄﾙ = '" & wKaitouTitle & "'," & _
				  "内容 = '" & wKaitouNaiyou & "'," & _
				  "更新日付 = '" & wKoushinHizuke & "'"


		' sql文の作成(UPDATE)
		sql = "update " & Application(MyAppSubID & "ChildDataTableName") & _
				" set " & sql_set & _
				" where 投稿番号 = '" & wToukouNO & "'" & _
				" and 連番 = '" & wRenban & "'"

		' ﾃｰﾌﾞﾙの更新
		Session(MyAppID & "UDbConnection").Execute sql

		if err.Number <> 0 then
			' RollBack処理
			Session(MyAppID & "UDbConnection").RollbackTrans
			Session("ErrorID") = ErrDBUpdate
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
		end if
	
	else
	 '-----------------------------------
	 ' MST_OSI_Kaitouﾃｰﾌﾞﾙ追加処理
	 '-----------------------------------

		'----------------
		' 連番の取得
		'----------------
		' sql文の作成
		sql = "select * from " & Application(MyAppSubID & "ChildDataTableName") & _
			  " where 投稿番号 = '" & Session("ShosaiItemKey") & "'" & _
			  " order by 連番 DESC;"

		set rs = Session(MyAppID & "UDbConnection").Execute(sql)

		if err.Number <> 0 then
			rs.close
			set rs = nothing
			' RollBack処理
			Session(NyAppID & "UDbConnection").RollbackTrans
			Session("ErrorID") = ErrDBUpdate
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
		end if
		
		if rs.BOF or rs.EOF then
			' ﾃﾞｰﾀが存在しない場合
			Bangou = "001"
		else
			' ﾃﾞｰﾀが存在する場合
			wBangou = trim(rs.fields("連番"))

			' 最新番号がENDに達した場合
			if wBangou = "999" then
				rs.close
				set rs = nothing
				
				' RollBack処理
				Session("UDbConnection").RollbackTrans
				Session("ErrorID") = ErrMaxBangou
				Response.Redirect "../../" & Application("ErrorURL")
			else
				wBangou = cint(wBangou) + 1
			end if

			' 最新番号の0埋め処理
			Bangou = ""
			for i = 1 to 3 - len(wBangou)
				Bangou = Bangou & "0"
			next
			Bangou = Bangou & wBangou
		end if

		rs.close
		set rs = nothing


		'---------------------------
		' 登録
		'---------------------------
		' ﾃｰﾌﾞﾙ項目名の設定
		wItemID = "投稿番号,連番,企業CD,店舗CD,回答者名称,回答日,ﾀｲﾄﾙ,内容,ﾕｰｻﾞID,更新日付"

		' 項目値の設定
		wToukouNO = Session("ShosaiItemKey")
		wRenban = Bangou
        wkigyouCode = Session("ComCD")
        wtenpoCode = Session("BrcCD")
		wKaitoushaMeishou = Session("KaitoushaMeishou")
		wKaitoubi = now
		wKaitouTitle = Session("KaitouTitle")
		wKaitouNaiyou = Session("KaitouNaiyou")
		wUserID = Session("LogonID")
		wKoushinHizuke = wKaitoubi

		' ﾃｰﾌﾞﾙ項目値の設定
		wItemValue = "'" & wToukouNO & "','" & wRenban & "','" & wKigyouCode & "','" & wTenpoCode & _
					 "','" & wKaitoushaMeishou & "','" & wKaitoubi & "','" & wKaitouTitle & _
					 "','" & wKaitouNaiyou & "','" & wUserID & "','" & wKoushinHizuke & "'"

		' sql文の作成
		sql = "insert into " & Application(MyAppSubID & "ChildDataTableName") & " (" & wItemID & ") values (" & wItemValue & ")"

		' 好事例情報ﾃｰﾌﾞﾙの更新
		Session(MyAppID & "UDbConnection").Execute sql


		if err.Number <> 0 then
			' RollBack処理
			Session(MyAppID & "UDbConnection").RollbackTrans
			Session("ErrorID") = ErrDBUpdate
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
		end if
	end if
	
	' Commit処理
	Session(MyAppID & "UDbConnection").CommitTrans
%>
<table cellspacing="0" cellpadding="0" border="0">
<tr><td><img src="../Image/header/DEN-T.gif" WIDTH="776" HEIGHT="56"></td></tr>
<tr><td>&nbsp;</td></tr>
<tr><td align="left">
<table width="750" border="0" cellspacing="0" cellpadding="0">
	<tr>
	  <td width="15%" align="center">
	  <form action="<%= Application("portal") %>" method="post">
		<input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
      </form>
	  </td>
	  <td width="85%"></td>
	</tr>
</table>
</td></tr>
<tr><td align="center">
回答を書き込みました。
</td></tr>
<tr><td>&nbsp;</td></tr>
<tr><td align="center">
<form action="<%= Application(MyAppSubID & "ShosaiURL") %>" method="post">
	<input type="image" src="../Image/button/modoru.gif" value="戻る" id="image1" name="image1" WIDTH="85" HEIGHT="27">
</form>
</td></tr>
</table>
</body>
</html>
