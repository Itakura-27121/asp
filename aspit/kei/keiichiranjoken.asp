<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' タイトル  ：SQL文作成（掲示板）
' ファイル名：KEIIchiranJoken.asp
' 処理内容  ：一覧表示するSQL文を作成する
' 備考      ：
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>
<!-- #include file="./InitProc.inc" -->
<!-- #include file="../AspitConst.inc" -->
<!-- この行はＡＰ生成ウィザードで作成される -->
<HTML>
<HEAD>
<META http-equiv="Content-Type" content="text/html; charset=shift_jis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
</HEAD>

<BODY>
<%
	' 初期値
	MyAppSubID = "KEI"
    MyCBSearchName = "KEI"

	' 入力項目受け取り
    Session("S_Keyword") = Request.Form("S_Keyword")
	Session("S_ALL") = Request.Form("S_ALL")
	Session("S_Title") = Request.Form("S_Title")
	Session("S_Naiyou") = Request.Form("S_Naiyou")
	Session("S_Toukousha") = Request.Form("S_Toukousha")
	Session("S_dropdownYearF") = Request.Form("S_dropdownYearF")
	Session("S_dropdownMonthF") = Request.Form("S_dropdownMonthF")
	Session("S_dropdownDayF") = Request.Form("S_dropdownDayF")
	Session("S_dropdownYearT") = Request.Form("S_dropdownYearT")
	Session("S_dropdownMonthT") = Request.Form("S_dropdownMonthT")
	Session("S_dropdownDayT") = Request.Form("S_dropdownDayT")
	Session("S_Sentaku") = Request.Form("S_Sentaku")    

	S_DATEFLG = ""			'「年」「月」「日」のどれがセットされているかチェック
	' 日付型のチェックＦｒｏｍ側
	if Session("S_dropdownYearF") = "0" then
		S_DateF = ""
		S_DATEFLG = "YYYYMMDD"
	elseif Session("S_dropdownYearF") <> "0" and Session("S_dropdownMonthF") = "0" and Session("S_dropdownDayF") = "0" then
		S_DateF = Session("S_dropdownYearF") & "/01/01"
		S_DATEFLG = "MMDD"
	elseif Session("S_dropdownYearF") <> "0" and Session("S_dropdownMonthF") <> "0" and Session("S_dropdownDayF") = "0" then
		S_DateF = Session("S_dropdownYearF") & "/" & Session("S_dropdownMonthF") & "/01"
		S_DATEFLG = "DD"
	else
		S_DateF = Session("S_dropdownYearF") & "/" & Session("S_dropdownMonthF") & "/" & Session("S_dropdownDayF")
		S_DATEFLG = ""
	end if
	if isdate(S_DateF) then
		Session("S_DateFlagF") = "OK"
	else
		if Session("S_dropdownYearF") = "0" and Session("S_dropdownMonthF") = "0" and Session("S_dropdownDayF") = "0" then
			Session("S_DateFlagF") = "OK"		'年月日が未入力の場合はＯＫとする
		else
			Session("S_DateFlagF") = "NG"
		end if
	end if

	' 日付型のチェックＴＯ側
	if Session("S_dropdownYearT") = "0" and Session("S_dropdownMonthT") = "0" and Session("S_dropdownDayT") = "0" then
		S_DATET = ""
	elseif Session("S_dropdownYearT") <> "0" and Session("S_dropdownMonthT") = "0" and Session("S_dropdownDayT") = "0" then
		S_DateT = Session("S_dropdownYearT") & "/12/31"
	elseif Session("S_dropdownYearT") <> "0" and Session("S_dropdownMonthT") <> "0" and Session("S_dropdownDayT") = "0" then
		S_DateT = Session("S_dropdownYearT") & "/" & Session("S_dropdownMonthT") & "/01"
		S_DateT = DateAdd("M",1,S_DateT)
		S_DateT = DateAdd("D",-1,S_DateT)
	elseif Session("S_dropdownYearT") <> "0" and Session("S_dropdownMonthT") <> "0" and Session("S_dropdownDayT") <> "0" then
		S_DateT = Session("S_dropdownYearT") & "/" & Session("S_dropdownMonthT") & "/" & Session("S_dropdownDayT")
	else
		S_DateT = ""
	end if

	if isdate(S_DateT) then
		Session("S_DateFlagT") = "OK"
	else
		if Session("S_dropdownYearT") = "0" and Session("S_dropdownMonthT") = "0" and Session("S_dropdownDayT") = "0" then
			Session("S_DateFlagT") = "OK"		'年月日が未入力の場合はＯＫとする
		else
			Session("S_DateFlagT") = "NG"
		end if
	end if

	'カレンダーチェック
	if S_DateF <> "" and S_DateT <> "" then 
		if (IsDate(S_DateF) = False) or IsDate(S_DateT) = False then

			Session("S_DateFlagF") = "NG2"
			Session("S_DateFlagT") = "NG2"

		else
		
			if (CDate(S_DateF)-CDate(S_DateT)) > 0 then
				Session("S_DateFlagF") = "NG2"
				Session("S_DateFlagT") = "NG2"
			end if
	
		end if
	end if

	'=================
	'sql文作成
	'=================

	if Session("S_DateFlagF") = "NG" OR Session("S_DateFlagT") = "NG" OR Session("S_DateFlagF") = "NG2" then
		sql = Session("sql_where")		'Where句の初期値
	else
		'チェックＯＮなら絞り込み
		if Session("S_Sentaku") = "1" then
			sql = Session("sql_where")		'Where句に追加
			MyJoin = "AND ("                'チェックボックス結合子の設定　"AND" または "OR"
		else
			sql = ""		'Where句の初期値
			MyJoin = " ("
		end if	
	
		
		'日付セット
		if S_DateF <> "" and S_DateT <> "" then
			sqldate = "投稿日 Between '" & S_DateF & " 00:00:00' And '" & S_DateT & " 23:59:59' "
		elseif S_DateF <> "" and S_DateT = "" then
			sqldate = "投稿日 >= '" & S_DateF & " 00:00:00'"
		elseif S_DateF = "" and S_DateT <> "" then
			sqldate = "投稿日 <= '" & S_DateT & " 23:59:59'"
		else
			sqldate = "(投稿日 between DATEADD(month,-" & ConHyoujiKikan & ",getdate()) and getdate())"
		end if
		
		'キーワードセット
		if Session("S_Keyword") <> "" then
			'タイトル用セット
			if Session("S_Title") = "1" then
				sql = sql & MyJoin & " ﾀｲﾄﾙ Like '%" & Session("S_Keyword") & "%' "
				MyJoin = "OR"
			end if
			'内容用セット
			if Session("S_Naiyou") = "1" then
				sql = sql & MyJoin & " 内容 Like '%" & Session("S_Keyword") & "%' "
				MyJoin = "OR"
			end if
			'投稿者用セット
			if Session("S_Toukousha") = "1" then
				sql = sql & MyJoin & " 投稿者名称 Like '%" & Session("S_Keyword") & "%' "
				MyJoin = "OR"
			end if
			'ﾁｪｯｸﾎﾞｯｸｽ条件が一つでもセットされている場合は、（）でOR条件を囲む
			if MyJoin = "OR" then
				sql = sql & ") "
			end if

		end if

	end if
	if sql = "" then
		Session("sql_where") = sql & sqldate
	else
		Session("sql_where") = sql & " and " & sqldate
	end if
	
	Session("sql_where_display") = ""

	Response.Redirect Application(MyAppSubID & "IchiranURL")
%>
</BODY>
</HTML>
