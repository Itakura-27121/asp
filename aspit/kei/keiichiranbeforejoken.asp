<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' タイトル  ：検索（掲示板）
' ファイル名：KEIIchiranBeforeJoken.asp
' 処理内容  ：メニュー画面より一覧表示をする前に行う処理
' 備考      ： 
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>

<!-- #include file="./InitProc.inc" -->
<!-- #include file="../AspitConst.inc" -->

<!-- この行はＡＰ生成ウィザードで作成される -->
<%
	MyAppSubID = "KEI"
	MyAppSubName = "掲示板"
	sql = "(投稿日 between DATEADD(month,-" & ConHyoujiKikan & ",getdate()) and getdate())"
%>
<HTML>
<HEAD>
<META http-equiv="Content-Type" content="text/html; charset=shift_jis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
</HEAD>

<BODY>
<%
	' 一覧表示行数のｾｯﾄ
	Session("PageLine") = 0
	' 並び替えｷｰのｾｯﾄ
	for i = 1 to 3
		Session("SortItem" & i) = ""
		Session("SortJun" & i) = ""
	next

    ' 条件用セッション変数をクリア
    Session("S_Keyword") = ""
    Session("S_ALL") = ""
    Session("S_Title") = ""
    Session("S_Naiyou") = ""
	Session("S_Toukousha") = ""
	Session("S_Toukou") = ""
	Session("S_dropdownYearF") = 0
	Session("S_dropdownMonthF") = 0
	Session("S_dropdownDayF") = 0
	Session("S_dropdownYearT") = 0
	Session("S_dropdownMonthT") = 0
	Session("S_dropdownDayT") = 0
	Session("S_Sentaku") = ""

	Session("S_DateFlagF") = "OK"
	Session("S_DateFlagT") = "OK"

    Session("S_Flg") = 0

	Session("SortItem") = ""	'一覧並び替え項目ｸﾘｱ
	Session("sql_where") = sql
	Session("sql_where_display") = ""
	Session("sql_date") = ""

	' 新着情報・ニュースのフラグをクリア
	session("Whatsnew") = ""
	' 投稿承認のフラグをクリア
	Session("ToukouShounin") = ""
	Response.Redirect Application(MyAppSubID & "IchiranURL")
%>
</BODY>
</HTML>
