<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業態マスタのリストを作成
'*  備考　　　　　:
'*  更新履歴　	 : 2004/07/02 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt				'カウンタ
	Dim agintHyoujiKensu		'表示件数
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub	
	agintHyoujiKensu=15
	'SQL文
	xStr = "select M_業態.業態CD,業態名称,Case WHEN M_売上業態基本.企業CD is null THEN '　' ELSE '有' END"
	xStr = xStr & ",M_売上基本.企業CD"
	xStr = xStr & " from M_業態"
	xStr = xStr & " LEFT JOIN M_売上業態基本"
	xStr = xStr & " ON M_業態.企業CD=M_売上業態基本.企業CD"
	xStr = xStr & " AND M_業態.業態CD=M_売上業態基本.業態CD"
	xStr = xStr & " LEFT JOIN M_売上基本"
	xStr = xStr & " ON M_業態.企業CD=M_売上基本.企業CD"
	xStr = xStr & " where M_業態.企業CD = " & Session("WK_ComCD") 
	xStr = xStr & " order by M_業態.業態CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error","GMF540")
		call asErrorHTML
	case else
	'HTML文作成
		call asEdithtml
	end select
	
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	 : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値	 : 無し
'*  備考		 :
'*  更新履歴	 : 2004/07/02 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<TR height="27px">
				<TD NOWRAP align="center" valign="top">
					<INPUT type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%>
					onclick="frmBeforedata.submit();"></TD>
				<TD NOWRAP align="center" valign="top">
					<INPUT type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%>
					onclick="frmNextdata.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="2">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></form>
	<!--次ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="1">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></form>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴	 : 2004/07/02 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xHrefS
Dim xHrefE
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center" height="15px">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color="white">件数：</FONT>
			<FONT color="white"><STRONG><% = aglngTotalData %></STRONG></FONT>
			<FONT color="white">
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</FONT></TD></TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR height="15px">
		<TD width="40px" align="center" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color="white">コード</FONT></TD>
		<TD width="165px" align="center" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color="white">業態名称</FONT></TD>
		<TD width="35px" align="center" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color="white">設定</FONT></TD></TR>
	<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
		<!--業態CD-->
		<TD align="left" colspan="3">&nbsp;<a href="javascript:frmMeisai.hidGyotaiCd.value='';frmMeisai.hidGyotaiNm.value='';frmMeisai.submit();parent.fraCommand.afSetUpdEna(1);">企業基本設定</a></TD></TR>
	<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
		%>
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
<%		if isNull(agstrTblData(3,aglngCnt)) then
			xHrefS=""
			xHrefE=""
		else
			xHrefS="<a href=""javascript:frmMeisai.hidGyotaiCd.value='" & agstrTblData(0,aglngCnt) & "';frmMeisai.hidGyotaiNm.value='" & agstrTblData(1,aglngCnt) & "';frmMeisai.submit();parent.fraCommand.afSetUpdEna(1);"">"
			xHrefE="</a>"
		end if
%>
			<!--業態CD-->
			<TD align=right><%=xHrefS%><% = agstrTblData(0,aglngCnt) %><%=xHrefE%></TD>
			<!--業態名称-->
			<TD align=Left><%=xHrefS%><% = agstrTblData(1,aglngCnt) %><%=xHrefE%></TD>
			<!--設定-->
			<TD align=center><% = agstrTblData(2,aglngCnt) %></TD></TR>
		<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidGyotaiNm" value="">
			<input type="hidden" name="hidGyotaiCd"></form>
		<form action="list.asp" method="POST" name="frmList" target="_self" onsubmit="return false"></form>
	</TABLE>
	<font color=red><b>注1)</b> 業態単位の設定を行うには企業の基本設定を先に設定する必要があります</font><br>
	<font color=red><b>注2)</b> 基本設定と同じ設定の業態は別途設定をする必要はありません</font>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
		検索をやり直してください。</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>