<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名: list.asp
'*  版数　　　: 001
'*  機能概要　: 小口仕入先マスタの一覧画面を作成
'*  備考　　　:
'*  更新履歴　: 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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

//明細表示用
function afDataSend(xCd)
{
	//明細表示用
	frmMeisai.hidKoguchiShiiresakiCd.value = xCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	frmList.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</SCRIPT>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt			'カウンタ
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
		
	'SQL文
	xStr = "select 小口仕入先CD,小口仕入先名称 from M_小口仕入先 where 企業CD = " & Session("wk_ComCD") 
	xStr = xStr & " order by 小口仕入先CD"
		
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得（表示件数：10件固定）
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),10,aglngRcdNum,aglngTotalData,agstrTblData,true)

	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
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
'*  関数名	  : Sub asEdithtml() 
'*  版数	  : 001
'*  機能概要  : 検索データ表示HTML文作成
'*  引数	  : 無し
'*  戻り値	  : 無し
'*  備考	  :
'*  更新履歴　: 2011/04/08 Ver 001 版数を001とする  by 高木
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
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick=frmBeforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick=frmNextdata.submit();></TD></TR>
		</TABLE>
	<%
	end if
	
	'結果表示	
	call asKekkaTbl
	%>
	
	<!--戻るボタン用フォーム-->
	<FORM action="list_koguchi.asp" method="post" name="frmBeforedata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
	</form>
	<!--次ボタン用フォーム-->
	<FORM action="list_koguchi.asp" method="post" name="frmNextdata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
	</form>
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
'*  更新履歴　: 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
		<TD width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>小口仕入先名</FONT></TD></TR>
	<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
		%>
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--■小口仕入先CD-->
			<TD width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></TD>
			<!--■小口仕入先名称-->
			<TD width=190px><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></TD></TR>
		<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
		<form action="meisai_koguchi.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidKoguchiShiiresakiCd"></form>
			<input type="hidden" name="hidKoguchiShiiresakiNm"></form>
	</TABLE>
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
'*  更新履歴　: 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>登録データはありませんでした</FONT></STRONG>
		</CENTER>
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
'*  更新履歴　: 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
		検索をやり直してください。</FONT></STRONG>
		<P>
		<FORM action="list_koguchi.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
		</FORM>
		</CENTER>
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
'*  更新履歴　: 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list_koguchi.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
		</FORM>
		</CENTER>
	</body>
	</html>
	<%
end sub
%>