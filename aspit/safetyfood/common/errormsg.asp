<%@ Language=VBScript %>
<%
'************************************************************************
'*  モジュール名　: errorselect.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラーページへ移動
'*  備考　　　　　: 
'*  更新履歴　　　: 2000/12/19 Ver 001 版数を001とする  by 志藤
'*                : 2006/02/15 Rev 6.2.15 画面制御時エラーを追加 by 安倍
'************************************************************************

select case Request("errorCd")
case 0
'セッションタイムアウトエラー
	call SessionOut
case 1
'ログインIDに関係するデータエラー
	call SessionOut
'	call LoginOut
case 2
'マスタにデータが存在しないエラー
	call MasterOut
case 3
' 使用できない画面を表示しようとしたエラー
	Call EnableScreenError
end select
%>

<%
Sub SessionOut()
'************************************************************************
'*  関数名　　: Sub SessionOut() 
'*  版数　　　: 001
'*  機能概要　: セッションタイムアウト時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
	'HTML作成
	%>
	<HTML>
	<HEAD>
	<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="ss_error.css">
	<TITLE>セッションタイムアウト</TITLE>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</HEAD>
	<BODY>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
	<CENTER><FONT color=Red><b>セッションは30分間無操作で切断されます。<BR>
	お手数ですが、再度ログインしてください。</b></FONT>
	<P>
	<FORM action="../manage/login/default.asp?menu=0" method="post" id=form1 name=form1>
	<!--<INPUT type="submit" value="ログイン画面へ(期間限定)" style="HEIGHT: 25px; WIDTH: 160px" id=submit1 name=submit1>
	-->
	
	<INPUT type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px"
	onclick="top.window.close();">
	</FORM>
	</CENTER>
	</TD></TR></TABLE>
	</BODY>
	</HTML>
	<%
End sub
%>

<%
Sub LoginOut()
'************************************************************************
'*  関数名　　: Sub LoginOut() 
'*  版数　　　: 001
'*  機能概要　: ログインIDに関係するデータエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
	'HTML作成
	%>
	<HTML>
	<HEAD>
	<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="ss_manage.css">
	<TITLE>ログイン情報エラー</TITLE>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</HEAD>
	<BODY>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
	<CENTER><FONT color=red><b>ログインIDに関係するデータに異常がおこりました。<BR>
	管理者にお問い合わせください。</b></FONT>
	<P>
	<FORM action="../manage/login/default.asp?menu=0" method="post" id=form1 name=form1>
<!--	<INPUT type="submit" value="ログイン画面へ" style="HEIGHT: 25px; WIDTH: 110px" id=submit1 name=submit1>-->
	<INPUT type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px"
	onclick="top.window.close();" id=button1 name=button1>
	</FORM>
	</CENTER>
	</TD></TR></TABLE>
	</BODY>
	</HTML>
	<%
End sub
%>

<%
Sub MasterOut()
'************************************************************************
'*  関数名　　: Sub MasterOut() 
'*  版数　　　: 001
'*  機能概要　: マスタにデータが存在しないエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
	'HTML作成
	%>
	<HTML>
	<HEAD>
	<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="ss_manage.css">
	<TITLE>マスタデータ未存在エラー</TITLE>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</HEAD>
	<BODY>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
	<CENTER><FONT color=red><b>処理に必要なデータがマスタに存在しません。<BR>
	管理者にお問い合わせください。</b></FONT>
	<P>
	<form action="../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰへ戻る" style="HEIGHT: 25px; WIDTH: 110px" id=submit1 name=submit1>
	</FORM>
	</CENTER>
	</TD></TR></TABLE>
	</BODY>
	</HTML>
	<%
End sub
%>

<%
Sub EnableScreenError()
'************************************************************************
'*  関数名　　: Sub EnableScreenError() 
'*  版数　　　: 001
'*  機能概要　: 使用できない画面を表示させようとした場合のエラー画面
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Rev 6.2.15 新規作成 by 安倍
'************************************************************************
	'HTML作成
	%>
	<HTML>
	<HEAD>
	<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="ss_error.css">
	<TITLE>使用不可画面呼出エラー</TITLE>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</HEAD>
	<BODY>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
	<CENTER><FONT color=white><b>現在のログインユーザではご利用できません。</b></FONT>
	<P>
	<form 
	<%if trim(Request("FdbFlg"))="1" then%>
		action="../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" 
	<%else%>
		action="../../food/menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" 
	<%end if%>
	method="POST" name="frmMunu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰへ戻る" style="HEIGHT: 25px; WIDTH: 110px" id=submit1 name=submit1>
	</FORM>
	</CENTER>
	</TD></TR></TABLE>
	</BODY>
	</HTML>
	<%
End sub
%>
