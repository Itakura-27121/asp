<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*  更新履歴　　　: 2006/05/24 Ver 002 一覧からのリンク時のバグ修正  by 山村
'*  更新履歴　　　: 2006/08/28 Ver 003 新規登録時の部門設定されないバグ修正  by 山村
'*  更新履歴　　　: 2011/06/15 Rev 11.6.15 店舗ログイン・更新時にJSエラーが発生するバグ修正 by M.Iiduka
'************************************************************************
%>

<html>
<!-- Revision 11.6.15 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>出庫入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGF100"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="180px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,510px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp?hidProcID=<%=Request("hidProcID")%>
			&hidSyukkobi=<%=Request("hidSyukkobi")%>
			&hidTenpoCd=<%=Request("hidTenpoCd")%>&hidTenpoNm=<%=Request("hidTenpoNm")%>
			&hidBumonCd=<%=Request("hidBumonCd")%>&hidBumonNm=<%=Request("hidBumonNm")%>"
	        marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidProcID=<%=Request("hidProcID")%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub
%>
