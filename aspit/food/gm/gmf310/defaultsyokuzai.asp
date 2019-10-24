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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 第三食材選択初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/21 Ver 001 版数を001とする  by 林田
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*          　　  : 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<SCRIPT Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化
//-->
</SCRIPT>

<title>食材設定(レシピマスタ)</title>
</head>

<%
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="225px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	
		<frameset cols="*,420px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="listsyokuzai.asp?
														selGyotaiList=<%=Request("selGyotaiList")%>&
														selTenpoList=<%=Request("selTenpoList")%>&
														hidOpenPhase=<%=Request("hidOpenPhase")%>&
														hidLikeNm=<%=Request("hidLikeNm")%>&
														hidYoyaku=<%=Request("hidYoyaku")%>&
														radMenuKbn=<%=Request("radMenuKbn")%>&
														hidmenuCd=<%=Server.URLEncode(Request("hidmenuCd"))%>&
														hidWkTime=<%=Request("hidWkTime")%>" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		
		<!--明細部分のファイル指定(下)-->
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
