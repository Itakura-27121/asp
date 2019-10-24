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
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*          　　  : 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>レシピ設定(レシピマスタ)</title>
</head>

<%
	'メイン
	call asMain
	
Sub asMain()
Dim xPix

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	if Request("radMenukbn")="0" then	
		xPix="190px"
	else
		xPix="130px"
	end if
%>
	<frameset rows="<%=xPix%>,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,350px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" marginheight="5px" marginwidth="5px" src="listrecipe.asp?
							selGyotaiList=<%=Request("selGyotaiList")%>&
							selTenpoList=<%=Request("selTenpoList")%>&
							hidmenuCd=<%=Server.URLEncode(Request("hidmenuCd"))%>&
							radOldNewKbn=<%=Request("radOldNewKbn")%>&
							radRecipeKbn=<%=Request("radRecipeKbn")%>&
							hidYoyaku=<%=Request("hidYoyaku")%>&
							radMenuKbn=<%=Request("radMenuKbn")%>&
						<%'---add-sta (Rev 9.11.30) by y.ikematsu ----%>
							hidSearchDate=<%=Request("hidSearchDate")%>" >
						<%'---- add-end (Rev 9.11.30) by y.ikematsu ----%>
							
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no"  marginheight="15px" marginwidth="5px" src="commandrecipe.asp?
							selGyotaiList=<%=Request("selGyotaiList")%>&
							selTenpoList=<%=Request("selTenpoList")%>&
							hidmenuCd=<%=Server.URLEncode(Request("hidmenuCd"))%>&
							radOldNewKbn=<%=Request("radOldNewKbn")%>&
							radRecipeKbn=<%=Request("radRecipeKbn")%>&
							hidYoyaku=<%=Request("hidYoyaku")%>&
							radMenuKbn=<%=Request("radMenuKbn")%>" >
		</frameset>
		
		<!--明細部分のファイル指定(下)-->
		<frame name="fraRecipeMeisai" scrolling="auto" marginheight="5px" marginwidth="5px" src="../null.asp">
	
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
