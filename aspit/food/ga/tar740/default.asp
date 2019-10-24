<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴　　	: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'*  　　　　		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
%>
<html>
<!-- Revision 11.8.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上分類別集計表</title>
</head>


<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "TAR740"
	'メイン
	call asMain
	
Sub asMain()

	Dim apintTenpoKbn
	Dim xSql

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 画面の使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))
	
	
	'店舗区分取得	
	xSql = "select 店舗区分 from M_店舗 "
	xSql = xSql & "where 企業CD=" & Session("wk_ComCD") 
	xSql = xSql & "  and 店舗CD=" & Session("wk_BrcCD")
 
	Select Case cfGetSearchData(xSql,apintTenpoKbn,true)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "asMain(default.asp):" & err.Description & "【SQL】" & xSql, "Error","tar740")
		exit sub
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(2)
		exit sub
	case SQL_SUCCESS
	end select
	
	if cstr(apintTenpoKbn) = "1" then
	%>
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<%else%>
	<frameset rows="120px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<%end if%>
		<frameset cols="*,550px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidTenpoKbn=<%=apintTenpoKbn%>" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
<%
Sub asErrorHTML(ByVal vErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16　新規作成 by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = vErrCd %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
	
<%
End Sub
%>