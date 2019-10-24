<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
%>
<!-- Revision 11.8.23 -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/07/31 Ver 001 版数を001とする  by 柴田
'*  　　　　　　　: 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニュー予約日マスタ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
  '変数宣言
  dim aglngKigyoCd     '企業コード
  dim aglngTenpoCd     '店舗Cd
  dim agstrTenpoNm     '店舗名
  dim agstrTenpoKbn    '店舗区分

	SESSION("PROCID") = "TMF920"
		
	'メイン
	call asMain
%>

<%	
Sub asMain()
'*****************************************************************************
'関数名　　　　　: asMain()
'版数　　　　　　: 001
'機能概要　　　　: メイン処理
'引数　　　　　　: 無し
'戻り値　　　　　:
'備考　　　　　　:
'更新履歴　　　　: 2002/07/31 Ver 001 版数を001とする   by 柴田
'*****************************************************************************

	'セッションの値設定
     call cfSessionSet
	'セッションチェック
     if not cfSessionChk then exit sub

    aglngKigyoCd = Session("wk_ComCD")
    aglngTenpoCd = Session("wk_BrcCD")

     '店舗区分の取得
	Call cfConnectDatabase
    xStr="select 店舗区分 from M_店舗 where 企業CD= "& aglngKigyoCd &" and 店舗CD= "& aglngTenpoCd
    objRS.Open xStr,objConn
    agstrTenpoKbn=objRS("店舗区分")
       
  	if (agstrTenpoKbn = "1") then
  	
%>
	  <frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="125px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,400px,110px">
			<!--タイトル部分のファイル指定(左上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(右上)-->
			<frame name="fraCommand" scrolling="no" src="" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	  </frameset>
		
    <% else %>
     <frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="125px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,110px">
			<!--タイトル部分のファイル指定(左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp" marginheight="5px" marginwidth="5px">
	</frameset>
    <% end if %>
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
