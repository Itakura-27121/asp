<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.5 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by山本
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2002/04/09 Ver 003 日付指定追加　by 宮城
'*              : 2002/04/24 Rev 1.2.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2004/01/19 Rev 4.1.19 改ページ条件の追加  by 山村
'*              : 2004/06/25 Ver 4.6.25 部門名表示対応  by toho大森
'*              : 2008/04/19 Rev 8.4.19 ActiveReport2化 by 安倍
'*              : 2009/02/20 Rev 9.2.20 帳票のﾜｰｸ作成部、ｽﾄｱﾄﾞからASPに移植 by 大庭
'*              : 2009/05/02 Rev 9.5.2 タイトル誤字修正 by 山村
'*              : 2010/03/17 Ver 010 SVF化 by 鈴木
'*              : Rev.11.6.22 CK在庫管理対応 by 田坂
'*              : Rev.12.2.3  明細表示ボタンの制御処理追加 by 土井
'*              : Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 12.8.21 gjf029ダウンロード機能追加 by 酒匂
'*              : Rev 12.9.12 【案件No.12_016】発注コメント機能追加対応 by tamura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script language="javascript">
<!--

history.forward(); 

-->
</script>

<title><%=P_CON_TITLE%></title>
</head>

<%
	SESSION("PROCID") = P_CON_PROGRAM_ID_SHIIRE
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
'	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="160px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="300px,*,130px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
		<!--検索部分のファイル指定(上右)-->
		<frame name="fraKensaku" scrolling="no"
		 src="kensaku.asp?hidSelectKigyoCd=<%=Request("hidKigyoCd")%>&hidHattyubi=<%=Request("hidHattyubi")%>
						&hidKigyouNm=<%=Server.URLEncode(Request("hidKigyouNm"))%>&hidShimeTime=<%=Request("hidShimeTime")%>
						&hidTaisyoTnp=<%=Request("hidTaisyoTnp")%>&hidrdoJyoken=<%=Request("hidrdoJyoken")%>&hidHattyuCommentKubun=<%=request("hidHattyuCommentKubun")%>" marginheight=5px marginwidth=5px>
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no"
		 src="command.asp?hidSelectKigyoCd=<%=Request("hidKigyoCd")%>&hidHattyubi=<%=Request("hidHattyubi")%>
						&hidKigyouNm=<%=Request("hidKigyouNm")%>" marginheight=5px marginwidth=5px>
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
<%
End Sub
%>
