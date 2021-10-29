<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.10.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2002/06/10 Rev 1.2.1 FAX業者を条件よりはずす By J.Yamaguchi
'*              : 2002/11/21 Rev 1.4.1 未検品･未出荷の色分け By Yamamura
'*              : 2003/03/25 Rev 1.5.1 買掛月度での照合対応　by toho大森
'*              : 2004/01/08 Rev 4.1.8 初期表示日付のバグ修正　by 山村
'*              : 2004/01/27 Rev 4.1.27 新規伝票検索機能追加　by 山村
'*              : 2005/11/09 Rev 5.11.11 検索条件に店舗選択を追加 by 安倍
'*              : 2007/01/23 Rev 7.1.19 FCザー対応 by 香山
'*              : 2008/01/10 Rev 8.1.10 SQLServer2005互換性モードでの不具合に対応 by 安倍
'*              : Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*              : Rev 19.5.08 軽減税率対応(s-57)のため処理を追加 by 小川
'*              : Rev 20.8.26  No.152 PHPバージョンアップ（s-1065） POPUP起動対応 by 鈴木
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>買掛照合</title>
</head>

	<SCRIPT Language="JavaScript">
		<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
		-->
	</SCRIPT>

<%
	SESSION("PROCID") = "GKF120"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

    'POPUPﾌﾗｸﾞ
    Dim hdnParFlg
    hdnParFlg = Request("hdnParFlg")
	%>
<%	If Session("WK_COMTYPE") = 3 Then %>
	<!-- 本部起動時 -->
	<!--<frameset rows="180px,*" frameborder="YES" border="1" framespacing="1" cols="*">-->
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
<%	Else %>
	<!-- 店舗起動時 -->
	<frameset rows="150px,*" frameborder="YES" border="1" framespacing="1" cols="*">
<%	End If %>
	
		<frameset cols="*,450px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp?hdnParFlg=<%=hdnParFlg%>" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hdnParFlg=<%=hdnParFlg%>" marginheight="15px" marginwidth="5px">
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
