<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.7 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2000/02/23 Ver 001 版数を001とする  by 中本
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2001/11/16 Ver 003 締時間変更による修正　by 山村
'*              : 2001/02/20 Ver 1.3.2 相場品区分チェックのバグ修正　by 山村
'*              : 2002/09/09 Ver 1.5.2 自社仕入先CD追加　by 宮城
'*              : 2003/12/05 Ver 3.12.5 発注締時間を初期値は発注切替日に変更　by 山村
'*              : 2004/01/29 Ver 4.1.29 発注区分の名称変更　by 山村
'*              : 2005/10/21 Ver 5.10.21 支払通知書明細区分の初期表示修正　by 山村
'*              : 2008/07/16 Ver 8.7.16 FC請求ロイヤリティ計算対応 by M.Iiduka
'*              : 2011/02/22 Ver 11.2.22 FC請求改善 by 神田
'*              : 2011/04/22 Ver 11.4.22 項目"項目名1","項目名2","項目名3"を追加 by 神田
'*              : 2011/08/05 Ver 11.8.5 住所入力がある場合、郵便番号は必須入力とする by 鈴木
'*              : Rev 19.3.8 No.18_015 軽減税率対応(s-57) 仕入請求率,値引率の処理を削除、税率区分の処理を追加 by 田原
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>FC管理マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMFD50"
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<frameset rows="*,65px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--検索部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset rows="80px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(右上)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--明細部分のファイル指定(右)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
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
