<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.29 -->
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
'*  更新履歴    : 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*              : 2009/07/10 Rev 9.7.10 複数店舗検索対応､閉店非表示対応､店舗ﾛｸﾞｲﾝ時ﾊﾟﾀｰﾝ表示条件変更対応 by 大庭
'*              : 2012/03/26 Rev 12.3.26 レスポンス改善 by 山村
'*              : Rev 12.3.27 レスポンス改善 by 田坂
'*              : Rev 12.12.13 ﾊﾞｸﾞ修正(ﾊﾟﾀｰﾝ登録時のDBｴﾗｰ、ﾊﾟﾀｰﾝ表示時の集計項目背景色不正)
'*              :              ﾊﾟﾀｰﾝ未登録時のﾀﾞｳﾝﾛｰﾄﾞ処理ｴﾗｰ(DBｴﾗｰ)を修正
'*              :              ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正
'*              :              DLﾊﾟﾀｰﾝ名、DLﾌｧｲﾙ名の禁則文字チェック追加                  by 高木
'*              : Rev 15.6.1   PF売上実績DLの原価表示対応 by 八太 
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上ダウンロード</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>
<%
	SESSION("PROCID") = "GAF670"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))


%>
	
	<!--検索部分のファイル指定(左上)-->
		
			<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
				<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" rows="*">
					<!--タイトル部分のファイル指定(右上)-->
					<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
					<!--コマンドボタン部分のファイル指定(左下)-->
					<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
				</frameset>

				<frameset  cols="280px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
					<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" marginheight=5px marginwidth=5px>
					<!--明細部分のファイル指定(右)-->
			<% if cint(Session("wk_ComType"))<>4 then	%>					
					<frameset rows="215px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<% else	%>
					<frameset rows="70px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<% end if	%>			
						<frame name="fraSearch" scrolling="no" src="search.asp" marginheight=5px marginwidth=5px>
						<frameset cols="330px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
							<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
							<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
						</frameset>
					</frameset>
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
end sub
%>
