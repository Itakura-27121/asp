<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.24 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「物流センター在庫帳票」・初期アクセスファイル(通常ログイン)・フレーム分割
'*  備考        : 
'*  更新履歴    : 2011/04/07 Ver 001 版数を001とする  by oisi
'*              : Rev 11.6.13  by Yamamura
'*              : Rev 11.6.30  by oisi
'*              : Rev 15.12.4  No.15_054 イートアンド様向け発注支援 平均出荷数算出の対象期間を『過去2週間』⇒『過去１か月間』に変更 by 吉村
'*              : Rev 15.12.4  発注勧告数による絞込みで平均出荷数を考慮できてない不具合対応 by 高木
'*              : Rev 15.12.4  理論在庫洗い替え処理の修正 by 高木
'*              :               - 未来日の伝なし出荷数が考慮できていない不具合対応（理論在庫洗い替え処理のタイミングを変更）
'*              :               - 入荷予定数を理論在庫数に加味する改修の不備対応
'*              : Rev 16.7.13  No.16_029 検品後の入庫予定数反映制御（#587） 理論在庫の算出方法修正 by 吉村
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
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
<title>在庫帳票</title>
</head>

<%
	SESSION("PROCID") = "ggr380"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="60px,*,190px" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidTujoFlg=1" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--検索部分のファイル指定(中)-->
		<frame name="fraKensaku" scrolling="yes" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--バッチ起動部分のファイル指定(下)-->
		<frame name="fraBatch" scrolling="yes" src="batch.asp?phase=0" marginheight="5px" marginwidth="5px">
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
