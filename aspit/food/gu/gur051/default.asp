<%@ Language=VBScript %>
<% Option Explicit %>
<!---Revision 25.5.21 -->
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
'*  更新履歴    : 2004/05/14 Ver 001 版数を001とする  by toho大森
'*              : 2004/06/08 Rev 4.6.8 エラー処理追加、タイムアウト設定 by 山村
'*              : 2004/08/02 Rev 4.8.2 残高金額取得部の取得方法変更 by 山村
'*              : 2004/09/10 Rev 4.9.10 返品伝票 by 山村
'*              : 2009/10/15 Rev 9.10.15 表示単価の切替機能追加 by 鈴木
'*              : 2010/04/23 Rev 10.4.23 SVF帳票化対応 by 樋野
'*              : 2010/07/01 Rev 10.7.1 実行結果がlong型以上の数値の場合にエラーになるバグ修正 by yamamura
'*              : 2011/09/16 Rev 11.9.16 金額非表示、帳票タイトル選択追加対応 by y.ikematsu
'*              : Rev 14.3.28 企業名セレクトのサイズ拡大(3⇒5)、企業検索機能追加 by 森川
'*              : Rev 16.10.4 No.16_036 売掛元帳機能追加対応 by 佐藤
'*              : Rev 17.1.4 画面タイトル変更など  by 土井
'*              : Rev 17.7.28 No.17_037  売掛伝票一覧の改修(s-699) by 矢俣
'*              : Rev 19.07.18 No.18_015 軽減税率対応 by 村井
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.3.29  No.318 レスポンス改善対応（s-1144） by 横尾
'*              : Rev 24.1.24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'*              : Rev 25.5.21 V2A9-1234 売掛伝票一覧の対象日表示期間の不具合改修の件（s-1406） by メーダーヴィ
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売掛伝票一覧</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GUR051"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

    '帳合先モジュールからの遷移フラグ
    Dim xintIsChoai
    If Request("isChoai") = "1" Then
        xintIsChoai = 1
    Else
        xintIsChoai = 0
    End If

	%>
	<frameset id="fraParent" rows="280px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,400px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?isChoai=<%=xintIsChoai%>" marginheight="5px" marginwidth="5px">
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
