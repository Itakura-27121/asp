<%@ Language=VBScript %><% Option Explicit %>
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
'*  更新履歴    : 2001/03/16 Ver 001 版数を001とする  by 白石
'*              : 2001/12/13 Ver 002 諸口・相場品関連変更  by 宮城
'*              : 2001/12/25 Rev 1.1.2 新規登録時のバグ修正  by 山村
'*              : 2002/03/14 Rev 1.2.2 業者＊＊対応　By J.Yamaguchi
'*              : 2002/04/08 Rev 1.4.2 ボタンを上部に追加 by 宮城
'*              : 2002/04/15 Rev 1.5.2 分類、名称が変更の場合は自動承認しない by 山村
'*              : 2002/07/09 Rev 1.7.3 業者食材CDを常に入力可 by みやぎ
'*              : 2002/07/20 Rev 1.7.3 日付項目の[年]をテキスト形式に変更 by みやぎ
'*              : 2003/09/24 Rev 3.9.24 企業食材名称の制御 by 山村
'*              : 2003/11/19 Rev 3.11.19 Javaエラー表示の修正 by 山村
'*              : 2004/02/23 Rev 4.2.23 複数諸口を登録できるように変更 by 山村
'*              : 2005/04/07 Rev 5.4.7 単価および入り数のマイナス入力のチェック追加 by 山村
'*              : 2009/05/21 Rev 9.5.21 FDB関連情報表示の初期値変更 by 土井
'*              : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*              : 2009/10/01 Rev 9.10.1 相場品の場合に企業反映日付がNULL登録されるバグ修正 by M.Iiduka
'*              : 2009/10/20 Rev 9.10.20 商品関連付使用有無区分 by Seike
'*              : 2010/08/05 Rev10.8.5 相場品区分を非表示
'*              :						商品情報登録からの遷移情報を追加　by 神田
'*              : 2010/08/09 Rev 10.8.9 取扱商品ﾏｽﾀからの遷移情報を追加　by 神田
'*              : 2011/01/17 Rev 11.1.17 企業食材CD必須解除/相場品(通常)削除/業者取扱開始日・業者取扱終了日追加対応 by 西野
'*              : 2011/03/18 Rev 11.3.18 2度おし制御追加 by 山村
'*              : 2011/07/09 Rev 11.7.09 相場品チェックでメッセージがが空白になるバグ修正 by 山村
'*              : 2011/08/05 Rev 11.8.5 本部単価のチェック処理を修正(固定金額以外で0が許可されていた) by M.Iiduka
'*              :                       「諸口」or「相場品で企業承認がされていない」の場合、更新時エラー
'*              :                       売価を""にした際のチェックメッセージの項目名まちがいを修正(10⇒売価)
'*              : Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'*              : Rev 12.3.19  相場品 かつ 項目変更なし かつ 修正日付 <= 企業反映日付 の場合のみ承認済みに更新するように修正　by 土井
'*              : Rev 13.3.5 前回店舗新売価のラベル修正 by 鈴木
'*              : Rev 13.5.10 未承認食材のオーダーブック登録対応 by 佐藤
'*							  半角カンマ登録不可機能追加 
'************************************************************************
%>

<html>
<!-- Revision 13.5.10-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>業者食材マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF210"
		
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
'---Rev 10.8.5-------s
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
'---Rev 10.8.5-------s

	%>
	<frameset cols="287px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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