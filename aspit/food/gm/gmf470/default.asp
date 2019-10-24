<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: 初期画面を表示
'*  備考		:
'*  更新履歴	: 2001/03/16 Ver 001 版数を001とする  by 白石
'*				: 2001/12/13 Ver 002 諸口・相場品エラーチェックと表示方法変更  by 宮城
'*				: 2002/01/10 Ver 003 バグ修正(新単価開始日と単価の相互関係チェック)  by 山村
'*				: 2002/03/29 Rev 1.3.1 分類,名称が変更された場合企業更新ﾌﾗｸﾞを立てる  by 山村
'*				: 2002/04/08 Rev 1.4.1 ボタンを上部に追加  by 宮城
'*				: 2002/05/09 Rev 1.4.2 ボタン押下時のエラーチェック追加  by 宮城
'*				: 2002/06/28 Rev 1.4.3 更新時のチェック不備修正  by 山村
'*				: 2002/07/09 Rev 1.5.3 登録時業者食材CD・名称・ｶﾅ名称必須 by みやぎ
'*				: 2002/07/16 Rev 1.5.3 業者情報の企業情報部変更可 by みやぎ
'*				: 2002/07/16 Rev 2.5.3 食材一覧とリンク by みやぎ
'*				: 2003/05/15 Rev 3.5.15 半製品を配送部門に設定を可能にする by 山村
'*				: 2004/02/23 Rev 4.2.23 諸口を複数設定できるように変更 by 山村
'*				: 2005/03/11 Rev 5.3.11 配送区分等の追加　by Motono 
'*				: 2005/11/11 Rev 5.11.11 半製品時更新処理が正常に行われていなかった障害に対応 by 安倍
'*				: 2006/08/15 Rev 6.8.15 在庫単位が正しく表示されていないバグ修正およびその他バグ修正 by 山村
'*				: 2006/12/13 Rev 6.12.13 相場品で単価0での登録ができない不具合に対応 by 安倍
'*				: 2007/03/01 Rev 7.3.1 本部から業者食材登録しようとした際の不具合に対応 by 安倍
'*				: 2010/08/02 Rev 10.8.2 PB/NB区分を追加・商品情報登録からの登録を追加　by 神田
'*				: 2011/01/17 Rev 11.1.17 業者取扱開始日・終了日の追加、相場品区分の変更　by 神田
'*				: 2011/03/11 Rev 11.3.11 業者取扱開始日／終了日を非表示に by M.Iiduka
'*				: Rev 11.12.6 業者食材登録時に企業食材情報を表示するように修正 by 鈴木
'*　        　　: 2013/02/07 Rev 13.2.7  項目『自社管理項目』追加 by 渡邉
'*　        　	: 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'*              : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
%>

<html>
<!-- Revision 14.6.17-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>企業食材マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF470"	
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="" marginheight=5px marginwidth=5px>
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
