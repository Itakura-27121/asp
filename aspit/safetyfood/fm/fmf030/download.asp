<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : download.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 商品情報登録依頼CSV実行
'*  備考　　　　　:
'*  更新履歴　　　: 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*  　　　　　	  : 2009/10/30 Rev 9.10.30 項目【業者食材コード】追加 by Seike
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
     
      parent.window.opener.parent.fraCommand.afDisOffKensaku();
}

-->
</script>

<%

Dim agstrSessionID          'SESSIONID
Dim agstrDateTime           '引継日時

	'ﾒｲﾝ
	call Main
	
Sub Main()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(download.asp)" & err.Description, "Error","fmf030")
		exit sub
	end if
	
	agstrSessionID	= Request("hidSessionID")		'ｾｯｼｮﾝID
	agstrDateTime	= Request("hidDateTime")		'引継現在日時
		
	'CSV出力
	if not(afDownLoad) then exit sub
	
	'DB接続解除
	call cfCloseDatabase

end sub
%>

<%
function afDownLoad()
'************************************************************************
'*  関数名　　: afDownLoad() 
'*  版数　　　: 001
'*  機能概要　: ダウンロード実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/01/20 Rev 8.12.15 新規作成  by 北原
'*  　　　　　: 2009/10/30 Rev 9.10.30 項目【業者食材コード】の追加 by Seike
'************************************************************************
Dim apintRecCnt
Dim agstrCsvData()

Dim apstrHeadder(1,6)	'ﾍｯﾀﾞｰ情報
	
	afDownLoad = false	'戻り値初期化
	
	'**ﾍｯﾀﾞｰ情報**
	apstrHeadder(0, 0)="メーカーコード"
	apstrHeadder(0, 1)="メーカープライベートコード"
	apstrHeadder(0, 2)="共通商品コード"
	apstrHeadder(0, 3)="商品名称"
	'■Rev9.10.30	add-sta■
	apstrHeadder(0, 4)="業者食材コード"
	apstrHeadder(0, 5)="業者食材名称"
	apstrHeadder(0, 6)="規格"
	'■by Seike		add-end■
	apstrHeadder(1, 0)="0"
	apstrHeadder(1, 1)="0"
	apstrHeadder(1, 2)="0"
	apstrHeadder(1, 3)="0"
	apstrHeadder(1, 4)="0"
	apstrHeadder(1, 5)="0"
	apstrHeadder(1, 6)="0"
	'**ﾃﾞｰﾀ取得**	
	xStr = "SELECT DISTINCT "
	xStr = xStr & "FDB商品業者食材情報.メーカーコード, "
	xStr = xStr & "FDB商品業者食材情報.メーカープライベートコード, "
	xStr = xStr & "FDB商品業者食材情報.共通商品コード, "
	xStr = xStr & "FDB商品業者食材情報.FDB商品名称, "
	'■Rev9.10.30	add-sta■
	xStr = xStr & "FDB商品業者食材情報.業者食材CD, "
	'■by Seike		add-end■
	xStr = xStr & "FDB商品業者食材情報.業者食材名称, "
	xStr = xStr & "FDB商品業者食材情報.規格, "
	xStr = xStr & "FDB商品業者食材情報.送信先, "
	xStr = xStr & "FDB商品業者食材情報.コメント, "
	xStr = xStr & "FDB商品業者食材情報.発信元 "
	xStr = xStr & "FROM "
	xStr = xStr & "(SELECT "
	xStr = xStr & "CASE WHEN WM_FDB商品業者食材情報.メーカーコード <> '' AND WM_FDB商品業者食材情報.メーカーコード IS NOT NULL THEN WM_FDB商品業者食材情報.メーカーコード ELSE FDB商品情報.メーカーコード END メーカーコード, "
	xStr = xStr & "CASE WHEN WM_FDB商品業者食材情報.メーカープライベートコード <> '' AND WM_FDB商品業者食材情報.メーカープライベートコード IS NOT NULL THEN WM_FDB商品業者食材情報.メーカープライベートコード ELSE FDB商品情報.メーカープライベートコード END メーカープライベートコード, "
	xStr = xStr & "CASE WHEN WM_FDB商品業者食材情報.共通商品コード <> '' AND WM_FDB商品業者食材情報.共通商品コード IS NOT NULL THEN WM_FDB商品業者食材情報.共通商品コード ELSE FDB商品情報.共通商品コード END  共通商品コード, "
	xStr = xStr & "CASE WHEN WM_FDB商品業者食材情報.FDB商品名称 <> '' AND WM_FDB商品業者食材情報.FDB商品名称 IS NOT NULL THEN WM_FDB商品業者食材情報.FDB商品名称 ELSE FDB商品情報.商品名・長 END FDB商品名称, "
	'■Rev9.10.30	add-sta■
	xStr = xStr & "WM_FDB商品業者食材情報.業者食材CD, "
	'■by Seike		add-end■
	xStr = xStr & "WM_FDB商品業者食材情報.業者食材名称, "
	xStr = xStr & "WM_FDB商品業者食材情報.規格, "
	xStr = xStr & "WM_FDB商品登録依頼情報.送信先, "
	xStr = xStr & "WM_FDB商品登録依頼情報.コメント, "
	xStr = xStr & "WM_FDB商品登録依頼情報.発信元 "
	xStr = xStr & "FROM WM_FDB商品業者食材情報 "
	xStr = xStr & "LEFT JOIN WM_FDB商品登録依頼情報 ON "
	xStr = xStr & "WM_FDB商品業者食材情報.SESSIONID=WM_FDB商品登録依頼情報.SESSIONID AND "
	xStr = xStr & "WM_FDB商品業者食材情報.作成日時=WM_FDB商品登録依頼情報.作成日時 "
	xStr = xStr & "LEFT JOIN M_FDB商品関連 全企業FDB商品関連 ON "
	xStr = xStr & "WM_FDB商品業者食材情報.業者食材CD=全企業FDB商品関連.業者食材CD AND "
	xStr = xStr & "WM_FDB商品業者食材情報.業者CD=全企業FDB商品関連.業者CD AND "	
	xStr = xStr & "全企業FDB商品関連.企業CD=0 "
	xStr = xStr & "LEFT JOIN M_FDB商品情報_商品基本他 FDB商品情報 ON "
	xStr = xStr & "FDB商品情報.業者CD= ( CASE WHEN 全企業FDB商品関連.FDBFLG=1 THEN 0 ELSE 全企業FDB商品関連.業者CD END ) AND "
	xStr = xStr & "全企業FDB商品関連.メーカーコード=FDB商品情報.メーカーコード AND "	
	xStr = xStr & "全企業FDB商品関連.メーカープライベートコード=FDB商品情報.メーカープライベートコード AND "
	xStr = xStr & "全企業FDB商品関連.共通商品コード=FDB商品情報.共通商品コード "
	xStr = xStr & "WHERE WM_FDB商品業者食材情報.SESSIONID='" & agstrSessionID & "' AND "
	xStr = xStr & "WM_FDB商品業者食材情報.作成日時='" & agstrDateTime & "' AND "
	xStr = xStr & "WM_FDB商品業者食材情報.選択ﾌﾗｸﾞ=1 "
	xStr = xStr & "UNION "
	xStr = xStr & "SELECT WM_FDB商品業者食材情報.全企業メーカーコード メーカーコード,  "
	xStr = xStr & "WM_FDB商品業者食材情報.全企業メーカープライベートコード メーカープライベートコード, "
	xStr = xStr & "WM_FDB商品業者食材情報.全企業共通商品コード 共通商品コード, "
	xStr = xStr & "FDB商品情報.商品名・長 FDB商品名称, "
	'■Rev9.10.30	add-sta■
	xStr = xStr & "WM_FDB商品業者食材情報.業者食材CD, "
	'■by Seike		add-end■
	xStr = xStr & "WM_FDB商品業者食材情報.業者食材名称, "
	xStr = xStr & "WM_FDB商品業者食材情報.規格, "
	xStr = xStr & "WM_FDB商品登録依頼情報.送信先, "
	xStr = xStr & "WM_FDB商品登録依頼情報.コメント, "
	xStr = xStr & "WM_FDB商品登録依頼情報.発信元 "
	xStr = xStr & "FROM WM_FDB商品業者食材情報 "
	xStr = xStr & "LEFT JOIN WM_FDB商品登録依頼情報 ON "
	xStr = xStr & "WM_FDB商品業者食材情報.SESSIONID=WM_FDB商品登録依頼情報.SESSIONID AND "
	xStr = xStr & "WM_FDB商品業者食材情報.作成日時=WM_FDB商品登録依頼情報.作成日時 "
	xStr = xStr & "LEFT JOIN M_FDB商品関連 全企業FDB商品関連 ON "
	xStr = xStr & "WM_FDB商品業者食材情報.業者食材CD=全企業FDB商品関連.業者食材CD "
	xStr = xStr & "AND WM_FDB商品業者食材情報.業者CD=全企業FDB商品関連.業者CD AND "
	xStr = xStr & "全企業FDB商品関連.企業CD=0  "
	xStr = xStr & "LEFT JOIN M_FDB商品情報_商品基本他 FDB商品情報 ON "
	xStr = xStr & "FDB商品情報.業者CD= ( CASE WHEN 全企業FDB商品関連.FDBFLG=1 THEN 0 ELSE 全企業FDB商品関連.業者CD END ) AND "
	xStr = xStr & "全企業FDB商品関連.メーカーコード=FDB商品情報.メーカーコード AND "
	xStr = xStr & "全企業FDB商品関連.メーカープライベートコード=FDB商品情報.メーカープライベートコード AND "
	xStr = xStr & "全企業FDB商品関連.共通商品コード=FDB商品情報.共通商品コード "
	xStr = xStr & "WHERE WM_FDB商品業者食材情報.SESSIONID='" & agstrSessionID & "' AND "
	xStr = xStr & "WM_FDB商品業者食材情報.作成日時='" & agstrDateTime & "' AND "
	xStr = xStr & "WM_FDB商品業者食材情報.全企業選択ﾌﾗｸﾞ=1) FDB商品業者食材情報 "
	xStr = xStr & "ORDER BY メーカーコード,メーカープライベートコード,共通商品コード "

	select case cfMkArraySearchData(xStr,apintRecCnt,agstrCsvData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afDownLoad(download.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	end select
	
	'**CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出**	
	call csDownLoad(apstrHeadder,agstrCsvData,"FDB登録依頼",false,false)
	
	afDownLoad = true		'戻り値セット

end function
%>

<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
	case SQL_DATA_NONE 
		xMsg = "検索データはありませんでした"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body> 
	<table class="tblCommand" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
</body>
</html>
<%
end sub
%>

