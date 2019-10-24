<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = True%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/dispStatus.asp" -->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  版数		: 003
'*  機能概要	: 商品情報登録依頼表を表示
'*  備考		:
'*  更新履歴	: 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*				: 2009/10/30 Rev 9.10.30 項目【業者食材コード】追加　レイアウト変更 by Seike
'*				: 2010/03/30 Ver 003 SVF化 by 鈴木
'************************************************************************
	Dim apintErrCd			'エラーコード
	Dim apstrReqSessionID	'引継SESSIONID
	Dim apstrReqDateTime	'引継日時
	Dim apstrSysDate		'現在日時
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報登録依頼表</title>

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
	'主処理	
	Call asMain
%>

<%
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'引継値、システム値取得
	apstrReqSessionID = Trim(CStr(Request("hidSessionID")))
	apstrReqDateTime  = Trim(CStr(Request("hidDateTime")))
	apstrSysDate      = cfSetDatetime()
	
	'******* 進捗バー初期化 *******
	Call cssetPGSTATUS_H()	
	apcntStatus = 20
	
	'DB接続
	If Not cfConnectDatabase Then 
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(crw.asp)" & err.Description, "Error", "fmf030")
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If
    
    '操作監視履歴に開始時刻を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗 + 3 *******
	Call cssetPGSTATUS_Bar(3)
	
	'帳票出力データをワークテーブルに登録
	If Not afInsertWorkData() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗 + 3 *******
	Call cssetPGSTATUS_Bar(3)
	
	'レポートを出力
	If Not afOpenRpt() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afInsertWorkData()
'************************************************************************
'*  関数名		: Function afInsertWorkData() 
'*  版数		: 001
'*  機能概要	: ワークデータ登録
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/03/30 Ver 003 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afInsertWorkData = False
	
	xSql = ""
	xSql = xSql & "INSERT INTO SVM_FDB商品情報登録依頼表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカープライベートコード"
	xSql = xSql & "     , 共通商品コード"
	xSql = xSql & "     , FDB商品名称"
	xSql = xSql & "     , 業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 送信先"
	xSql = xSql & "     , コメント"
	xSql = xSql & "     , 発信元"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , IsNull(FDB商品業者食材情報.メーカーコード, '')"
	xSql = xSql & "     , IsNull(FDB商品業者食材情報.メーカープライベートコード, '')"
	xSql = xSql & "     , IsNull(FDB商品業者食材情報.共通商品コード, '')"
	xSql = xSql & "     , IsNull(FDB商品業者食材情報.FDB商品名称, '')"
	xSql = xSql & "     , FDB商品業者食材情報.業者食材CD"
	xSql = xSql & "     , FDB商品業者食材情報.業者食材名称"
	xSql = xSql & "     , FDB商品業者食材情報.規格"
	xSql = xSql & "     , FDB商品業者食材情報.送信先"
	xSql = xSql & "     , FDB商品業者食材情報.コメント"
	xSql = xSql & "     , FDB商品業者食材情報.発信元"
	xSql = xSql & "  FROM (SELECT CASE WHEN IsNull(WM_FDB商品業者食材情報.メーカーコード, '') <> ''"
	xSql = xSql & "                    THEN WM_FDB商品業者食材情報.メーカーコード"
	xSql = xSql & "                    ELSE FDB商品情報.メーカーコード"
	xSql = xSql & "                END メーカーコード"
	xSql = xSql & "             , CASE WHEN IsNull(WM_FDB商品業者食材情報.メーカープライベートコード, '') <> ''"
	xSql = xSql & "                    THEN WM_FDB商品業者食材情報.メーカープライベートコード"
	xSql = xSql & "                    ELSE FDB商品情報.メーカープライベートコード"
	xSql = xSql & "                END メーカープライベートコード"
	xSql = xSql & "             , CASE WHEN IsNull(WM_FDB商品業者食材情報.共通商品コード, '') <> ''"
	xSql = xSql & "                    THEN WM_FDB商品業者食材情報.共通商品コード"
	xSql = xSql & "                    ELSE FDB商品情報.共通商品コード"
	xSql = xSql & "                END 共通商品コード"
	xSql = xSql & "             , CASE WHEN IsNull(WM_FDB商品業者食材情報.FDB商品名称, '') <> ''"
	xSql = xSql & "                    THEN WM_FDB商品業者食材情報.FDB商品名称"
	xSql = xSql & "                    ELSE FDB商品情報.商品名・長"
	xSql = xSql & "                END FDB商品名称"
	xSql = xSql & "             , WM_FDB商品業者食材情報.業者食材名称"
	xSql = xSql & "             , WM_FDB商品業者食材情報.規格"
	xSql = xSql & "             , WM_FDB商品登録依頼情報.送信先"
	xSql = xSql & "             , WM_FDB商品登録依頼情報.コメント"
	xSql = xSql & "             , WM_FDB商品登録依頼情報.発信元"
	xSql = xSql & "             , WM_FDB商品業者食材情報.業者食材CD"
	xSql = xSql & "          FROM WM_FDB商品業者食材情報 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               WM_FDB商品登録依頼情報"
	xSql = xSql & "            ON WM_FDB商品業者食材情報.SESSIONID = WM_FDB商品登録依頼情報.SESSIONID"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.作成日時  = WM_FDB商品登録依頼情報.作成日時 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_FDB商品関連 全企業FDB商品関連"
	xSql = xSql & "            ON WM_FDB商品業者食材情報.業者食材CD = 全企業FDB商品関連.業者食材CD"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.業者CD     = 全企業FDB商品関連.業者CD"	
	xSql = xSql & "           AND 全企業FDB商品関連.企業CD = 0 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_FDB商品情報_商品基本他 FDB商品情報"
	xSql = xSql & "            ON CASE WHEN 全企業FDB商品関連.FDBFLG = 1"
	xSql = xSql & "                    THEN 0"
	xSql = xSql & "                    ELSE 全企業FDB商品関連.業者CD END       = FDB商品情報.業者CD"
	xSql = xSql & "           AND 全企業FDB商品関連.メーカーコード             = FDB商品情報.メーカーコード"	
	xSql = xSql & "           AND 全企業FDB商品関連.メーカープライベートコード = FDB商品情報.メーカープライベートコード"
	xSql = xSql & "           AND 全企業FDB商品関連.共通商品コード             = FDB商品情報.共通商品コード "
	xSql = xSql & "         WHERE WM_FDB商品業者食材情報.SESSIONID = '" & apstrReqSessionID & "'"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.作成日時  = '" & apstrReqDateTime & "'"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.選択ﾌﾗｸﾞ  = 1"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT WM_FDB商品業者食材情報.全企業メーカーコード メーカーコード"
	xSql = xSql & "             , WM_FDB商品業者食材情報.全企業メーカープライベートコード メーカープライベートコード"
	xSql = xSql & "             , WM_FDB商品業者食材情報.全企業共通商品コード 共通商品コード"
	xSql = xSql & "             , FDB商品情報.商品名・長 FDB商品名称"
	xSql = xSql & "             , WM_FDB商品業者食材情報.業者食材名称"
	xSql = xSql & "             , WM_FDB商品業者食材情報.規格"
	xSql = xSql & "             , WM_FDB商品登録依頼情報.送信先"
	xSql = xSql & "             , WM_FDB商品登録依頼情報.コメント"
	xSql = xSql & "             , WM_FDB商品登録依頼情報.発信元"
	xSql = xSql & "             , WM_FDB商品業者食材情報.業者食材CD"
	xSql = xSql & "          FROM WM_FDB商品業者食材情報 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               WM_FDB商品登録依頼情報"
	xSql = xSql & "            ON WM_FDB商品業者食材情報.SESSIONID = WM_FDB商品登録依頼情報.SESSIONID"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.作成日時  = WM_FDB商品登録依頼情報.作成日時 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_FDB商品関連 全企業FDB商品関連"
	xSql = xSql & "            ON WM_FDB商品業者食材情報.業者食材CD = 全企業FDB商品関連.業者食材CD"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.業者CD     = 全企業FDB商品関連.業者CD"
	xSql = xSql & "           AND 全企業FDB商品関連.企業CD          = 0  "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_FDB商品情報_商品基本他 FDB商品情報"
	xSql = xSql & "            ON CASE WHEN 全企業FDB商品関連.FDBFLG = 1"
	xSql = xSql & "                    THEN 0"
	xSql = xSql & "                    ELSE 全企業FDB商品関連.業者CD END       = FDB商品情報.業者CD"
	xSql = xSql & "           AND 全企業FDB商品関連.メーカーコード             = FDB商品情報.メーカーコード"
	xSql = xSql & "           AND 全企業FDB商品関連.メーカープライベートコード = FDB商品情報.メーカープライベートコード"
	xSql = xSql & "           AND 全企業FDB商品関連.共通商品コード             = FDB商品情報.共通商品コード "
	xSql = xSql & "         WHERE WM_FDB商品業者食材情報.SESSIONID      = '" & apstrReqSessionID & "'"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.作成日時       = '" & apstrReqDateTime & "'"
	xSql = xSql & "           AND WM_FDB商品業者食材情報.全企業選択ﾌﾗｸﾞ = 1"
	xSql = xSql & "       ) FDB商品業者食材情報"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "fmf030")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afInsertWorkData = True
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 003
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2009/01/20 Rev 8.12.15 新規作成  by 北原
'*				: 2009/10/30 Rev 9.10.30 項目【業者食材コード】追加 by Seike
'*				: 2010/03/30 Ver 003 SVF化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf

On Error Resume Next
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM SVM_FDB商品情報登録依頼表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       メーカーコード, メーカープライベートコード, 共通商品コード"
	  
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf030")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "fmf030.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'******* 進捗終了 *******
	Call cssetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<script language="JavaScript">
<!-- 
	ajPrevOn();
//-->
</script>
<%
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(True, "opener.parent.fraMeisai.asCrwWindowOpen();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	'正常終了
	afOpenRpt = True
End Function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
	Dim xMsg
	
	'操作監視履歴(検索終了)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select
	
	'******* 進捗終了 *******
	Call cssetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<body onload="ajPrevOn();">
<center>
<table class="tblCommand" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
			<font color="red"><strong><%= xMsg%></strong></font>
		</center>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>

