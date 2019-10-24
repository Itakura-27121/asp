<%@ Language=VBScript %>
<% Option Explicit %>
<!-- config_work_shift_time.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->		<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->				<% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->				<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/format.asp"-->					<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->				<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->				<% '共通SQL定義ファイル %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tmf590/search_tenpo/default.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: config_work_shift_time.asp
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタ：勤怠・シフト時間帯設定
'*	備考			:
'*	更新履歴		: Rev . 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim apWorkShiftTimeCnt		'M_勤怠ｼﾌﾄ時間帯設定 件数
Dim apWorkShiftTimeTbl()	'M_勤怠ｼﾌﾄ時間帯設定
Dim apUriageTimeZoneCnt		'売上時間帯設定 件数
Dim apUriageTimeZoneTbl()	'売上時間帯設定
Dim apstrTenpoCd			'店舗CD
Dim apstrGyotaiCd			'業態CD
Dim apstrName				'名称
Dim apstrKeyCd				'キーCD（0 or 業態CD）
'-----------------ｼﾌﾄ時間帯設定---------------------------
Const P_CON_SHIFT_TIME_JISETTEI_FLG		= 46
'-----------------売上時間帯設定--------------------------
Const P_CON_URIAGE_TIME_START_HOUR		= 2  '開始時間
Const P_CON_URIAGE_TIME_END_HOUR		= 3  '終了時間
Const P_CON_URIAGE_TIME_START_MINUTE	= 4  '開始分
Const P_CON_URIAGE_TIME_END_MINUTE		= 5  '終了分
Const P_CON_URIAGE_TIME_ZONENAME		= 6  '時間帯名称
Const P_CON_URIAGE_TIME_TABLETITLE		= 8  'テーブルタイトル
'-----------------時間帯設定単位---------------------------
Const P_GROUP_KIGYO						= 0 '企業基本設定
Const P_GROUP_GYOTAI					= 1 '業態ごとの設定
Const P_GROUP_TENPO						= 2 '店舗設定


	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev . 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xSqlResult
Dim xintSetteiGroupTanni
	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	agstrTitle = P_CON_TITLE_CONFIG_WORK_SHIFT_CTRL
	agstrUserId = CStr(Session("LogonID"))
	agstrKigyoCd = CStr(Session("wk_ComCD"))
	apstrTenpoCd = CStr(Request("hidTenpoCd"))
	apstrName = CStr(Request("hidName"))
	apstrKeyCd = CStr(Request("hidKeyCd"))
	If apstrTenpoCd = "0" Then
		apstrGyotaiCd = apstrKeyCd
	Else
		apstrGyotaiCd = "0"
	End If
	'ヘッダ表示制御
	agblnImgTimeZoneVisible = True
	agblnImgWorkKbnVisible = True
	apblnImgInputCtrlKbnVisible = true
	apblnImgTimeInputCtrlKbnVisible = true
	apblnImgWorkShiftTime = True
	
	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(config_work_shift_time.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	If Request("hidUpdate") = "true" Then
		'更新処理

        Call csCollectOperationLog("勤怠・シフト時間帯設定更新")
		
		objConn.BeginTrans
		
		' M_勤怠ｼﾌﾄ時間帯設定の登録or更新
		If Not(afUpdateWorkShiftTimeSettei()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'DB切断
		Call cfCloseDatabase
		
		'更新が終了しました
		Call asMake_Html_Message(MSG_INF003, "")
		Response.End()
		Exit Sub
	ElseIf Request("hidDelete") = "true" Then

		'削除処理

        Call csCollectOperationLog("勤怠・シフト時間帯設定削除")
		
		If apstrGyotaiCd = "0" And apstrTenpoCd = "0" Then
			'企業基本設定は削除できません
			agstrMessage = MSG_ERR007
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		objConn.BeginTrans
		
		If Not(afDeleteWorkShiftTimeSettei()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'DB切断
		Call cfCloseDatabase
		
		'削除が終了しました
		Call asMake_Html_Message(MSG_INF002, "")
		Response.End()
		Exit Sub
	ElseIf Request("hidSelect") = "true" Then

        Call csCollectOperationLog("初期表示")

		'選択が、企業基本設定か業態設定か店舗設定かを判断
		If( apstrTenpoCd = 0 )Then
			If( apstrGyotaiCd = 0 )Then
				xintSetteiGroupTanni = P_GROUP_KIGYO
			Else
				xintSetteiGroupTanni = P_GROUP_GYOTAI
			End If
		Else
			xintSetteiGroupTanni = P_GROUP_TENPO
		End If
		
		'選択した業態or店舗で検索（M_勤怠ｼﾌﾄ時間帯設定）
		xSqlResult = afGetWorkShiftTimeSettei(agstrKigyoCd, apstrGyotaiCd, apstrTenpoCd, xintSetteiGroupTanni)
		If ( xSqlResult = SQL_NG ) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		'ヘッダ表示制御
		agblnImgDeleteVisible = False
		If (apstrTenpoCd <> "0" Or apstrGyotaiCd <> "0") And (xSqlResult = SQL_SUCCESS) Then
			'自設定があるもののみ削除ok。
			If( apWorkShiftTimeTbl(P_CON_SHIFT_TIME_JISETTEI_FLG,0) = 1 )Then
				agblnImgDeleteVisible = True
			End If
		End If
		agblnImgUpdateVisible = True
		
		'選択した業態or店舗で売上時間帯設定を検索（M_時間帯・M_業態時間帯）
		If Not(afGetUriageTimeZoneSettei(agstrKigyoCd, apstrGyotaiCd, apstrTenpoCd , xintSetteiGroupTanni)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		'DB切断
		Call cfCloseDatabase
		
		'勤怠ｼﾌﾄ時間帯設定画面表示
		Call asMake_Html(False)
		Response.End()
		Exit Sub
	Else
		
		'DB切断
		Call cfCloseDatabase
		
		'店舗検索画面表示
		Call asMake_Html(True)

	End If
	
End Sub

Sub asMake_Html(ByRef vFirst)
'************************************************************************
'*	関数名			: Sub asMake_Html
'*	版数			: 001
'*	機能概要		: HTML作成
'*	引数			: ByRef vFirst:初回表示（店舗検索）の時True
'*	備考			:
'*	更新履歴		: Rev . 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMF590 %>">
<%	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie() %>
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<script type="text/javascript" src="<% = P_CON_JS_TMF590_SEARCH_TENPO %>"></script>
<script type="text/javascript" src="<% = P_CON_JS_TMF590_CONFIG_SHIFT_TIME %>"></script>
<script Language="JavaScript">
<!--
var xKigyoCd = <% = agstrKigyoCd %>;
	history.forward();
	
/**
 * 初期ロード処理
 */
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgTimeZone").toggle(<% = cfBoolToJs(agblnImgTimeZoneVisible) %>);
	$("#imgWorkKbn").toggle(<% = cfBoolToJs(agblnImgWorkKbnVisible) %>);
	$("#imgInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgInputCtrlKbnVisible) %>);
	$("#imgTimeInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgTimeInputCtrlKbnVisible) %>);
	$("#imgWorkShiftTime").toggle(<% = cfBoolToJs(apblnImgWorkShiftTime) %>);
	$("#imgDelete").toggle(<% = cfBoolToJs(agblnImgDeleteVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(agblnImgUpdateVisible) %>);
	
	asjLoadCookieData();
	<%	If vFirst Then %>
	// 店舗検索画面を擬似ポップアップ表示
	cfOpenPopup("divSearchTenpoArea");
	<%	Else %>
	asjFormInitialize();
	$("#imgWorkShiftTime").click(function(){
		return confirm("勤怠・シフト時間帯設定がクリアされますが、よろしいですか？");
	});

	<%	End If %>
});
<%
	'SQL文チェック
	Call csFuncChkSQL
	'文字数をカウント(全角は2文字)
	Call csFuncChkLength
	'全角文字から半角文字へ変換
	Call csFuncToHankaku
	'コードチェック(数字のみ許可)
	Call csFuncIsCode
	'数値大小比較チェック
	Call csFuncNumcompare
	'日付の妥当チェック
	Call csFuncChkDate
	'日付比較
	Call csFuncDatecompare
	'ブランクチェック
	Call csFuncIsBlank
	'数値チェック（桁指定あり）
	Call csFuncIsNumeric2
%>
//-->
</script>
<%	'クッキー操作関数 %>
<%	Call csFixKeyCookie %>
</head>
<body>
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>
<div class="divMain">
	<%	If vFirst Then %>
	<form action="config_work_shift_time.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
		<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
		<input type="hidden" id="hidSelect" name="hidSelect" value="true" />
		<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" />
		<input type="hidden" id="hidName" name="hidName" />
		<input type="hidden" id="hidKeyCd" name="hidKeyCd" />
	</form>
	<% '【POPUP】店舗検索部 %>
	<div id="divSearchTenpoArea" class="PopupWrapper divSearchTenpoArea">
		<%	Call csSearchTenpo_makeHtml("TMF590-5", agstrKigyoCd) %>
	</div>
	<%	Else %>
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="config_work_shift_time_main.asp"-->
	<%	End If %>
</div>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtml() %>
</body>
</html>
<%
End Sub

'******
'*----- データベースアクセスの関数群
'******


Function afGetWorkShiftTimeSettei(ByVal vKigyoCd , ByVal vGyotaiCd , ByVal vTenpoCd , ByVal vSelectKbn)
'************************************************************************
'*	関数名			: Function afGetWorkShiftTimeSettei
'*	版数			: 001
'*	機能概要		: M_勤怠シフト時間帯設定よりデータ取得
'*	引数			:  ByVal vKigyoCd : 企業CD
'*					:  ByVal vGyotaiCd : 業態CD(店舗共通設定の場合、業態CDは0)
'*					:  ByVal vTenpoCd  : 店舗CD(業態共通設定の場合、店舗CDは0)
'*					:  ByVal vSelectKbn: 企業設定か業態設定か店舗設定なのか
'*	戻り値			: SQL_SUCCESS:正常時、SQL_NG:異常時
'*	備考			:
'*	更新履歴		: Rev . 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	Dim xStr
    Dim xResultCode
	afGetWorkShiftTimeSettei = SQL_NG
	
	'SQL文
	xStr = "SELECT "
	xStr = xStr & "[企業CD] "
	xStr = xStr & ",[業態CD] "
	xStr = xStr & ",[店舗CD] "
	xStr = xStr & ",[時間帯名称1] "
	xStr = xStr & ",[時間帯略称1] "
	xStr = xStr & ",[開始時刻1] "
	xStr = xStr & ",[終了時刻1] "
	xStr = xStr & ",[時間帯名称2] "
	xStr = xStr & ",[時間帯略称2] "
	xStr = xStr & ",[開始時刻2] "
	xStr = xStr & ",[終了時刻2] "
	xStr = xStr & ",[時間帯名称3] "
	xStr = xStr & ",[時間帯略称3] "
	xStr = xStr & ",[開始時刻3] "
	xStr = xStr & ",[終了時刻3] "
	xStr = xStr & ",[時間帯名称4] "
	xStr = xStr & ",[時間帯略称4] "
	xStr = xStr & ",[開始時刻4] "
	xStr = xStr & ",[終了時刻4] "
	xStr = xStr & ",[時間帯名称5] "
	xStr = xStr & ",[時間帯略称5] "
	xStr = xStr & ",[開始時刻5] "
	xStr = xStr & ",[終了時刻5] "
	xStr = xStr & ",[時間帯名称6] "
	xStr = xStr & ",[時間帯略称6] "
	xStr = xStr & ",[開始時刻6] "
	xStr = xStr & ",[終了時刻6] "
	xStr = xStr & ",[時間帯名称7] "
	xStr = xStr & ",[時間帯略称7] "
	xStr = xStr & ",[開始時刻7] "
	xStr = xStr & ",[終了時刻7] "
	xStr = xStr & ",[時間帯名称8] "
	xStr = xStr & ",[時間帯略称8] "
	xStr = xStr & ",[開始時刻8] "
	xStr = xStr & ",[終了時刻8] "
	xStr = xStr & ",[時間帯名称9] "
	xStr = xStr & ",[時間帯略称9] "
	xStr = xStr & ",[開始時刻9] "
	xStr = xStr & ",[終了時刻9] "
	xStr = xStr & ",[時間帯名称10] "
	xStr = xStr & ",[時間帯略称10] "
	xStr = xStr & ",[開始時刻10] "
	xStr = xStr & ",[終了時刻10] "
	xStr = xStr & ",[ﾕｰｻﾞID] "
	xStr = xStr & ",[更新日付] "
	xStr = xStr & ",[優先順位] "
	xStr = xStr & ",[自設定ﾌﾗｸﾞ] "
	xStr = xStr & "FROM ( "
	xStr = xStr & "  SELECT "
	xStr = xStr & "    * ,4 AS 優先順位"
	if( vSelectKbn = P_GROUP_KIGYO )Then
		xStr = xStr & "   , 1 AS 自設定ﾌﾗｸﾞ "
	Else
		xStr = xStr & "   , 0 AS 自設定ﾌﾗｸﾞ "
	End If
	xStr = xStr & "  FROM M_勤怠ｼﾌﾄ時間帯設定 "
	xStr = xStr & "  WHERE "
	xStr = xStr & "    M_勤怠ｼﾌﾄ時間帯設定.企業CD = " & vKigyoCd
	xStr = xStr & "    AND M_勤怠ｼﾌﾄ時間帯設定.業態CD = 0  "
	xStr = xStr & "    AND M_勤怠ｼﾌﾄ時間帯設定.店舗CD = 0 "
	xStr = xStr & "  ) 自企業設定 "
	if( vSelectKbn = P_GROUP_GYOTAI Or vSelectKbn = P_GROUP_TENPO )Then
		xStr = xStr & "UNION ALL(  "
		xStr = xStr & "    SELECT "
		xStr = xStr & "      M_勤怠ｼﾌﾄ時間帯設定.* ,3 AS 優先順位 "
		if( vSelectKbn = P_GROUP_GYOTAI )Then
			xStr = xStr & "   , 1 AS 自設定ﾌﾗｸﾞ "
		Else
			xStr = xStr & "   , 0 AS 自設定ﾌﾗｸﾞ "
		End If
		xStr = xStr & "    FROM M_勤怠ｼﾌﾄ時間帯設定 "
		If( vSelectKbn = P_GROUP_TENPO )Then
			xStr = xStr & "    LEFT JOIN M_店舗 "
			xStr = xStr & "      ON M_店舗.企業CD = " & vKigyoCd
			xStr = xStr & "     AND M_店舗.店舗CD = " & vTenpoCd
		End If
		xStr = xStr & "    WHERE "
		xStr = xStr & "      M_勤怠ｼﾌﾄ時間帯設定.企業CD = " & vKigyoCd
		If( vSelectKbn = P_GROUP_TENPO )Then
			xStr = xStr & "      AND M_勤怠ｼﾌﾄ時間帯設定.業態CD = M_店舗.業態CD "
		Else
			xStr = xStr & "      AND M_勤怠ｼﾌﾄ時間帯設定.業態CD = " & vGyotaiCd
		End If
		xStr = xStr & "      AND M_勤怠ｼﾌﾄ時間帯設定.店舗CD = 0 "
		xStr = xStr & ") "
		If( vSelectKbn = P_GROUP_TENPO )Then
			xStr = xStr & "UNION ALL(  "
			xStr = xStr & "    SELECT "
			xStr = xStr & "      * ,1 AS 優先順位 "
			xStr = xStr & "   , 1 AS 自設定ﾌﾗｸﾞ "
			xStr = xStr & "    FROM M_勤怠ｼﾌﾄ時間帯設定 "
			xStr = xStr & "    WHERE "
			xStr = xStr & "      企業CD = " & vKigyoCd
			xStr = xStr & "      AND M_勤怠ｼﾌﾄ時間帯設定.業態CD = 0  "
			xStr = xStr & "      AND M_勤怠ｼﾌﾄ時間帯設定.店舗CD = " & vTenpoCd
			xStr = xStr & ") "
			xStr = xStr & "UNION ALL(  "
			xStr = xStr & "  SELECT "
			xStr = xStr & "    M_勤怠ｼﾌﾄ時間帯設定.* ,2 AS 優先順位 "
			xStr = xStr & "   , 0 AS 自設定ﾌﾗｸﾞ "
			xStr = xStr & "  FROM M_店舗 "
			xStr = xStr & "    INNER JOIN M_企業修正 "
			xStr = xStr & "      ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD  "
			xStr = xStr & "      AND M_企業修正.FC店舗設定 = 1 "
			xStr = xStr & "    INNER JOIN M_勤怠ｼﾌﾄ時間帯設定"
			xStr = xStr & "      ON M_企業修正.企業CD = M_勤怠ｼﾌﾄ時間帯設定.企業CD"
			xStr = xStr & "    AND M_勤怠ｼﾌﾄ時間帯設定.店舗CD = 0 "
			xStr = xStr & "    AND M_勤怠ｼﾌﾄ時間帯設定.業態CD = 0 "
			xStr = xStr & "  WHERE "
			xStr = xStr & "    M_店舗.企業CD = " & vKigyoCd
			xStr = xStr & "    AND M_店舗.店舗CD = " & vTenpoCd
			xStr = xStr & ")  "
		End If
	End If
	xStr = xStr & " ORDER BY 優先順位 "
	Call asOutputDebugModeSqlLogTxt("afGetWorkShiftTimeSettei(config_work_shift_time.asp)")
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, apWorkShiftTimeCnt, apWorkShiftTimeTbl, "afGetWorkShiftTimeSettei(config_work_shift_time.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetWorkShiftTimeSettei = SQL_SUCCESS
    Case SQL_DATA_NONE
		afGetWorkShiftTimeSettei = SQL_DATA_NONE

        Redim apWorkShiftTimeTbl(46, 0)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		afGetWorkShiftTimeSettei = SQL_NG
		Exit Function
    End Select

End Function


Function afGetUriageTimeZoneSettei(ByVal vKigyoCd , ByVal vGyotaiCd , ByVal vTenpoCd , ByVal vSelectKbn )
'************************************************************************
'*	関数名			: Function afGetUriageTimeZoneSettei
'*	版数			: 001
'*	機能概要		: M_時間帯・M_業態時間帯よりデータ取得
'*	引数			:  ByVal vKigyoCd : 企業CD
'*					:  ByVal vGyotaiCd: 業態CD(店舗共通設定の場合、業態CDは0)
'*					:  ByVal vTenpoCd : 店舗CD(業態共通設定の場合、店舗CDは0)
'*                  :  ByVal vSelectKbn: 企業設定か業態設定か店舗設定なのか
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	Dim xStr
    Dim xResultCode
	afGetUriageTimeZoneSettei = False
	
	'SQL文
	xStr = xStr & " SELECT "
	xStr = xStr & "   [企業CD] "
	xStr = xStr & "   , [出力順] "
	xStr = xStr & "   , [開始時間] "
	xStr = xStr & "   , [終了時間] "
	xStr = xStr & "   , [開始分] "
	xStr = xStr & "   , [終了分] "
	xStr = xStr & "   , [時間帯名称] "
	xStr = xStr & "   , 最終優先順位  "
	xStr = xStr & "   , ﾃｰﾌﾞﾙﾀｲﾄﾙ "
	xStr = xStr & " FROM ( "
	xStr = xStr & "     SELECT "
	xStr = xStr & "       [企業CD] "
	xStr = xStr & "       , [出力順] "
	xStr = xStr & "       , [開始時間] "
	xStr = xStr & "       , [終了時間] "
	xStr = xStr & "       , [開始分] "
	xStr = xStr & "       , [終了分] "
	xStr = xStr & "       , [時間帯名称] "
	xStr = xStr & "       , 優先順位 "
	xStr = xStr & "       , DENSE_RANK() OVER (ORDER BY 優先順位) as 最終優先順位  "
	xStr = xStr & "       ,ﾃｰﾌﾞﾙﾀｲﾄﾙ "
	xStr = xStr & "     FROM ( "
	xStr = xStr & "         SELECT "
	xStr = xStr & "           [企業CD] "
	xStr = xStr & "           , [出力順] "
	xStr = xStr & "           , [開始時間] "
	xStr = xStr & "           , [終了時間] "
	xStr = xStr & "           , [開始分] "
	xStr = xStr & "           , [終了分] "
	xStr = xStr & "           , [時間帯名称] "
	xStr = xStr & "           , 優先順位  "
	xStr = xStr & "           , ﾃｰﾌﾞﾙﾀｲﾄﾙ "
	xStr = xStr & "         FROM ( "
	xStr = xStr & "             SELECT "
	xStr = xStr & "               [企業CD] "
	xStr = xStr & "               , [出力順] "
	xStr = xStr & "               , [開始時間] "
	xStr = xStr & "               , [終了時間] "
	xStr = xStr & "               , [開始分] "
	xStr = xStr & "               , [終了分] "
	xStr = xStr & "               , [時間帯名称] "
	xStr = xStr & "               , 3 AS 優先順位  "
	xStr = xStr & "               , '企業基本設定' AS ﾃｰﾌﾞﾙﾀｲﾄﾙ "
	xStr = xStr & "             FROM [M_時間帯] "
	xStr = xStr & "             WHERE "
	xStr = xStr & "               [企業CD] = " & vKigyoCd
	xStr = xStr & "           ) 自企業設定  "
	Select Case vSelectKbn
	Case P_GROUP_GYOTAI,P_GROUP_TENPO
		'業態設定、店舗設定のとき
		xStr = xStr & "         UNION ALL (  "
		xStr = xStr & "           SELECT "
		xStr = xStr & "             M_時間帯業態.[企業CD] "
		xStr = xStr & "             , [出力順] "
		xStr = xStr & "             , [開始時間] "
		xStr = xStr & "             , [終了時間] "
		xStr = xStr & "             , [開始分] "
		xStr = xStr & "             , [終了分] "
		xStr = xStr & "             , [時間帯名称] "
		xStr = xStr & "             , 2 AS 優先順位  "
		xStr = xStr & "             , M_業態.業態名称 AS ﾃｰﾌﾞﾙﾀｲﾄﾙ "
		xStr = xStr & "           FROM M_時間帯業態 "
		if( vSelectKbn = P_GROUP_TENPO )Then
			xStr = xStr & "           LEFT JOIN M_店舗 "
			xStr = xStr & "           ON M_店舗.企業CD = M_時間帯業態.企業CD"
			xStr = xStr & "           AND M_店舗.業態CD = M_時間帯業態.業態CD "
			xStr = xStr & "           LEFT JOIN M_業態 "
			xStr = xStr & "           ON M_業態.企業CD = M_店舗.企業CD "
			xStr = xStr & "           AND M_業態.業態CD = M_店舗.業態CD "
			xStr = xStr & "           WHERE "
			xStr = xStr & "             M_時間帯業態.[企業CD] = " & vKigyoCd
			xStr = xStr & "             AND [店舗CD] = " & vTenpoCd
		Else
			xStr = xStr & "           LEFT JOIN M_業態 "
			xStr = xStr & "           ON M_業態.企業CD = M_時間帯業態.企業CD "
			xStr = xStr & "           AND M_業態.業態CD = M_時間帯業態.業態CD "
			xStr = xStr & "           WHERE "
			xStr = xStr & "             M_時間帯業態.[企業CD] = " & vKigyoCd
			xStr = xStr & "             AND M_時間帯業態.[業態CD] = " & vGyotaiCd
		End If
		xStr = xStr & "         )  "
		
		Select Case vSelectKbn
		Case P_GROUP_TENPO
			'店舗設定のとき
			xStr = xStr & "         UNION ALL (  "
			xStr = xStr & "           SELECT "
			xStr = xStr & "             [M_時間帯].企業CD "
			xStr = xStr & "             , [出力順] "
			xStr = xStr & "             , [開始時間] "
			xStr = xStr & "             , [終了時間] "
			xStr = xStr & "             , [開始分] "
			xStr = xStr & "             , [終了分] "
			xStr = xStr & "             , [時間帯名称] "
			xStr = xStr & "             , 1 AS 優先順位  "
			xStr = xStr & "             , '企業基本設定' AS ﾃｰﾌﾞﾙﾀｲﾄﾙ "
			xStr = xStr & "           FROM [M_店舗] "
			xStr = xStr & "             INNER JOIN M_企業修正 FC判定用企業修正  "
			xStr = xStr & "               ON M_店舗.FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD  "
			xStr = xStr & "               AND FC判定用企業修正.FC店舗設定 = 1  "
			xStr = xStr & "             INNER JOIN [M_時間帯]  "
			xStr = xStr & "               ON [M_時間帯].企業CD = FC判定用企業修正.企業CD  "
			xStr = xStr & "           WHERE "
			xStr = xStr & "             [M_店舗].[企業CD] = " & vKigyoCd
			xStr = xStr & "             AND [M_店舗].店舗CD = " & vTenpoCd
			xStr = xStr & "         ) "
		End Select
	End Select
	xStr = xStr & "       ) 全優先順位付けテーブル "
	xStr = xStr & "   ) 最優先順位付けテーブル  "
	xStr = xStr & " WHERE "
	xStr = xStr & "   最終優先順位 = 1 "
	xStr = xStr & " ORDER BY 企業CD,出力順 "
	
	Call asOutputDebugModeSqlLogTxt("afGetUriageTimeZoneSettei(config_work_shift_time.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, apUriageTimeZoneCnt, apUriageTimeZoneTbl, "afGetUriageTimeZoneSettei(config_work_shift_time.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetUriageTimeZoneSettei = True
	
	
End Function




Function afUpdateWorkShiftTimeSettei()
'************************************************************************
'*	関数名			: Function afUpdateWorkShiftTimeSettei
'*	版数			: 001
'*	機能概要		: M_勤怠シフト時間帯設定マスタデータ更新処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xIdx
Dim xRecCnt
Dim xResultCode
	
	afUpdateWorkShiftTimeSettei = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdateWorkShiftTimeSettei = True
		Exit Function
	End If
	
	' DELETE-INSERTで実装
	If Not(afDeleteWorkShiftTimeSettei()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Function
	End If
	
	'SQL文
	xStr = "INSERT INTO [M_勤怠ｼﾌﾄ時間帯設定]"
	xStr = xStr & " ( [企業CD] "
	xStr = xStr & " ,[業態CD] "
	xStr = xStr & " ,[店舗CD] "
	xStr = xStr & " ,[時間帯名称1] "
	xStr = xStr & " ,[時間帯略称1] "
	xStr = xStr & " ,[開始時刻1] "
	xStr = xStr & " ,[終了時刻1] "
	xStr = xStr & " ,[時間帯名称2] "
	xStr = xStr & " ,[時間帯略称2] "
	xStr = xStr & " ,[開始時刻2] "
	xStr = xStr & " ,[終了時刻2] "
	xStr = xStr & " ,[時間帯名称3] "
	xStr = xStr & " ,[時間帯略称3] "
	xStr = xStr & " ,[開始時刻3] "
	xStr = xStr & " ,[終了時刻3] "
	xStr = xStr & " ,[時間帯名称4] "
	xStr = xStr & " ,[時間帯略称4] "
	xStr = xStr & " ,[開始時刻4] "
	xStr = xStr & " ,[終了時刻4] "
	xStr = xStr & " ,[時間帯名称5] "
	xStr = xStr & " ,[時間帯略称5] "
	xStr = xStr & " ,[開始時刻5] "
	xStr = xStr & " ,[終了時刻5] "
	xStr = xStr & " ,[時間帯名称6] "
	xStr = xStr & " ,[時間帯略称6] "
	xStr = xStr & " ,[開始時刻6] "
	xStr = xStr & " ,[終了時刻6] "
	xStr = xStr & " ,[時間帯名称7] "
	xStr = xStr & " ,[時間帯略称7] "
	xStr = xStr & " ,[開始時刻7] "
	xStr = xStr & " ,[終了時刻7] "
	xStr = xStr & " ,[時間帯名称8] "
	xStr = xStr & " ,[時間帯略称8] "
	xStr = xStr & " ,[開始時刻8] "
	xStr = xStr & " ,[終了時刻8] "
	xStr = xStr & " ,[時間帯名称9] "
	xStr = xStr & " ,[時間帯略称9] "
	xStr = xStr & " ,[開始時刻9] "
	xStr = xStr & " ,[終了時刻9] "
	xStr = xStr & " ,[時間帯名称10] "
	xStr = xStr & " ,[時間帯略称10] "
	xStr = xStr & " ,[開始時刻10] "
	xStr = xStr & " ,[終了時刻10] "
	xStr = xStr & " ,[ﾕｰｻﾞID] "
	xStr = xStr & " ,[更新日付] ) "
	xStr = xStr & "VALUES"
	xStr = xStr & "(" & agstrKigyoCd		'<企業CD, numeric,>
	xStr = xStr & "," & apstrGyotaiCd		'<業態CD, numeric,>
	xStr = xStr & "," & apstrTenpoCd		'<店舗CD, numeric,>
	For xIdx = 0 To 9
		xStr = xStr & "," & "'" & CStr(Request("txtTimeZoneName_" & xIdx)) & "'"		'<時間帯名称1～10, varchar(50),>
		xStr = xStr & "," & "'" & CStr(Request("txtTimeZoneName_Ryaku_" & xIdx)) & "'"	'<時間帯略称1～10, varchar(4)>
		If( CStr(Request("selStartTime_Hour_" & xIdx)) <> "" AND  CStr(Request("selStartTime_Minutes_" & xIdx)) <> "" )Then
			xStr = xStr & "," & "'" & CStr(Request("selStartTime_Hour_" & xIdx)) & ":" & CStr(Request("selStartTime_Minutes_" & xIdx)) & "'" 		'<開始時刻1～10, varchar(5)>
		Else
			xStr = xStr & "," & "''"
		End If
		xStr = xStr & "," & "'" & CStr(Request("hidEndTime_Hour_Minutes_" & xIdx)) & "'"	'<終了時刻1～10, varchar(5)>
	Next
	xStr = xStr & ",'" & agstrUserId & "'"			'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & agstrCreateDate & "')"		'<更新日付, varchar(19),>)"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkShiftTimeSettei(config_work_shift_time.asp)")
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateWorkShiftTimeSettei(config_work_shift_time.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdateWorkShiftTimeSettei = True
	
End Function


Function afDeleteWorkShiftTimeSettei()
'************************************************************************
'*	関数名			: Function afDeleteWorkShiftTimeSettei
'*	版数			: 001
'*	機能概要		: M_勤怠シフト時間帯設定マスタデータ削除処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev. 14.10.17 新規作成 by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDeleteWorkShiftTimeSettei = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afDeleteWorkShiftTimeSettei = True
		Exit Function
	End If
	
	'SQL文
	xStr = "DELETE FROM [M_勤怠ｼﾌﾄ時間帯設定]"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	If apstrTenpoCd = "0" Then
		xStr = xStr & "   AND 業態CD = " & apstrGyotaiCd
	End If
	xStr = xStr & "   AND 店舗CD = " & apstrTenpoCd
	Call asOutputDebugModeSqlLogTxt("afDeleteWorkShiftTimeSettei(config_work_shift_time.asp)")
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeleteWorkShiftTimeSettei(config_work_shift_time.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDeleteWorkShiftTimeSettei = True
	
End Function

%>

