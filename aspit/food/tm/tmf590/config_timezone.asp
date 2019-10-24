<%@ Language=VBScript %>
<% Option Explicit %>
<!-- config_timezone -->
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
<!--#INCLUDE FILE="../tmf590/search_tenpo/default.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: config_timezone.asp
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタ：単価時間帯設定画面処理
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim apTankaTimeTekiyoFlg	'単価時間適用日付フラグ
Dim apTankaTimeTekiyoDate	'単価時間適用日付
Dim apTankaTimeCnt			'単価時間設定マスタ件数
Dim apTankaTimeTbl()		'単価時間設定マスタデータ
Dim apstrTenpoCd			'店舗CD
Dim apstrGyotaiCd			'業態CD
Dim apstrName				'名称
Dim apstrKeyCd				'キーCD（0 or 業態CD）
Dim apTekiyoKbnList			'適用区分リスト
Dim apstrTankaJikanM        '単価時間マスタ情報(画面との比較用)
Dim apstrTankaJikanSpFrom   '単価時間マスタ情報(特殊日付FROM)
Dim apstrTankaJikanSpTo     '単価時間マスタ情報(特殊日付TO)

Const P_CON_TANKA_TIME_COL_TEKIYO_KBN	=  0 '適用区分
Const P_CON_TANKA_TIME_COL_TIME_1		=  1 '単価1開始時間
Const P_CON_TANKA_TIME_COL_UPNUM_1		=  2 '単価1UP設定
Const P_CON_TANKA_TIME_COL_UPKBN_1		=  3 '単価1UP設定区分
Const P_CON_TANKA_TIME_COL_NIGHT_1		=  4 '深夜区分1
Const P_CON_TANKA_TIME_COL_TIME_2		=  5 '単価2開始時間
Const P_CON_TANKA_TIME_COL_UPNUM_2		=  6 '単価2UP設定
Const P_CON_TANKA_TIME_COL_UPKBN_2		=  7 '単価2UP設定区分
Const P_CON_TANKA_TIME_COL_NIGHT_2		=  8 '深夜区分2
Const P_CON_TANKA_TIME_COL_TIME_3		=  9 '単価3開始時間
Const P_CON_TANKA_TIME_COL_UPNUM_3		= 10 '単価3UP設定
Const P_CON_TANKA_TIME_COL_UPKBN_3		= 11 '単価3UP設定区分
Const P_CON_TANKA_TIME_COL_NIGHT_3		= 12 '深夜区分3
Const P_CON_TANKA_TIME_COL_TIME_4		= 13 '単価4開始時間
Const P_CON_TANKA_TIME_COL_UPNUM_4		= 14 '単価4UP設定
Const P_CON_TANKA_TIME_COL_UPKBN_4		= 15 '単価4UP設定区分
Const P_CON_TANKA_TIME_COL_NIGHT_4		= 16 '深夜区分4
Const P_CON_TANKA_TIME_COL_OVER_UPNUM	= 17 '残業UP設定
Const P_CON_TANKA_TIME_COL_OVER_UPKBN	= 18 '残業UP設定区分
Const P_CON_TANKA_TIME_COL_BASE_UPNUM	= 19 '基本単価UP設定
Const P_CON_TANKA_TIME_COL_BASE_UPKBN	= 20 '基本単価UP設定区分
Const P_CON_TANKA_TIME_COL_SP_UPKBN		= 21 '特定単価UP区分
Const P_CON_TANKA_TIME_COL_DATE_FROM	= 22 '特殊日付FROM
Const P_CON_TANKA_TIME_COL_DATE_TO		= 23 '特殊日付TO

Const P_CON_TEKIYO_KBN_BASE	= 0 'M_単価時間設定.適用区分：基本
Const P_CON_TEKIYO_KBN_SAT	= 1 'M_単価時間設定.適用区分：土曜
Const P_CON_TEKIYO_KBN_SUN	= 2 'M_単価時間設定.適用区分：日祝
Const P_CON_TEKIYO_KBN_SP1	= 3 'M_単価時間設定.適用区分：SP1
Const P_CON_TEKIYO_KBN_SP2	= 4 'M_単価時間設定.適用区分：SP2
Const P_CON_TEKIYO_KBN_SP3	= 5 'M_単価時間設定.適用区分：SP3

Const P_CON_YUSEN_TENPO	    = 4 '優先(店舗)
Const P_CON_YUSEN_FC	    = 3 '優先(FC)
Const P_CON_YUSEN_GYOTAI    = 2 '優先(業態)
Const P_CON_YUSEN_KIGYO	    = 1 '優先(企業)
Const P_CON_YUSEN_NONE	    = 0 '優先(なし)

Const P_CON_YUSEN_RANK_1	= 1 '優先順位(1位)
Const P_CON_YUSEN_RANK_2	= 2 '優先順位(2位)

	apTekiyoKbnList = Array( P_CON_TEKIYO_KBN_BASE _
							, P_CON_TEKIYO_KBN_SAT _
							, P_CON_TEKIYO_KBN_SUN _
							, P_CON_TEKIYO_KBN_SP1 _
							, P_CON_TEKIYO_KBN_SP2 _
							, P_CON_TEKIYO_KBN_SP3 )

	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTankaTimeTekiyoDate
Dim xTekiyoToDate_Hist
Dim xTekiyoFromDate
Dim xTekiyoToDate
Dim xSqlResult
	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	agstrTitle = P_CON_TITLE_CONFIG_TIMEZONE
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
		Call csOutputLogTxt(err.number, "asMain(config_timezone.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	If Request("hidUpdate") = "true" Then
        Call csCollectOperationLog("単価時間帯設定更新")

        '再計算対象ワーク登録処理
        If Not afMakeWk_Saikeisan(True) Then
	    	Call cfCloseDatabase
    		Call asGotoErrorPage
		    Exit Sub
		    Response.End()
	    End If

		'更新処理
		
		objConn.BeginTrans
		
		If Not(IsNull(Request("txtBegin_Year"))) And Request("txtBegin_Year") <> "" Then
			xTankaTimeTekiyoDate = cfFormatDate(Request("txtBegin_Year"), Request("selBegin_Month"), Request("selBegin_Day"))
			If CStr(xTankaTimeTekiyoDate) >= Left(cfSetDatetime(), 10) Then
				'単価時間適用日付に本日以降の日付は指定できません
				agstrMessage = MSG_ERR006
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			'単価時間適用日付取得
			If Not(afGetTankaTimeTekiyoDate(apTankaTimeTekiyoDate)) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			If CStr(xTankaTimeTekiyoDate) <> CStr(apTankaTimeTekiyoDate) Then
				'単価時間適用日付が変更された場合に、履歴登録判定
				
				'履歴上の適用終了日付取得
				xTekiyoToDate_Hist = ""
				If Not(afGetTekiyoEndDate(xTekiyoToDate_Hist)) Then
					Call cfCloseDatabase
					Call asGotoErrorPage
					Response.End()
					Exit Sub
				End If
				'適用開始日・適用終了日
				If xTekiyoToDate_Hist = "" Then
					xTekiyoFromDate = "0000/00/00"
				Else
					xTekiyoFromDate = DateAdd("d", 1, xTekiyoToDate_Hist)
				End If
				xTekiyoToDate = DateAdd("d", -1, xTankaTimeTekiyoDate)
				'xTekiyoFromDate≦xTekiyoToDate＜xTankaTimeTekiyoDateの時、履歴登録
				If CStr(xTankaTimeTekiyoDate) < CStr(xTekiyoFromDate) Then
					'単価時間適用日付には過去データより過去の日付は指定できません
					agstrMessage = MSG_ERR005
					objConn.RollbackTrans
					Call cfCloseDatabase
					Call asGotoErrorPage
					Response.End()
					Exit Sub
				End If
				'M_単価時間設定_履歴の登録(M_単価時間設定から)
				If CStr(xTankaTimeTekiyoDate) > CStr(xTekiyoFromDate) Then
					If Not(afInsertTankaTimeHistData(CStr(xTekiyoFromDate), CStr(xTekiyoToDate), CStr(xTankaTimeTekiyoDate))) Then
						objConn.RollbackTrans
						Call cfCloseDatabase
						Call asGotoErrorPage
						Response.End()
						Exit Sub
					End If
				End If
				'M_単価時間設定_履歴の登録(上位から複写)
				If afNotExistTankaTimeHistData(CStr(xTekiyoToDate)) Then
					If Not(afInsertTankaTimeHistDataCopy(CStr(xTekiyoFromDate), CStr(xTankaTimeTekiyoDate))) Then
						objConn.RollbackTrans
						Call cfCloseDatabase
						Call asGotoErrorPage
						Response.End()
						Exit Sub
					End If
				End If
				'M_単価時間設定_履歴の登録処理ここまで
			End If
		End If
		
		' M_単価時間設定の登録or更新
		If Not(afUpdateTankaTimeData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		If apstrGyotaiCd = "0" And apstrTenpoCd = "0" Then
			'企業基本設定の場合
			
			' M_勤怠基本の更新
			If Not(afUpdate_Kintai_TankaTime()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			
			' M_ｼﾌﾄ基本の更新
			If Not(afUpdate_Shift_TankaTime()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If

        '再計算対象を実テーブルに登録
        '----人件費
        If Not afInsert_KintaiSaikeisanJinkenhi Then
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

        Call csCollectOperationLog("単価時間帯設定削除")
		
		If apstrGyotaiCd = "0" And apstrTenpoCd = "0" Then
			'企業基本設定は削除できません
			agstrMessage = MSG_ERR007
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If

        '再計算対象ワーク登録処理
        If Not afMakeWk_Saikeisan(False) Then
	    	Call cfCloseDatabase
    		Call asGotoErrorPage
		    Exit Sub
		    Response.End()
	    End If
		
		objConn.BeginTrans
		
		If Not(afDeleteTankaTimeData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If

        '再計算対象を実テーブルに登録
        '----人件費
        If Not afInsert_KintaiSaikeisanJinkenhi Then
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

		'単価時間適用日付フラグ
		If Not(afGetTankaTimeTekiyoFlg(apTankaTimeTekiyoFlg)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		If CLng(apTankaTimeTekiyoFlg) = 1 Then
			'単価時間適用日付取得
			If Not(afGetTankaTimeTekiyoDate(apTankaTimeTekiyoDate)) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
		'単価時間設定マスタデータ取得
		If Not(afGetTankaTimeData(apTankaTimeTbl, apTankaTimeCnt, xSqlResult, agstrKigyoCd, apstrGyotaiCd, apstrTenpoCd)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		'DB切断
		Call cfCloseDatabase
		
		'ヘッダ表示制御
		If (apstrTenpoCd <> "0" Or apstrGyotaiCd <> "0") And (xSqlResult = SQL_SUCCESS) Then
			agblnImgDeleteVisible = True
		End If
		agblnImgUpdateVisible = True
		
		'単価時間帯設定画面表示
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
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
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
<script type="text/javascript" src="<% = P_CON_JS_TMF590_CONFIG_TIMEZONE %>"></script>
<script Language="JavaScript">
<!--
var xKigyoCd = <% = agstrKigyoCd %>;
var apTekiyoKbnList = new Array(<% = P_CON_TEKIYO_KBN_BASE %>, <% = P_CON_TEKIYO_KBN_SAT %>, <% = P_CON_TEKIYO_KBN_SUN %>, <% = P_CON_TEKIYO_KBN_SP1 %>, <% = P_CON_TEKIYO_KBN_SP2 %>, <% = P_CON_TEKIYO_KBN_SP3 %>);
	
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
	$("#imgTimeZone").click(function(){
		return confirm("単価時間帯設定がクリアされますが、よろしいですか？");
	});

	<%	End If %>
});
<%
	If vFirst Then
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
	Else
		'日付の妥当チェック
		Call csFuncChkDate
		'日付比較
		Call csFuncDatecompare
		'ブランクチェック
		Call csFuncIsBlank
		'数値チェック（桁指定あり）
		Call csFuncIsNumeric2
	End If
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
	<form action="config_timezone.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
		<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
		<input type="hidden" id="hidSelect" name="hidSelect" value="true" />
		<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" />
		<input type="hidden" id="hidName" name="hidName" />
		<input type="hidden" id="hidKeyCd" name="hidKeyCd" />
	</form>
	<% '【POPUP】店舗検索部 %>
	<div id="divSearchTenpoArea" class="PopupWrapper divSearchTenpoArea">
		<%	Call csSearchTenpo_makeHtml("TMF590-2", agstrKigyoCd) %>
	</div>
	<%	Else %>
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="config_timezone_main.asp"-->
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

Function afInsertTankaTimeHistData(ByVal vTekiyoFromDate, ByVal vTekiyoToDate, ByVal vTankaTimeTekiyoDate)
'************************************************************************
'*	関数名			: Function afInsertTankaTimeHistData
'*	版数			: 001
'*	機能概要		: 単価時間設定_履歴マスタデータ登録処理
'*	引数			: ByVal vTekiyoFromDate:適用開始日付
'*					: ByVal vTekiyoToDate:適用終了日付
'*					: ByVal vTankaTimeTekiyoDate:単価時間適用日付
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afInsertTankaTimeHistData = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsertTankaTimeHistData = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "INSERT INTO [M_単価時間設定_履歴]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[業態CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[適用開始日付]"
	xStr = xStr & ",[適用終了日付]"
	xStr = xStr & ",[単価時間適用日付]"
	xStr = xStr & ",[適用区分]"
	xStr = xStr & ",[単価1開始時間]"
	xStr = xStr & ",[単価1UP設定]"
	xStr = xStr & ",[単価1UP設定区分]"
	xStr = xStr & ",[深夜区分1]"
	xStr = xStr & ",[単価2開始時間]"
	xStr = xStr & ",[単価2UP設定]"
	xStr = xStr & ",[単価2UP設定区分]"
	xStr = xStr & ",[深夜区分2]"
	xStr = xStr & ",[単価3開始時間]"
	xStr = xStr & ",[単価3UP設定]"
	xStr = xStr & ",[単価3UP設定区分]"
	xStr = xStr & ",[深夜区分3]"
	xStr = xStr & ",[単価4開始時間]"
	xStr = xStr & ",[単価4UP設定]"
	xStr = xStr & ",[単価4UP設定区分]"
	xStr = xStr & ",[深夜区分4]"
	xStr = xStr & ",[残業UP設定]"
	xStr = xStr & ",[残業UP設定区分]"
	xStr = xStr & ",[基本単価UP設定]"
	xStr = xStr & ",[基本単価UP設定区分]"
	xStr = xStr & ",[特定単価UP区分]"
	xStr = xStr & ",[特殊日付FROM]"
	xStr = xStr & ",[特殊日付TO]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	'SELECT
	xStr = xStr & "SELECT"
	xStr = xStr & " [企業CD]"
	xStr = xStr & ",[業態CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",'" & vTekiyoFromDate & "' AS [適用開始日付]"
	xStr = xStr & ",'" & vTekiyoToDate & "' AS [適用終了日付]"
	xStr = xStr & ",CASE WHEN ([業態CD] = " & apstrGyotaiCd & " AND [店舗CD] = " & apstrTenpoCd & ")"
	xStr = xStr & " THEN '" & vTankaTimeTekiyoDate & "' ELSE NULL END AS [単価時間適用日付]"
	xStr = xStr & ",[適用区分]"
	xStr = xStr & ",[単価1開始時間]"
	xStr = xStr & ",[単価1UP設定]"
	xStr = xStr & ",[単価1UP設定区分]"
	xStr = xStr & ",[深夜区分1]"
	xStr = xStr & ",[単価2開始時間]"
	xStr = xStr & ",[単価2UP設定]"
	xStr = xStr & ",[単価2UP設定区分]"
	xStr = xStr & ",[深夜区分2]"
	xStr = xStr & ",[単価3開始時間]"
	xStr = xStr & ",[単価3UP設定]"
	xStr = xStr & ",[単価3UP設定区分]"
	xStr = xStr & ",[深夜区分3]"
	xStr = xStr & ",[単価4開始時間]"
	xStr = xStr & ",[単価4UP設定]"
	xStr = xStr & ",[単価4UP設定区分]"
	xStr = xStr & ",[深夜区分4]"
	xStr = xStr & ",[残業UP設定]"
	xStr = xStr & ",[残業UP設定区分]"
	xStr = xStr & ",[基本単価UP設定]"
	xStr = xStr & ",[基本単価UP設定区分]"
	xStr = xStr & ",[特定単価UP区分]"
	xStr = xStr & ",[特殊日付FROM]"
	xStr = xStr & ",[特殊日付TO]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & " FROM [M_単価時間設定]"
	xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertTankaTimeHistData(config_timezone.asp)")
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertTankaTimeHistData(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afInsertTankaTimeHistData = True
	
End Function

Function afInsertTankaTimeHistDataCopy(ByVal vTekiyoFromDate, ByVal vTankaTimeTekiyoDate)
'************************************************************************
'*	関数名			: Function afInsertTankaTimeHistDataCopy
'*	版数			: 001
'*	機能概要		: 単価時間設定_履歴マスタデータ登録処理(上位から複写)
'*	引数			: ByVal vTekiyoFromDate:適用開始日付
'*					: ByVal vTankaTimeTekiyoDate:単価時間適用日付
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTargetGyotaiCd
Dim xRecCnt
Dim xResultCode
	
	afInsertTankaTimeHistDataCopy = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsertTankaTimeHistDataCopy = True
		Exit Function
	End If
	
	If apstrGyotaiCd = "0" Then
		If Not(afGetCopyTargetGyotaiCd(xTargetGyotaiCd)) Then
			Exit Function
		End If
	Else
		xTargetGyotaiCd = "0"
	End If
	
	'SQL文
	xStr = "INSERT INTO [M_単価時間設定_履歴]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[業態CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[適用開始日付]"
	xStr = xStr & ",[適用終了日付]"
	xStr = xStr & ",[単価時間適用日付]"
	xStr = xStr & ",[適用区分]"
	xStr = xStr & ",[単価1開始時間]"
	xStr = xStr & ",[単価1UP設定]"
	xStr = xStr & ",[単価1UP設定区分]"
	xStr = xStr & ",[深夜区分1]"
	xStr = xStr & ",[単価2開始時間]"
	xStr = xStr & ",[単価2UP設定]"
	xStr = xStr & ",[単価2UP設定区分]"
	xStr = xStr & ",[深夜区分2]"
	xStr = xStr & ",[単価3開始時間]"
	xStr = xStr & ",[単価3UP設定]"
	xStr = xStr & ",[単価3UP設定区分]"
	xStr = xStr & ",[深夜区分3]"
	xStr = xStr & ",[単価4開始時間]"
	xStr = xStr & ",[単価4UP設定]"
	xStr = xStr & ",[単価4UP設定区分]"
	xStr = xStr & ",[深夜区分4]"
	xStr = xStr & ",[残業UP設定]"
	xStr = xStr & ",[残業UP設定区分]"
	xStr = xStr & ",[基本単価UP設定]"
	xStr = xStr & ",[基本単価UP設定区分]"
	xStr = xStr & ",[特定単価UP区分]"
	xStr = xStr & ",[特殊日付FROM]"
	xStr = xStr & ",[特殊日付TO]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	'SELECT
	xStr = xStr & "SELECT"
	xStr = xStr & " [企業CD]"
	xStr = xStr & "," & apstrGyotaiCd & " AS [業態CD]"
	xStr = xStr & "," & apstrTenpoCd & " AS [店舗CD]"
	xStr = xStr & ",[適用開始日付]"
	xStr = xStr & ",[適用終了日付]"
	xStr = xStr & ",(CASE WHEN [適用開始日付] = '" & vTekiyoFromDate & "' THEN '" & vTankaTimeTekiyoDate & "' ELSE NULL END) AS [単価時間適用日付]"
	xStr = xStr & ",[適用区分]"
	xStr = xStr & ",[単価1開始時間]"
	xStr = xStr & ",[単価1UP設定]"
	xStr = xStr & ",[単価1UP設定区分]"
	xStr = xStr & ",[深夜区分1]"
	xStr = xStr & ",[単価2開始時間]"
	xStr = xStr & ",[単価2UP設定]"
	xStr = xStr & ",[単価2UP設定区分]"
	xStr = xStr & ",[深夜区分2]"
	xStr = xStr & ",[単価3開始時間]"
	xStr = xStr & ",[単価3UP設定]"
	xStr = xStr & ",[単価3UP設定区分]"
	xStr = xStr & ",[深夜区分3]"
	xStr = xStr & ",[単価4開始時間]"
	xStr = xStr & ",[単価4UP設定]"
	xStr = xStr & ",[単価4UP設定区分]"
	xStr = xStr & ",[深夜区分4]"
	xStr = xStr & ",[残業UP設定]"
	xStr = xStr & ",[残業UP設定区分]"
	xStr = xStr & ",[基本単価UP設定]"
	xStr = xStr & ",[基本単価UP設定区分]"
	xStr = xStr & ",[特定単価UP区分]"
	xStr = xStr & ",[特殊日付FROM]"
	xStr = xStr & ",[特殊日付TO]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & " FROM [M_単価時間設定_履歴]"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 業態CD = " & xTargetGyotaiCd
	xStr = xStr & "   AND 店舗CD = 0"
	xStr = xStr & "   AND NOT EXISTS"
	xStr = xStr & " (SELECT 'X' FROM [M_単価時間設定_履歴] AS T"
	xStr = xStr & "  WHERE T.企業CD = " & agstrKigyoCd
	xStr = xStr & "    AND T.業態CD = " & apstrGyotaiCd
	xStr = xStr & "    AND T.店舗CD = " & apstrTenpoCd
	xStr = xStr & "    AND T.[適用開始日付] = [M_単価時間設定_履歴].[適用開始日付]"
	xStr = xStr & "    AND T.[適用区分] = [M_単価時間設定_履歴].[適用区分]"
	xStr = xStr & " )"
	Call asOutputDebugModeSqlLogTxt("afInsertTankaTimeHistDataCopy(config_timezone.asp)")
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertTankaTimeHistDataCopy(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afInsertTankaTimeHistDataCopy = True
	
End Function

Function afUpdateTankaTimeData()
'************************************************************************
'*	関数名			: Function afUpdateTankaTimeData
'*	版数			: 001
'*	機能概要		: 単価時間設定マスタデータ更新処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTekiyoKbn
Dim xIdx
Dim xRecCnt
Dim xResultCode
	
	afUpdateTankaTimeData = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdateTankaTimeData = True
		Exit Function
	End If
	
	' DELETE-INSERTで実装
	If Not(afDeleteTankaTimeData()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Function
	End If
	
	For Each xTekiyoKbn in apTekiyoKbnList
		
		If afRequestTankaTime(xTekiyoKbn, 1) <> "''" Then
			'単価時間1定義時のみ処理
			
			'SQL文
			xStr = "INSERT INTO [M_単価時間設定]"
			xStr = xStr & "([企業CD]"
			xStr = xStr & ",[業態CD]"
			xStr = xStr & ",[店舗CD]"
			xStr = xStr & ",[適用区分]"
			For xIdx = 1 To 4
				xStr = xStr & ",[単価" & xIdx & "開始時間]"
				xStr = xStr & ",[単価" & xIdx & "UP設定]"
				xStr = xStr & ",[単価" & xIdx & "UP設定区分]"
				xStr = xStr & ",[深夜区分" & xIdx & "]"
			Next
			xStr = xStr & ",[残業UP設定]"
			xStr = xStr & ",[残業UP設定区分]"
			xStr = xStr & ",[基本単価UP設定]"
			xStr = xStr & ",[基本単価UP設定区分]"
			xStr = xStr & ",[特定単価UP区分]"
			xStr = xStr & ",[特殊日付FROM]"
			xStr = xStr & ",[特殊日付TO]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & "VALUES"
			xStr = xStr & "(" & agstrKigyoCd		'<企業CD, numeric,>
			xStr = xStr & "," & apstrGyotaiCd		'<業態CD, numeric,>
			xStr = xStr & "," & apstrTenpoCd		'<店舗CD, numeric,>
			xStr = xStr & "," & xTekiyoKbn			'<適用区分, numeric,>
			For xIdx = 1 To 4
				xStr = xStr & "," & afRequestTankaTime(xTekiyoKbn, xIdx)	'<単価1～4開始時間, varchar(5),>
				xStr = xStr & "," & afRequestTankaUpNum(xTekiyoKbn, xIdx)	'<単価1～4UP設定, money,>
				xStr = xStr & "," & afRequestTankaUpKbn(xTekiyoKbn, xIdx)	'<単価1～4UP設定区分, numeric,>
				xStr = xStr & "," & afRequestTankaNight(xTekiyoKbn, xIdx)	'<深夜区分1～4, numeric,>
			Next
			xStr = xStr & "," & afRequestOverUpNum(xTekiyoKbn)		'<残業UP設定, money,>
			xStr = xStr & "," & afRequestOverUpKbn(xTekiyoKbn)		'<残業UP設定区分, numeric,>
			xStr = xStr & "," & afRequestBaseUpNum(xTekiyoKbn)		'<基本単価UP設定, money,>
			xStr = xStr & "," & afRequestBaseUpKbn(xTekiyoKbn)		'<基本単価UP設定区分, numeric,>
			xStr = xStr & "," & afRequestSpecialUpKbn(xTekiyoKbn)	'<特定単価UP区分, numeric,>
			xStr = xStr & "," & afRequestDateFrom(xTekiyoKbn)		'<特殊日付FROM, varchar(5),>
			xStr = xStr & "," & afRequestDateTo(xTekiyoKbn)			'<特殊日付TO, varchar(5),>
			xStr = xStr & ",'" & agstrUserId & "'"			'<ﾕｰｻﾞID, varchar(8),>
			xStr = xStr & ",'" & agstrCreateDate & "')"		'<更新日付, varchar(19),>)"
			Call asOutputDebugModeSqlLogTxt("afUpdateTankaTimeData(config_timezone.asp)")
			
			'INSERT実行
            xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateTankaTimeData(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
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

		End If
	Next
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdateTankaTimeData = True
	
End Function

Function afUpdate_Kintai_TankaTime()
'************************************************************************
'*	関数名			: Function afUpdate_Kintai_TankaTime
'*	版数			: 001
'*	機能概要		: M_勤怠基本の更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afUpdate_Kintai_TankaTime = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Kintai_TankaTime = True
		Exit Function
	End If
	
	'SQL文
	xStr = "UPDATE [M_勤怠基本]"
	xStr = xStr & " SET"
	xStr = xStr & "  [単価1開始時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 1)
	xStr = xStr & ", [深夜区分1] = " & afRequestTankaNight(P_CON_TEKIYO_KBN_BASE, 1)
	xStr = xStr & ", [単価2開始時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 2)
	xStr = xStr & ", [深夜区分2] = " & afRequestTankaNight(P_CON_TEKIYO_KBN_BASE, 2)
	xStr = xStr & ", [単価3開始時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 3)
	xStr = xStr & ", [深夜区分3] = " & afRequestTankaNight(P_CON_TEKIYO_KBN_BASE, 3)
	xStr = xStr & ", [単価4開始時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 4)
	xStr = xStr & ", [深夜区分4] = " & afRequestTankaNight(P_CON_TEKIYO_KBN_BASE, 4)
	xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
	xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afUpdate_Kintai_TankaTime(config_timezone.asp)")
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_Kintai_TankaTime(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afUpdate_Kintai_TankaTime = True
	
End Function

Function afUpdate_Shift_TankaTime()
'************************************************************************
'*	関数名			: Function afUpdate_Shift_TankaTime
'*	版数			: 001
'*	機能概要		: M_ｼﾌﾄ基本の更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afUpdate_Shift_TankaTime = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Shift_TankaTime = True
		Exit Function
	End If
	
	'SQL文
	xStr = "UPDATE [M_ｼﾌﾄ基本]"
	xStr = xStr & " SET"
	xStr = xStr & "  [単価1時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 1)
	xStr = xStr & ", [単価2時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 2)
	xStr = xStr & ", [単価3時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 3)
	xStr = xStr & ", [単価4時間] = " & afRequestTankaTime(P_CON_TEKIYO_KBN_BASE, 4)
	xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
	xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afUpdate_Shift_TankaTime(config_timezone.asp)")
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_Shift_TankaTime(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afUpdate_Shift_TankaTime = True
	
End Function

Function afDeleteTankaTimeData()
'************************************************************************
'*	関数名			: Function afDeleteTankaTimeData
'*	版数			: 001
'*	機能概要		: 単価時間設定マスタデータ削除処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDeleteTankaTimeData = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afDeleteTankaTimeData = True
		Exit Function
	End If
	
	'SQL文
	xStr = "DELETE FROM [M_単価時間設定]"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	If apstrTenpoCd = "0" Then
		xStr = xStr & "   AND 業態CD = " & apstrGyotaiCd
	End If
	xStr = xStr & "   AND 店舗CD = " & apstrTenpoCd
	Call asOutputDebugModeSqlLogTxt("afDeleteTankaTimeData(config_timezone.asp)")
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeleteTankaTimeData(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afDeleteTankaTimeData = True
	
End Function

Function afGetTankaTimeTekiyoFlg(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTankaTimeTekiyoFlg
'*	版数			: 001
'*	機能概要		: 単価時間適用日付フラグ取得処理
'*	引数			: ByRef rValue：単価時間適用日付フラグ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetTankaTimeTekiyoFlg = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = 0
		afGetTankaTimeTekiyoFlg = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT 単価時間適用日付使用ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_企業修正"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetTankaTimeTekiyoFlg(config_timezone.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTankaTimeTekiyoFlg(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rValue = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetTankaTimeTekiyoFlg = True
	
End Function

Function afGetTankaTimeTekiyoDate(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTankaTimeTekiyoDate
'*	版数			: 001
'*	機能概要		: 単価時間適用日付取得処理
'*	引数			: ByRef rValue：単価時間適用日付(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetTankaTimeTekiyoDate = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = ""
		afGetTankaTimeTekiyoDate = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT Max(単価時間適用日付)"
	xStr = xStr & " FROM M_単価時間設定_履歴"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 業態CD = " & apstrGyotaiCd
	xStr = xStr & "   AND 店舗CD = " & apstrTenpoCd
	Call asOutputDebugModeSqlLogTxt("afGetTankaTimeTekiyoDate(config_timezone.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTankaTimeTekiyoFlg(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If IsNull(rValue) Then
			rValue = ""
		End If
    Case SQL_DATA_NONE
		rValue = ""
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetTankaTimeTekiyoDate = True
	
End Function

Function afGetTekiyoEndDate(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTekiyoEndDate
'*	版数			: 001
'*	機能概要		: 単価時間適用終了日付取得処理
'*	引数			: ByRef rValue：単価時間適用終了日付(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetTekiyoEndDate = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = ""
		afGetTekiyoEndDate = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT Max(適用終了日付)"
	xStr = xStr & " FROM M_単価時間設定_履歴"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	'xStr = xStr & "   AND 業態CD = " & apstrGyotaiCd
	'xStr = xStr & "   AND 店舗CD = " & apstrTenpoCd
	Call asOutputDebugModeSqlLogTxt("afGetTekiyoEndDate(config_timezone.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTekiyoEndDate(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If IsNull(rValue) Then
			rValue = ""
		End If
    Case SQL_DATA_NONE
		rValue = ""
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetTekiyoEndDate = True
	
End Function

Function afNotExistTankaTimeHistData(ByVal vTekiyoToDate)
'************************************************************************
'*	関数名			: Function afNotExistTankaTimeHistData
'*	版数			: 001
'*	機能概要		: M_単価時間設定_履歴の非存在チェック
'*	引数			: ByVal vTekiyoToDate:適用終了日付
'*	戻り値			: レコードが存在しない時場合True
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xValue
Dim xResultCode
	
	afNotExistTankaTimeHistData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = ""
		afNotExistTankaTimeHistData = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT COUNT(企業CD)"
	xStr = xStr & " FROM M_単価時間設定_履歴"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 業態CD = " & apstrGyotaiCd
	xStr = xStr & "   AND 店舗CD = " & apstrTenpoCd
	xStr = xStr & "   AND 適用終了日付 = '" & vTekiyoToDate & "'"
	Call asOutputDebugModeSqlLogTxt("afNotExistTankaTimeHistData(config_timezone.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xValue, "afNotExistTankaTimeHistData(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If xValue = 0 Then
			afNotExistTankaTimeHistData = True
		End If
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
End Function

Function afGetCopyTargetGyotaiCd(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetCopyTargetGyotaiCd
'*	版数			: 001
'*	機能概要		: 単価時間設定_履歴マスタデータ登録用業態コード取得処理
'*	引数			: ByRef rValue：業態コード(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetCopyTargetGyotaiCd = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = "0"
		afGetCopyTargetGyotaiCd = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT DISTINCT 業態CD"
	xStr = xStr & " FROM M_単価時間設定_履歴"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & " AND 業態CD = (SELECT 業態CD FROM M_店舗 WHERE 企業CD = " & agstrKigyoCd & " AND 店舗CD=" & apstrTenpoCd & ")"
	Call asOutputDebugModeSqlLogTxt("afGetCopyTargetGyotaiCd(config_timezone.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetCopyTargetGyotaiCd(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rValue = "0"
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetCopyTargetGyotaiCd = True
	
End Function

Function afGetTankaTimeData(ByRef rListTbl(), ByRef rListCnt, ByRef rSqlResult, ByVal vKigyoCd, ByVal vGyotaiCd, ByVal vTenpoCd)
'************************************************************************
'*	関数名			: Function afGetTankaTimeData
'*	版数			: 001
'*	機能概要		: 単価時間設定マスタデータ取得処理
'*	引数			: ByRef rListTbl：単価時間設定マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByRef rSqlResult：SQL実行結果(OUT)
'*					: ByVal vKigyoCd：企業CD(IN)
'*					: ByVal vGyotaiCd：業態CD(IN)
'*					: ByVal vTenpoCd：店舗CD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	
	afGetTankaTimeData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 1
		Redim Preserve rListTbl(P_CON_TANKA_TIME_COL_DATE_TO, 0)
		rListTbl(P_CON_TANKA_TIME_COL_TEKIYO_KBN, 0) = P_CON_TEKIYO_KBN_BASE
		rListTbl(P_CON_TANKA_TIME_COL_TIME_1, 0) = "05:00"
		rListTbl(P_CON_TANKA_TIME_COL_TIME_2, 0) = "22:00"
		rListTbl(P_CON_TANKA_TIME_COL_TIME_3, 0) = ""
		rListTbl(P_CON_TANKA_TIME_COL_TIME_4, 0) = ""
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_1, 0) = 0
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_2, 0) = 1
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_3, 0) = 0
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_4, 0) = 0
		rListTbl(P_CON_TANKA_TIME_COL_UPKBN_1, 0) = 1
		rListTbl(P_CON_TANKA_TIME_COL_UPKBN_2, 0) = 1
		rListTbl(P_CON_TANKA_TIME_COL_UPKBN_3, 0) = 1
		rListTbl(P_CON_TANKA_TIME_COL_UPKBN_4, 0) = 1
		rListTbl(P_CON_TANKA_TIME_COL_OVER_UPKBN, 0) = 1
		afGetTankaTimeData = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  適用区分"
	xStr = xStr & ", 単価1開始時間"
	xStr = xStr & ", 単価1UP設定"
	xStr = xStr & ", 単価1UP設定区分"
	xStr = xStr & ", 深夜区分1"
	xStr = xStr & ", 単価2開始時間"
	xStr = xStr & ", 単価2UP設定"
	xStr = xStr & ", 単価2UP設定区分"
	xStr = xStr & ", 深夜区分2"
	xStr = xStr & ", 単価3開始時間"
	xStr = xStr & ", 単価3UP設定"
	xStr = xStr & ", 単価3UP設定区分"
	xStr = xStr & ", 深夜区分3"
	xStr = xStr & ", 単価4開始時間"
	xStr = xStr & ", 単価4UP設定"
	xStr = xStr & ", 単価4UP設定区分"
	xStr = xStr & ", 深夜区分4"
	xStr = xStr & ", 残業UP設定"
	xStr = xStr & ", 残業UP設定区分"
	xStr = xStr & ", 基本単価UP設定"
	xStr = xStr & ", 基本単価UP設定区分"
	xStr = xStr & ", 特定単価UP区分"
	xStr = xStr & ", 特殊日付FROM"
	xStr = xStr & ", 特殊日付TO"
	xStr = xStr & " FROM M_単価時間設定"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	If vTenpoCd = "0" Then
		xStr = xStr & "   AND 業態CD = " & vGyotaiCd
	End If
	xStr = xStr & "   AND 店舗CD = " & vTenpoCd
	xStr = xStr & " ORDER BY"
	xStr = xStr & "  業態CD,適用区分"
	Call asOutputDebugModeSqlLogTxt("afGetTankaTimeData(config_timezone.asp)")

    rSqlResult = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetTankaTimeData(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case rSqlResult
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Dim xTemp
		If vTenpoCd <> "0" Then
			If Not(afGetTankaTimeData(rListTbl, rListCnt, xTemp, vKigyoCd, afGetGyotaiCd(vKigyoCd, vTenpoCd), "0")) Then
				Exit Function
			End If
		ElseIf vGyotaiCd <> "0" Then
			If Not(afGetTankaTimeData(rListTbl, rListCnt, xTemp, vKigyoCd, "0", "0")) Then
				Exit Function
			End If
		Else
			If Not(afGetTankaTimeDataFromKintai(rListTbl, rListCnt)) Then
				Exit Function
			End If
		End If
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(rSqlResult) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetTankaTimeData = True
	
End Function

Function afGetTankaTimeDataFromKintai(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTankaTimeDataFromKintai
'*	版数			: 001
'*	機能概要		: M_勤怠基本から単価時間設定データ取得処理
'*	引数			: ByRef rListTbl：単価時間設定データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xResultCode
	
	afGetTankaTimeDataFromKintai = False
	
	'デフォルト
	Erase rListTbl
	rListCnt = 1
	Redim Preserve rListTbl(P_CON_TANKA_TIME_COL_DATE_TO, 0)
	rListTbl(P_CON_TANKA_TIME_COL_TEKIYO_KBN, 0) = P_CON_TEKIYO_KBN_BASE
	rListTbl(P_CON_TANKA_TIME_COL_TIME_1, 0) = "05:00"
	rListTbl(P_CON_TANKA_TIME_COL_TIME_2, 0) = "22:00"
	rListTbl(P_CON_TANKA_TIME_COL_TIME_3, 0) = ""
	rListTbl(P_CON_TANKA_TIME_COL_TIME_4, 0) = ""
	rListTbl(P_CON_TANKA_TIME_COL_NIGHT_1, 0) = 0
	rListTbl(P_CON_TANKA_TIME_COL_NIGHT_2, 0) = 1
	rListTbl(P_CON_TANKA_TIME_COL_NIGHT_3, 0) = 0
	rListTbl(P_CON_TANKA_TIME_COL_NIGHT_4, 0) = 0
	rListTbl(P_CON_TANKA_TIME_COL_UPKBN_1, 0) = 1
	rListTbl(P_CON_TANKA_TIME_COL_UPKBN_2, 0) = 1
	rListTbl(P_CON_TANKA_TIME_COL_UPKBN_3, 0) = 1
	rListTbl(P_CON_TANKA_TIME_COL_UPKBN_4, 0) = 1
	rListTbl(P_CON_TANKA_TIME_COL_OVER_UPKBN, 0) = 1
	If agblnDummyMode Then
		afGetTankaTimeDataFromKintai = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間"
	xStr = xStr & ", 深夜区分1,深夜区分2,深夜区分3,深夜区分4"
	xStr = xStr & " FROM M_単価時間設定"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetTankaTimeDataFromKintai(config_timezone.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTempCnt, xTempTbl, "afGetTankaTimeDataFromKintai(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If xTempTbl(0,0) <> "" Then
			rListTbl(P_CON_TANKA_TIME_COL_TIME_1, 0) = xTempTbl(0,0)
		End If
		rListTbl(P_CON_TANKA_TIME_COL_TIME_2, 0) = xTempTbl(1,0)
		rListTbl(P_CON_TANKA_TIME_COL_TIME_3, 0) = xTempTbl(2,0)
		rListTbl(P_CON_TANKA_TIME_COL_TIME_4, 0) = xTempTbl(3,0)
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_1, 0) = xTempTbl(4,0)
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_2, 0) = xTempTbl(5,0)
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_3, 0) = xTempTbl(6,0)
		rListTbl(P_CON_TANKA_TIME_COL_NIGHT_4, 0) = xTempTbl(7,0)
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
	
	afGetTankaTimeDataFromKintai = True
	
End Function

Function afGetGyotaiCd(ByVal vKigyoCd, ByVal vTenpoCd)
'************************************************************************
'*	関数名			: Function afGetGyotaiCd
'*	版数			: 001
'*	機能概要		: 業態コード取得処理
'*	引数			: ByVal vKigyoCd：企業CD(IN)
'*					: ByVal vTenpoCd：店舗CD(IN)
'*	戻り値			: 業態CD
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xValue
Dim xResultCode
	
	afGetGyotaiCd = "0"
	
	If agblnDummyMode Then
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT 業態CD"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	xStr = xStr & "   AND 店舗CD = " & vTenpoCd
	Call asOutputDebugModeSqlLogTxt("afGetGyotaiCd(config_timezone.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xValue, "afGetGyotaiCd(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetGyotaiCd = xValue
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
End Function

Function afMakeWk_Saikeisan(ByVal vIsUpdate)
'************************************************************************
'*	関数名			: Function afMakeWk_Saikeisan
'*	版数			: 001
'*	機能概要		: 再計算対象のワーク登録
'*	引数			: vIsUpdate：更新フラグ(True：更新、False：削除)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xShimebi        '締日
Dim xGetsudoFlg     '月度ﾌﾗｸﾞ
Dim xShimebiPa      '締日PA
Dim xGetsudoFlgPa   '月度ﾌﾗｸﾞPA

Dim xShoribi        '処理日
Dim xKonGetsudo     '今月度
Dim xKonGetsudoPa   '今月度PA
Dim xGetsudo        '対象月度
Dim xGetsudoPa      '対象月度PA
Dim xGetsudoFrom    '月度開始日
Dim xGetsudoTo      '月度終了日
Dim xGetsudoFromPa  '月度開始日PA
Dim xGetsudoToPa    '月度終了日PA

Dim xIdx
Dim xChgCnt

Dim xTekiyoKbn
Dim xTekiyoKbnChg()

Dim xTankaJikanAll
Dim xTankaJikanAllChg()

Dim xSpDateFrom
Dim xSpDateFromChg()
Dim xSpDateTo
Dim xSpDateToChg()

Dim xTankaJikanAllBefore()
Dim xSpDateFromBefore()
Dim xSpDateToBefore()

Dim xFormatStr
Dim xCnt

	afMakeWk_Saikeisan = False

    xChgCnt = 0

	For Each xTekiyoKbn in apTekiyoKbnList
        '単価時間設定マスタの取得
        If Not afGet_TankaJikanM(xTekiyoKbn) Then Exit Function

        If vIsUpdate And afRequestTankaTime(xTekiyoKbn, 1) <> "''" Then
            '画面値の設定
            xTankaJikanAll = ""
		    For xIdx = 1 To 4
                If afRequestTankaUpKbn(xTekiyoKbn, xIdx) = 1 And afRequestTankaUpNum(xTekiyoKbn, xIdx) > 0 Then
                    xFormatStr = "000.00"
                Else
                    xFormatStr = "000000"
                End If
			    xTankaJikanAll = xTankaJikanAll & afFormat(afRequestTankaUpNum(xTekiyoKbn, xIdx), xFormatStr)   '<単価1～4UP設定, money,>
			    xTankaJikanAll = xTankaJikanAll & afRequestTankaUpKbn(xTekiyoKbn, xIdx)	                        '<単価1～4UP設定区分, numeric,>
		    Next
            If afRequestOverUpKbn(xTekiyoKbn) = 1 And afRequestOverUpNum(xTekiyoKbn) > 0 Then
                xFormatStr = "000.00"
            Else
                xFormatStr = "000000"
            End If
		    xTankaJikanAll  = xTankaJikanAll & afFormat(afRequestOverUpNum(xTekiyoKbn), xFormatStr)		        '<残業UP設定, money,>
		    xTankaJikanAll  = xTankaJikanAll & afRequestOverUpKbn(xTekiyoKbn)		                            '<残業UP設定区分, numeric,>
            If afRequestBaseUpKbn(xTekiyoKbn) = 1 And afRequestBaseUpNum(xTekiyoKbn) > 0 Then
                xFormatStr = "000.00"
            Else
                xFormatStr = "000000"
            End If
		    xTankaJikanAll  = xTankaJikanAll & afFormat(afRequestBaseUpNum(xTekiyoKbn), xFormatStr)		        '<基本単価UP設定, money,>
		    xTankaJikanAll  = xTankaJikanAll & afRequestBaseUpKbn(xTekiyoKbn)		                            '<基本単価UP設定区分, numeric,>
		    xTankaJikanAll  = xTankaJikanAll & afDate(afRequestDateFrom(xTekiyoKbn))		                    '<特殊日付FROM, varchar(5),>
		    xTankaJikanAll  = xTankaJikanAll & afDate(afRequestDateTo(xTekiyoKbn))			                    '<特殊日付TO, varchar(5),>
            xSpDateFrom     = afDate(afRequestDateFrom(xTekiyoKbn))
            xSpDateTo       = afDate(afRequestDateTo(xTekiyoKbn))
        Else
            xTankaJikanAll = afGet_TankaJikanNone(xTekiyoKbn)
        End If
        '変更有無のチェック
        If afIs_Change(xTankaJikanAll) Then
            Redim Preserve xTekiyoKbnChg(xChgCnt)
            Redim Preserve xTankaJikanAllChg(xChgCnt)
            Redim Preserve xSpDateFromChg(xChgCnt)
            Redim Preserve xSpDateToChg(xChgCnt)
            Redim Preserve xTankaJikanAllBefore(xChgCnt)
            Redim Preserve xSpDateFromBefore(xChgCnt)
            Redim Preserve xSpDateToBefore(xChgCnt)

            xTekiyoKbnChg(xChgCnt)          = xTekiyoKbn
            xTankaJikanAllChg(xChgCnt)      = xTankaJikanAll
            xSpDateFromChg(xChgCnt)         = xSpDateFrom
            xSpDateToChg(xChgCnt)           = xSpDateTo
            xTankaJikanAllBefore(xChgCnt)   = apstrTankaJikanM
            xSpDateFromBefore(xChgCnt)      = apstrTankaJikanSpFrom
            xSpDateToBefore(xChgCnt)        = apstrTankaJikanSpTo
            xChgCnt = xChgCnt + 1
        End If
    Next

    If xChgCnt = 0 Then
        afMakeWk_Saikeisan = True
        Exit Function
    End If

    '勤怠締情報の取得
    If Not afGet_KintaiSime(xShimebi, xGetsudoFlg, xShimebiPa, xGetsudoFlgPa, xCnt) Then Exit Function

    If xCnt = 0 Then Exit Function

    '処理日を設定
    xShoribi = Format(agstrCreateDate, "YYYY/MM/DD")

    '今月度の取得
	Call csGetGetudo(xShoribi, xShimebi, xGetsudoFlg, xKonGetsudo)
    '今月度PAの取得
	Call csGetGetudo(xShoribi, xShimebiPa, xGetsudoFlgPa, xKonGetsudoPa)

    '月度単位のループ
	For xIdx = 2 To 0 Step -1
        '対象月度の設定
        xGetsudo = Format(Dateadd("m", -xIdx, xKonGetsudo),"YYYY/MM")
        xGetsudoPa = Format(Dateadd("m", -xIdx, xKonGetsudoPa),"YYYY/MM")

        '対象月度開始日、終了日の取得
	    Call csGetGetudoDate(xGetsudo, xShimebi, xGetsudoFlg, xGetsudoFrom, xGetsudoTo)
	    Call csGetGetudoDate(xGetsudoPa, xShimebiPa, xGetsudoFlgPa, xGetsudoFromPa, xGetsudoToPa)

        '今月度の場合、月度終了日に処理日を設定
        If xIdx = 0 Then
            xGetsudoTo = xShoribi
            xGetsudoToPa = xShoribi
        End If

        For xChgCnt = 0 To UBound(xTekiyoKbnChg)
            '人件費再計算対象をワークテーブルに登録
            '----社員
            If Not afInsert_KintaiSaikeisanJinkenhi_Work(xGetsudo, xGetsudoFrom, xGetsudoTo, True, xTekiyoKbnChg(xChgCnt), xTankaJikanAllChg(xChgCnt), xSpDateFromChg(xChgCnt), xSpDateToChg(xChgCnt), xTankaJikanAllBefore(xChgCnt), xSpDateFromBefore(xChgCnt), xSpDateToBefore(xChgCnt), vIsUpdate) Then Exit Function
            '---- PA
            If Not afInsert_KintaiSaikeisanJinkenhi_Work(xGetsudoPa, xGetsudoFromPa, xGetsudoToPa, False, xTekiyoKbnChg(xChgCnt), xTankaJikanAllChg(xChgCnt), xSpDateFromChg(xChgCnt), xSpDateToChg(xChgCnt), xTankaJikanAllBefore(xChgCnt), xSpDateFromBefore(xChgCnt), xSpDateToBefore(xChgCnt), vIsUpdate) Then Exit Function
        Next
	Next

	afMakeWk_Saikeisan = True
	
End Function

Function afGet_TankaJikanM(ByVal vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGet_TankaJikanM
'*	版数			: 001
'*	機能概要		: 単価時間設定マスタ情報の取得
'*	引数			: vTekiyoKbn ：適用区分
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
	
	afGet_TankaJikanM = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afGet_TankaJikanM = True
		Exit Function
	End If
	
	'SQL文(M_単価時間設定からデータ取得)
	xStr = "SELECT"
   	xStr = xStr & " " & afGet_TankaJikanAllColumnSql
	xStr = xStr & ", CASE WHEN ISNULL([M_単価時間設定].[特殊日付FROM], '') <> '' THEN [M_単価時間設定].[特殊日付FROM] ELSE '99/99' END AS 特殊日付FROM"
	xStr = xStr & ", CASE WHEN ISNULL([M_単価時間設定].[特殊日付TO],   '') <> '' THEN [M_単価時間設定].[特殊日付TO]   ELSE '99/99' END AS 特殊日付TO"
	xStr = xStr & " FROM [M_単価時間設定] WITH(NOLOCK)"
	xStr = xStr & " WHERE [M_単価時間設定].[企業CD] = " & agstrKigyoCd
    If apstrGyotaiCd <> 0 Then
	    xStr = xStr & "   AND [M_単価時間設定].[業態CD] = " & apstrGyotaiCd
    End If
    If apstrTenpoCd <> 0 Then
    	xStr = xStr & "   AND [M_単価時間設定].[店舗CD] = " & apstrTenpoCd
    End If
   	xStr = xStr & "   AND [M_単価時間設定].[適用区分] = " & vTekiyoKbn

	Call asOutputDebugModeSqlLogTxt("afGet_TankaJikanM(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGet_TankaJikanM(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrTankaJikanM = CStr(xListTbl(0, 0))
        apstrTankaJikanSpFrom = CStr(xListTbl(1, 0))
        apstrTankaJikanSpTo = CStr(xListTbl(2, 0))
    Case SQL_DATA_NONE
        apstrTankaJikanM = afGet_TankaJikanNone(vTekiyoKbn)
        apstrTankaJikanSpFrom = "99/99"
        apstrTankaJikanSpTo = "99/99"
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGet_TankaJikanM = True
	
End Function

Function afIs_Change(ByVal vTankaJikanAll)
'************************************************************************
'*	関数名			: Function afIs_Change
'*	版数			: 001
'*	機能概要		: 変更有無のチェック
'*	引数			: xTankaJikanAll：単価時間情報
'*	戻り値			: True:変更有時、False:変更無時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	
	If agblnDummyMode Then
		'ダミー時は処理なし
    	afIs_Change = False
		Exit Function
	End If
	
    If apstrTankaJikanM  = vTankaJikanAll Then
        afIs_Change = False '変更無
    Else
        afIs_Change = True  '変更有
    End If
	
End Function

Function afInsert_KintaiSaikeisanJinkenhi_Work(ByVal vGetsudo, ByVal vGetsudoFrom, ByVal vGetsudoTo, ByVal vIsShain, ByVal vTekiyoKbnChg, ByVal vTankaJikanAllChg, ByVal vSpDateFromChg, ByVal vSpDateToChg, ByVal vTankaJikanAllBefore, ByVal vSpDateFromBefore, ByVal vSpDateToBefore, ByVal vIsUpdate)
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanJinkenhi_Work
'*	機能概要		: WM_再計算対象社員の登録(人件費)
'*	引数			: vGetsudo            ：月度
'*	    			: vGetsudoFrom        ：月度開始日
'*	    			: vGetsudoTo          ：月度終了日
'*	    			: vIsShain            ：社員=True, 社員以外=False
'*	    			: vTekiyoKbnChg       ：適用区分
'*	    			: vTankaJikanAllChg   ：単価時間設定情報
'*	    			: vSpDateFromChg      ：特殊時間FROM
'*	    			: vSpDateToChg        ：特殊時間TO
'*	    			: vTankaJikanAllBefore：単価時間設定情報(変更前)
'*	    			: vSpDateFromBefore   ：特殊時間FROM(変更前)
'*	    			: vSpDateToBefore     ：特殊時間TO(変更前)
'*	    			: vIsUpdate           ：True：更新、False：削除
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xIdx
Dim xRecCnt
Dim xResultCode

Dim xStrOptSelect
Dim xYusenRank
	
	afInsert_KintaiSaikeisanJinkenhi_Work = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_KintaiSaikeisanJinkenhi_Work = True
		Exit Function
	End If

    xStr = "INSERT INTO [WM_再計算対象社員] ("
	xStr = xStr & afGet_WkInsertColumnSql
	xStr = xStr & ")"
	xStr = xStr & " SELECT"
	xStr = xStr & afGet_WkSelectValueSql(vGetsudo, vGetsudoFrom, vGetsudoTo, P_CON_SAIKEISANKBN_JINKENHI)
	xStr = xStr & " FROM ("

    xStrOptSelect = ""

    If vTankaJikanAllChg <> afGet_TankaJikanNone(vTekiyoKbnChg) Then
        xYusenRank = P_CON_YUSEN_RANK_1
    Else
        xYusenRank = P_CON_YUSEN_RANK_2
    End If

   	xStr = xStr & " " & afGet_ShinkyuShaniSelectSql(vGetsudoFrom, True, False, xStrOptSelect, "") & ") TMP_社員"
	xStr = xStr & " LEFT JOIN (" & afGet_TankaJikanMByPrioritySql(vTekiyoKbnChg, vGetsudoFrom, vIsShain, xYusenRank) & ") TMP_単価時間設定"
	xStr = xStr & " ON"
	xStr = xStr & "   [TMP_社員].[企業CD] = [TMP_単価時間設定].[企業CD]"
	xStr = xStr & " AND"
	xStr = xStr & "   [TMP_社員].[現店舗CD] = [TMP_単価時間設定].[店舗CD]"

	xStr = xStr & " WHERE"
    '業態設定
    If apstrGyotaiCd <> 0 Then
        xStr = xStr & "    [TMP_社員].[企業CD]  = " & agstrKigyoCd
        xStr = xStr & "  AND"
       	xStr = xStr & "    [TMP_社員].[業態CD] = " & apstrGyotaiCd
        xStr = xStr & "  AND"
       	xStr = xStr & "    [TMP_社員].[企業CD] = [TMP_社員].[参照企業CD]"
    '店舗設定
    ElseIf apstrTenpoCd <> 0 Then
       	xStr = xStr & "    [TMP_社員].[企業CD] = " & agstrKigyoCd
        xStr = xStr & "  AND"
	    xStr = xStr & "    [TMP_社員].[現店舗CD] = " & apstrTenpoCd
    '企業・FC設定
    Else
       	xStr = xStr & "    [TMP_社員].[参照企業CD] = " & agstrKigyoCd
    End If

   	xStr = xStr & " AND "
    If vIsShain Then
	    xStr = xStr & "  [TMP_社員].[社員区分] = " & P_CON_SHAINKBN_SHAIN
    Else
	    xStr = xStr & "  [TMP_社員].[社員区分] <> " & P_CON_SHAINKBN_SHAIN
    End If

   	xStr = xStr & " AND "
	xStr = xStr & "  [TMP_社員].[給与区分] = " & P_CON_KYUYOKBN_JIKYU

    'B_勤怠締集計Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_ShimeShukeiFSelectSql(vGetsudo)
	xStr = xStr & "  )"
    'B_勤怠再計算対象Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_SaikeisanTaishoSelectSql(vGetsudo, P_CON_SAIKEISANKBN_JINKENHI)
	xStr = xStr & "  )"

    '業態設定
    If apstrGyotaiCd <> 0 Then
	    xStr = xStr & " AND"
        xStr = xStr & "  [TMP_単価時間設定].[区分] <= " & P_CON_YUSEN_GYOTAI
    '企業・FC設定
    ElseIf apstrTenpoCd = 0 Then
	    xStr = xStr & " AND"
        xStr = xStr & "  [TMP_単価時間設定].[区分] <= " & P_CON_YUSEN_KIGYO
    End If

    xStr = xStr & " AND"
    xStr = xStr & "  ISNULL([TMP_単価時間設定].[単価時間全部], '" & afGet_TankaJikanNone(vTekiyoKbnChg) & "') <> "
    If vTankaJikanAllChg <> afGet_TankaJikanNone(vTekiyoKbnChg) Then
        xStr = xStr & "'" & vTankaJikanAllChg & "'"
    Else
        If apstrGyotaiCd = 0 And apstrTenpoCd = 0 Then
            xStr = xStr & "'" & afGet_TankaJikanNone(vTekiyoKbnChg) & "'"
        Else
            xStr = xStr & "'" & vTankaJikanAllBefore & "'"
        End If
    End If

    If vTekiyoKbnChg >= P_CON_TEKIYO_KBN_SP1 Then
        xStr = xStr & " AND ("
        'SP期間に設定がある場合
        If vTankaJikanAllChg <> afGet_TankaJikanNone(vTekiyoKbnChg) Then

            'SP期間が年跨ぎではない場合
            If vSpDateFromChg <= vSpDateToChg Then
                '月度範囲が年跨ぎではない場合
                If Right(vGetsudoFrom, 5) <= Right(vGetsudoTo, 5) Then
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' <= '" & vSpDateToChg & "'"
                    xStr = xStr & "   AND "
                    xStr = xStr & "     '" & vSpDateFromChg & "' <= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
               '月度範囲が年跨ぎの場合
                Else
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' >= '" & vSpDateToChg & "'"
                    xStr = xStr & "   OR "
                    xStr = xStr & "     '" & vSpDateFromChg & "' >= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
                End If
            'SP期間が年跨ぎの場合
            Else
                '月度範囲が年跨ぎではない場合
                If Right(vGetsudoFrom, 5) <= Right(vGetsudoTo, 5) Then
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' <= '" & vSpDateToChg & "'"
                    xStr = xStr & "   OR "
                    xStr = xStr & "     '" & vSpDateFromChg & "' <= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
                '月度範囲が年跨ぎの場合
                Else
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' >= '" & vSpDateToChg & "'"
                    xStr = xStr & "   AND "
                    xStr = xStr & "     '" & vSpDateFromChg & "' >= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
                End If
            End If

            'SP期間に変更がある場合
            If (vSpDateFromBefore <> "99/99" And vSpDateToBefore <> "99/99") And (vSpDateFromChg <> vSpDateFromBefore Or vSpDateToChg <> vSpDateToBefore) Then
                xStr = xStr & "  OR"
                'SP期間が年跨ぎではない場合
                If vSpDateFromChg <= vSpDateToChg Then
                    '月度範囲が年跨ぎではない場合
                    If Right(vGetsudoFrom, 5) <= Right(vGetsudoTo, 5) Then
                       xStr = xStr & "  ("
                        xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' <= [TMP_単価時間設定].[特殊日付TO]"
   	                    xStr = xStr & "   AND "
                        xStr = xStr & "     [TMP_単価時間設定].[特殊日付FROM] <= '" & Right(vGetsudoTo, 5) & "'" 
                        xStr = xStr & "  )"
                   '月度範囲が年跨ぎの場合
                    Else
                        xStr = xStr & "  ("
                        xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' >= [TMP_単価時間設定].[特殊日付TO]"
   	                    xStr = xStr & "   OR "
                        xStr = xStr & "     [TMP_単価時間設定].[特殊日付FROM] >= '" & Right(vGetsudoTo, 5) & "'" 
                        xStr = xStr & "  )"
                    End If
                'SP期間が年跨ぎの場合
                Else
                    '月度範囲が年跨ぎではない場合
                    If Right(vGetsudoFrom, 5) <= Right(vGetsudoTo, 5) Then
                        xStr = xStr & "  ("
                        xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' <= [TMP_単価時間設定].[特殊日付TO]"
   	                    xStr = xStr & "   OR "
                        xStr = xStr & "     [TMP_単価時間設定].[特殊日付FROM] <= '" & Right(vGetsudoTo, 5) & "'" 
                        xStr = xStr & "  )"
                    '月度範囲が年跨ぎの場合
                    Else
                        xStr = xStr & "  ("
                        xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' >= [TMP_単価時間設定].[特殊日付TO]"
   	                    xStr = xStr & "   AND "
                        xStr = xStr & "     [TMP_単価時間設定].[特殊日付FROM] >= '" & Right(vGetsudoTo, 5) & "'" 
                        xStr = xStr & "  )"
                    End If
                End If
            End If

        'SP期間に設定なし(削除)の場合
        Else
            'SP期間が年跨ぎではない場合
            If vSpDateFromBefore <= vSpDateToBefore Then
                '月度範囲が年跨ぎではない場合
                If Right(vGetsudoFrom, 5) <= Right(vGetsudoTo, 5) Then
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' <= '" & vSpDateToBefore & "'" 
   	                xStr = xStr & "   AND "
                    xStr = xStr & "    '" & vSpDateFromBefore & "' <= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
                '月度範囲が年跨ぎの場合
                Else
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' >= '" & vSpDateToBefore & "'" 
   	                xStr = xStr & "   OR "
                    xStr = xStr & "    '" & vSpDateFromBefore & "' >= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
                End If
            'SP期間が年跨ぎの場合
            Else
                '月度範囲が年跨ぎではない場合
                If Right(vGetsudoFrom, 5) <= Right(vGetsudoTo, 5) Then
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' <= '" & vSpDateToBefore & "'" 
   	                xStr = xStr & "   OR "
                    xStr = xStr & "    '" & vSpDateFromBefore & "' <= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
                '月度範囲が年跨ぎの場合
                Else
                    xStr = xStr & "  ("
                    xStr = xStr & "    '" & Right(vGetsudoFrom, 5) & "' >= '" & vSpDateToBefore & "'" 
   	                xStr = xStr & "   AND "
                    xStr = xStr & "    '" & vSpDateFromBefore & "' >= '" & Right(vGetsudoTo, 5) & "'" 
                    xStr = xStr & "  )"
                End If
            End If
        End If
        xStr = xStr & " )"
    End If

    'ワークに存在しない
    xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & "    SELECT *"
	xStr = xStr & "    FROM"
	xStr = xStr & "      [WM_再計算対象社員] WITH(NOLOCK)"
	xStr = xStr & "    WHERE"
	xStr = xStr & "      [WM_再計算対象社員].[SESSIONID] = '" & agstrSessionId & "'"
	xStr = xStr & "    AND"
	xStr = xStr & "      [WM_再計算対象社員].[作成日時] = '" & agstrCreateDate & "'"
	xStr = xStr & "    AND"
	xStr = xStr & "      [WM_再計算対象社員].[サーバー名] = '" & agstrServerName & "'"
	xStr = xStr & "    AND"
	xStr = xStr & "      [WM_再計算対象社員].[企業CD]  =[TMP_社員].[企業CD] "
	xStr = xStr & "    AND"
	xStr = xStr & "      [WM_再計算対象社員].[社員CD] = [TMP_社員].[社員CD] "
	xStr = xStr & "    AND"
	xStr = xStr & "      [WM_再計算対象社員].[対象月度] = '" & vGetsudo & "'"
	xStr = xStr & "    AND"
	xStr = xStr & "      [WM_再計算対象社員].[入力元区分] = " & P_CON_INPUTKBN_KINTAI
	xStr = xStr & "    AND"
	xStr = xStr & "      [WM_再計算対象社員].[再計算対象区分] = " & P_CON_SAIKEISANKBN_JINKENHI
	xStr = xStr & "  )"

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanJinkenhi_Work(sub_count_tanka_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afInsert_KintaiSaikeisanJinkenhi_Work = True
	
End Function


Function afGet_TankaJikanMByPrioritySql(ByVal vTekiyoKbnChg, ByVal vGetsudoFrom, ByVal vIsShain, ByVal vYusenRank)
'************************************************************************
'*	関数名			: Function afGet_TankaJikanMByPrioritySql
'*	機能概要		: M_単価時間設定の取得SQL作成(優先順位付)
'*	引数			: vTekiyoKbnChg：適用区分
'*	    			: vGetsudoFrom ：月度開始日
'*	    			: vIsShain     ：True：社員、False：PA
'*	    			: vYusenRank   ：優先順位
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
	
    xStr = ""
	xStr = "SELECT "
	xStr = xStr & "  [M_店舗].[企業CD]"
	xStr = xStr & ", [M_店舗].[店舗CD]"
	xStr = xStr & ", CASE WHEN [TMP_単価時間店舗].[単価時間全部] IS NOT NULL"
	xStr = xStr & "    THEN " & P_CON_YUSEN_TENPO
	xStr = xStr & "    ELSE"
	xStr = xStr & "      CASE WHEN [TMP_単価時間FC].[単価時間全部] IS NOT NULL"
	xStr = xStr & "        THEN " & P_CON_YUSEN_FC
	xStr = xStr & "        ELSE"
	xStr = xStr & "          CASE WHEN [TMP_単価時間業態].[単価時間全部] IS NOT NULL"
	xStr = xStr & "            THEN " & P_CON_YUSEN_GYOTAI
	xStr = xStr & "            ELSE"
	xStr = xStr & "              CASE WHEN [TMP_単価時間企業].[単価時間全部] IS NOT NULL"
	xStr = xStr & "                THEN " & P_CON_YUSEN_KIGYO
	xStr = xStr & "                ELSE " & P_CON_YUSEN_NONE
	xStr = xStr & "             END"
	xStr = xStr & "          END"
	xStr = xStr & "      END"
	xStr = xStr & "  END AS 区分"
	xStr = xStr & ", ISNULL([TMP_単価時間店舗].[単価時間全部],"
	xStr = xStr & "    ISNULL([TMP_単価時間FC].[単価時間全部],"
	xStr = xStr & "      ISNULL([TMP_単価時間業態].[単価時間全部],"
	xStr = xStr & "        ISNULL([TMP_単価時間企業].[単価時間全部],"
	xStr = xStr & "          '" & afGet_TankaJikanNone(vTekiyoKbnChg) & "'"
	xStr = xStr & "        )"
	xStr = xStr & "      )"
	xStr = xStr & "    )"
	xStr = xStr & "  ) AS 単価時間全部"
	xStr = xStr & ", ISNULL([TMP_単価時間店舗].[特殊日付FROM],"
	xStr = xStr & "    ISNULL([TMP_単価時間FC].[特殊日付FROM],"
	xStr = xStr & "      ISNULL([TMP_単価時間業態].[特殊日付FROM],"
	xStr = xStr & "        ISNULL([TMP_単価時間企業].[特殊日付FROM],"
	xStr = xStr & "          '99/99'"
	xStr = xStr & "        )"
	xStr = xStr & "      )"
	xStr = xStr & "    )"
	xStr = xStr & "  ) AS 特殊日付FROM"
	xStr = xStr & ", ISNULL([TMP_単価時間店舗].[特殊日付TO],"
	xStr = xStr & "    ISNULL([TMP_単価時間FC].[特殊日付TO],"
	xStr = xStr & "      ISNULL([TMP_単価時間業態].[特殊日付TO],"
	xStr = xStr & "        ISNULL([TMP_単価時間企業].[特殊日付TO],"
	xStr = xStr & "          '99/99'"
	xStr = xStr & "        )"
	xStr = xStr & "      )"
	xStr = xStr & "    )"
	xStr = xStr & "  ) AS 特殊日付TO"
	xStr = xStr & " FROM"
   	xStr = xStr & "  M_店舗"
    '企業設定
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_単価時間設定].[企業CD]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付FROM]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付TO]"
   	xStr = xStr & " , " & afGet_TankaJikanAllColumnSql & " AS 単価時間全部"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_単価時間設定] WITH(NOLOCK)"
    xStr = xStr & "    WHERE"
    xStr = xStr & "      [M_単価時間設定].[適用区分]  = " & vTekiyoKbnChg
    xStr = xStr & "    AND"
    xStr = xStr & "      [M_単価時間設定].[業態CD]  = 0 "
    xStr = xStr & "    AND"
    xStr = xStr & "      [M_単価時間設定].[店舗CD]  = 0 "
   	xStr = xStr & " ) TMP_単価時間企業"
   	xStr = xStr & " ON "
    xStr = xStr & "  [M_店舗].[企業CD] = [TMP_単価時間企業].[企業CD]"
    'FC設定
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_単価時間設定].[企業CD]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付FROM]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付TO]"
   	xStr = xStr & " , " & afGet_TankaJikanAllColumnSql & " AS 単価時間全部"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_単価時間設定] WITH(NOLOCK)"
    xStr = xStr & "    WHERE"
    xStr = xStr & "      [M_単価時間設定].[適用区分]  = " & vTekiyoKbnChg
    xStr = xStr & "    AND"
    xStr = xStr & "      [M_単価時間設定].[業態CD]  = 0 "
    xStr = xStr & "    AND"
    xStr = xStr & "      [M_単価時間設定].[店舗CD]  = 0 "
   	xStr = xStr & " ) TMP_単価時間FC"
   	xStr = xStr & " ON "
    xStr = xStr & "  [M_店舗].[FCｵｰﾅｰ企業CD] = [TMP_単価時間FC].[企業CD]"
    '業態設定
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_単価時間設定].[企業CD]"
   	xStr = xStr & " ,  [M_単価時間設定].[業態CD]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付FROM]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付TO]"
   	xStr = xStr & " , " & afGet_TankaJikanAllColumnSql & " AS 単価時間全部"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_単価時間設定] WITH(NOLOCK)"
    xStr = xStr & "    WHERE"
    xStr = xStr & "      [M_単価時間設定].[適用区分]  = " & vTekiyoKbnChg
    xStr = xStr & "    AND"
    xStr = xStr & "      [M_単価時間設定].[店舗CD]  = 0 "
   	xStr = xStr & " ) TMP_単価時間業態"
   	xStr = xStr & " ON "
    xStr = xStr & "  [M_店舗].[企業CD] = [TMP_単価時間業態].[企業CD]"
   	xStr = xStr & " AND "
    xStr = xStr & "  [M_店舗].[業態CD] = [TMP_単価時間業態].[業態CD]"
    If vYusenRank = P_CON_YUSEN_RANK_2 Then
        If apstrGyotaiCd <> 0 Then
           	xStr = xStr & " AND 1 <> 1"
        End If 
    End If
    '店舗設定
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_単価時間設定].[企業CD]"
   	xStr = xStr & " ,  [M_単価時間設定].[店舗CD]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付FROM]"
   	xStr = xStr & " ,  [M_単価時間設定].[特殊日付TO]"
   	xStr = xStr & " , " & afGet_TankaJikanAllColumnSql & " AS 単価時間全部"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_単価時間設定] WITH(NOLOCK)"
    xStr = xStr & "    WHERE"
    xStr = xStr & "      [M_単価時間設定].[適用区分]  = " & vTekiyoKbnChg
    xStr = xStr & "    AND"
    xStr = xStr & "      [M_単価時間設定].[業態CD]  = 0 "
   	xStr = xStr & " ) TMP_単価時間店舗"
   	xStr = xStr & " ON "
    xStr = xStr & "  [M_店舗].[企業CD] = [TMP_単価時間店舗].[企業CD]"
   	xStr = xStr & " AND "
    xStr = xStr & "  [M_店舗].[店舗CD] = [TMP_単価時間店舗].[店舗CD]"
    If vYusenRank = P_CON_YUSEN_RANK_2 Then
        If apstrTenpoCd <> 0 Then
           	xStr = xStr & " AND 1 <> 1"
        End If 
    End If
	xStr = xStr & " WHERE"
   	xStr = xStr & "    [M_店舗].[企業CD] = " & agstrKigyoCd

   	xStr = xStr & " GROUP BY "
   	xStr = xStr & "   [M_店舗].[企業CD], [M_店舗].[店舗CD]"
   	xStr = xStr & " , [TMP_単価時間店舗].[単価時間全部], [TMP_単価時間FC].[単価時間全部], [TMP_単価時間業態].[単価時間全部], [TMP_単価時間企業].[単価時間全部]"
   	xStr = xStr & " , [TMP_単価時間店舗].[特殊日付FROM], [TMP_単価時間FC].[特殊日付FROM], [TMP_単価時間業態].[特殊日付FROM], [TMP_単価時間企業].[特殊日付FROM]"
   	xStr = xStr & " , [TMP_単価時間店舗].[特殊日付TO], [TMP_単価時間FC].[特殊日付TO], [TMP_単価時間業態].[特殊日付TO], [TMP_単価時間企業].[特殊日付TO]"

	afGet_TankaJikanMByPrioritySql = xStr
	
End Function

Function afInsert_KintaiSaikeisanJinkenhi()
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanJinkenhi
'*	機能概要		: B_勤怠再計算対象の登録(人件費)
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xRecCnt
Dim xResultCode
	
	afInsert_KintaiSaikeisanJinkenhi = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_KintaiSaikeisanJinkenhi = True
		Exit Function
	End If
	
    xStr = "INSERT INTO [B_勤怠再計算対象]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[対象月度]"
	xStr = xStr & ",[入力元区分]"
	xStr = xStr & ",[再計算対象区分])"
	xStr = xStr & " SELECT"
	xStr = xStr & "  [WM_再計算対象社員].[企業CD]"
	xStr = xStr & ", [WM_再計算対象社員].[社員CD]"
	xStr = xStr & ", [WM_再計算対象社員].[対象月度]"
	xStr = xStr & ", [WM_再計算対象社員].[入力元区分]"
	xStr = xStr & ", [WM_再計算対象社員].[再計算対象区分]"
	xStr = xStr & " FROM"
	xStr = xStr & "  [WM_再計算対象社員] WITH(NOLOCK)"
	xStr = xStr & " WHERE"
	xStr = xStr & "  [WM_再計算対象社員].[SESSIONID] = '" & agstrSessionId & "'"
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[作成日時] = '" & agstrCreateDate & "'"
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[サーバー名] = '" & agstrServerName & "'"
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[入力元区分] = " & P_CON_INPUTKBN_KINTAI
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[再計算対象区分] = " & P_CON_SAIKEISANKBN_JINKENHI
	xStr = xStr & " AND"
	xStr = xStr & "  EXISTS ("
	xStr = xStr & "    SELECT *"
	xStr = xStr & "    FROM"
	xStr = xStr & "      [B_勤怠F] WITH(NOLOCK)"
	xStr = xStr & "    WHERE"
	xStr = xStr & "      [B_勤怠F].[企業CD]  =[WM_再計算対象社員].[企業CD] "
	xStr = xStr & "    AND"
	xStr = xStr & "      [B_勤怠F].[社員CD] = [WM_再計算対象社員].[社員CD] "
	xStr = xStr & "    AND"
	xStr = xStr & "      [B_勤怠F].[年月日] BETWEEN [WM_再計算対象社員].[対象月度開始日] AND [WM_再計算対象社員].[対象月度終了日]"
	xStr = xStr & "    AND"
	xStr = xStr & "      [B_勤怠F].[実労働時間] > 0"
	xStr = xStr & "  )"

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanJinkenhi(config_timezone.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xRecCnt > 0 Then
            agblnSaikeisanFlg = True
        End If
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afInsert_KintaiSaikeisanJinkenhi = True
	
End Function

Function afGet_TankaJikanAllColumnSql()
'************************************************************************
'*	関数名			: Function afGet_TankaJikanAllColumnSql
'*	機能概要		: M_単価時間設定項目(連結)取得SQL
'*	引数			: なし
'*	戻り値			: SQL(SELECT)
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = ""
   	xStr = xStr & "   CASE WHEN [M_単価時間設定].[単価1UP設定区分] = 1 AND [M_単価時間設定].[単価1UP設定] <> 0 THEN RIGHT('000000' + CONVERT(VARCHAR, [M_単価時間設定].[単価1UP設定]),6) ELSE RIGHT('000000' + CONVERT(VARCHAR, CONVERT(NUMERIC, [M_単価時間設定].[単価1UP設定])) ,6) END"
   	xStr = xStr & " + CONVERT(VARCHAR, [M_単価時間設定].[単価1UP設定区分])"
   	xStr = xStr & " + CASE WHEN [M_単価時間設定].[単価2UP設定区分] = 1 AND [M_単価時間設定].[単価2UP設定] <> 0 THEN RIGHT('000000' + CONVERT(VARCHAR, [M_単価時間設定].[単価2UP設定]),6) ELSE RIGHT('000000' + CONVERT(VARCHAR, CONVERT(NUMERIC, [M_単価時間設定].[単価2UP設定])) ,6) END"
   	xStr = xStr & " + CONVERT(VARCHAR, [M_単価時間設定].[単価2UP設定区分])"
   	xStr = xStr & " + CASE WHEN [M_単価時間設定].[単価3UP設定区分] = 1 AND [M_単価時間設定].[単価3UP設定] <> 0 THEN RIGHT('000000' + CONVERT(VARCHAR, [M_単価時間設定].[単価3UP設定]),6) ELSE RIGHT('000000' + CONVERT(VARCHAR, CONVERT(NUMERIC, [M_単価時間設定].[単価3UP設定])) ,6) END"
   	xStr = xStr & " + CONVERT(VARCHAR, [M_単価時間設定].[単価3UP設定区分])"
   	xStr = xStr & " + CASE WHEN [M_単価時間設定].[単価4UP設定区分] = 1 AND [M_単価時間設定].[単価4UP設定] <> 0 THEN RIGHT('000000' + CONVERT(VARCHAR, [M_単価時間設定].[単価4UP設定]),6) ELSE RIGHT('000000' + CONVERT(VARCHAR, CONVERT(NUMERIC, [M_単価時間設定].[単価4UP設定])) ,6) END"
   	xStr = xStr & " + CONVERT(VARCHAR, [M_単価時間設定].[単価4UP設定区分])"
   	xStr = xStr & " + CASE WHEN [M_単価時間設定].[単価1UP設定区分] = 1 AND [M_単価時間設定].[残業UP設定] <> 0 THEN RIGHT('000000' + CONVERT(VARCHAR, [M_単価時間設定].[残業UP設定]),6) ELSE RIGHT('000000' + CONVERT(VARCHAR, CONVERT(NUMERIC, [M_単価時間設定].[残業UP設定])) ,6) END"
   	xStr = xStr & " + CONVERT(VARCHAR, [M_単価時間設定].[残業UP設定区分])"
   	xStr = xStr & " + CASE WHEN [M_単価時間設定].[基本単価UP設定区分] = 1 AND [M_単価時間設定].[基本単価UP設定] <> 0 THEN RIGHT('000000' + CONVERT(VARCHAR, [M_単価時間設定].[基本単価UP設定]),6) ELSE RIGHT('000000' + CONVERT(VARCHAR, CONVERT(NUMERIC, [M_単価時間設定].[基本単価UP設定])) ,6) END"
   	xStr = xStr & " + CONVERT(VARCHAR, [M_単価時間設定].[基本単価UP設定区分])"
   	xStr = xStr & " + CASE WHEN ISNULL([M_単価時間設定].[特殊日付FROM], '') <> '' THEN [M_単価時間設定].[特殊日付FROM] ELSE '99/99' END"
   	xStr = xStr & " + CASE WHEN ISNULL([M_単価時間設定].[特殊日付TO],   '') <> '' THEN [M_単価時間設定].[特殊日付TO]   ELSE '99/99' END"

    afGet_TankaJikanAllColumnSql = xStr
End Function

Function afGet_TankaJikanNone(ByVal vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGet_TankaJikanNone
'*	機能概要		: 単価時間設定なし文字列取得
'*	引数			: vTekiyoKbn      ：適用区分
'*	戻り値			: 単価時間設定なし文字列
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************

    If vTekiyoKbn = P_CON_TEKIYO_KBN_BASE Then
        '単価時間設定なし文字列   [単価1UP     ] + [単価2UP     ] + [単価3UP     ] + [単価4UP     ] + [残業UP      ] + [基本単価UP  ] + [特殊日付       ]
        afGet_TankaJikanNone    = "000000" & "1" & "000000" & "1" & "000000" & "1" & "000000" & "1" & "000000" & "1" & "000000" & "0" & "99/99" & "99/99"
    Else
        '単価時間設定なし文字列   [単価1UP     ] + [単価2UP     ] + [単価3UP     ] + [単価4UP     ] + [残業UP      ] + [基本単価UP  ] + [特殊日付       ]
        afGet_TankaJikanNone    = "000000" & "1" & "000000" & "1" & "000000" & "1" & "000000" & "1" & "000000" & "1" & "000000" & "1" & "99/99" & "99/99"
    End If
End Function

'******
'*----- Request変数から、SQL用に値を取得する関数群
'******

Function afRequestTankaTime(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afRequestTankaTime
'*	版数			: 001
'*	機能概要		: Request変数から単価1～4開始時間の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：単価1～4開始時間の別(IN)
'*	戻り値			: 単価1～4開始時間
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xHour
Dim xMinute
	
	xHour = CStr(Request("selTankaTime_Hour_" & vTekiyoKbn & "-" & vRow))
	xMinute = CStr(Request("selTankaTime_Minute_" & vTekiyoKbn & "-" & vRow))
	
	If xHour = "NOSELECT" Or xMinute = "NOSELECT" Then
		afRequestTankaTime = "''"
	Else
		afRequestTankaTime = "'" & xHour & ":" & xMinute & "'"
	End If
End Function

Function afRequestTankaUpNum(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afRequestTankaUpNum
'*	版数			: 001
'*	機能概要		: Request変数から単価1～4UP設定の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：単価1～4UP設定の別(IN)
'*	戻り値			: 単価1～4UP設定
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
	If afRequestTankaUpKbn(vTekiyoKbn, vRow) = 1 Then
		'率の場合Up率を100で割る
		afRequestTankaUpNum = CCur(cfNullToZero(Request("txtTankaUpNum_" & vTekiyoKbn & "-" & vRow))) / 100
	Else
		afRequestTankaUpNum = CCur(cfNullToZero(Request("txtTankaUpNum_" & vTekiyoKbn & "-" & vRow)))
	End If
End Function

Function afRequestTankaUpKbn(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afRequestTankaUpKbn
'*	版数			: 001
'*	機能概要		: Request変数から単価1～4UP設定区分の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：単価1～4UP設定区分の別(IN)
'*	戻り値			: 単価1～4UP設定区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
	afRequestTankaUpKbn = CLng(cfNullToZero(Request("selTankaUpKbn_" & vTekiyoKbn & "-" & vRow)))
End Function

Function afRequestTankaNight(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afRequestTankaNight
'*	版数			: 001
'*	機能概要		: Request変数から深夜区分1～4の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：深夜区分1～4の別(IN)
'*	戻り値			: 深夜区分1～4
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
	afRequestTankaNight = CLng(cfNullToZero(Request("selTankaNight_" & vTekiyoKbn & "-" & vRow)))
End Function

Function afRequestOverUpNum(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afRequestOverUpNum
'*	版数			: 001
'*	機能概要		: Request変数から残業UP設定の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 残業UP設定
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
	If afRequestOverUpKbn(vTekiyoKbn) = 1 Then
		'率の場合Up率を100で割る
		afRequestOverUpNum = CCur(cfNullToZero(Request("txtTankaOverUpNum_" & vTekiyoKbn))) / 100
	Else
		afRequestOverUpNum = CCur(cfNullToZero(Request("txtTankaOverUpNum_" & vTekiyoKbn)))
	End If
End Function

Function afRequestOverUpKbn(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afRequestOverUpKbn
'*	版数			: 001
'*	機能概要		: Request変数から残業UP設定区分の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 残業UP設定区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
	afRequestOverUpKbn = CLng(cfNullToZero(Request("selTankaOverUpKbn_" & vTekiyoKbn)))
End Function

Function afRequestBaseUpNum(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afRequestBaseUpNum
'*	版数			: 001
'*	機能概要		: Request変数から基本単価UP設定の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 基本単価UP設定
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
	If afRequestBaseUpKbn(vTekiyoKbn) = 1 Then
		'率の場合Up率を100で割る
		afRequestBaseUpNum = CCur(cfNullToZero(Request("txtTankaBaseUpNum_" & vTekiyoKbn))) / 100
	Else
		afRequestBaseUpNum = CCur(cfNullToZero(Request("txtTankaBaseUpNum_" & vTekiyoKbn)))
	End If
End Function

Function afRequestBaseUpKbn(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afRequestBaseUpKbn
'*	版数			: 001
'*	機能概要		: Request変数から基本単価UP設定区分の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 基本単価UP設定区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
	afRequestBaseUpKbn = CLng(cfNullToZero(Request("selTankaBaseUpKbn_" & vTekiyoKbn)))
End Function

Function afRequestSpecialUpKbn(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afRequestSpecialUpKbn
'*	版数			: 001
'*	機能概要		: Request変数から特定単価UP区分の取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 特定単価UP区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
	afRequestSpecialUpKbn = CLng(cfNullToZero(Request("chkTankaSpecialUpKbn_" & vTekiyoKbn)))
End Function

Function afRequestDateFrom(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afRequestDateFrom
'*	版数			: 001
'*	機能概要		: Request変数から特殊日付FROMの取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 特殊日付FROM
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xMonth
Dim xDay
	
	xMonth = CStr(Request("selDateFrom_Month_" & vTekiyoKbn))
	xDay = CStr(Request("selDateFrom_Day_" & vTekiyoKbn))
	
	If xMonth = "" Or xMonth = "NOSELECT" Or xDay = "" Or xDay = "NOSELECT" Then
		afRequestDateFrom = "''"
	Else
		afRequestDateFrom = "'" & xMonth & "/" & xDay & "'"
	End If
End Function

Function afRequestDateTo(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afRequestDateTo
'*	版数			: 001
'*	機能概要		: Request変数から特殊日付TOの取得(SQL用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 特殊日付TO
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xMonth
Dim xDay
	
	xMonth = CStr(Request("selDateTo_Month_" & vTekiyoKbn))
	xDay = CStr(Request("selDateTo_Day_" & vTekiyoKbn))
	
	If xMonth = "" Or xMonth = "NOSELECT" Or xDay = "" Or xDay = "NOSELECT" Then
		afRequestDateTo = "''"
	Else
		afRequestDateTo = "'" & xMonth & "/" & xDay & "'"
	End If
End Function

'******
'*----- apTankaTimeTbl変数から、HTML用に値を取得する関数群
'******

Function afGetTankaTime(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afGetTankaTime
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから単価1～4開始時間の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：単価1～4開始時間の別(IN)
'*	戻り値			: 単価1～4開始時間
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xColList
Dim xValue
	
	afGetTankaTime = ""
	
	xColList = Array( P_CON_TANKA_TIME_COL_TIME_1 _
					, P_CON_TANKA_TIME_COL_TIME_2 _
					, P_CON_TANKA_TIME_COL_TIME_3 _
					, P_CON_TANKA_TIME_COL_TIME_4 )
	xValue = afGetValueFromTbl(xColList(vRow - 1), vTekiyoKbn)
	If IsNull(xValue) Or xValue = "" Then
		Exit Function
	End If
	
	afGetTankaTime = CStr(xValue)
End Function

Function afGetTankaUpNum(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afGetTankaUpNum
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから単価1～4UP設定の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：単価1～4UP設定の別(IN)
'*	戻り値			: 単価1～4UP設定
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xColList
Dim xValue
	
	afGetTankaUpNum = 0
	
	xColList = Array( P_CON_TANKA_TIME_COL_UPNUM_1 _
					, P_CON_TANKA_TIME_COL_UPNUM_2 _
					, P_CON_TANKA_TIME_COL_UPNUM_3 _
					, P_CON_TANKA_TIME_COL_UPNUM_4 )
	xValue = afGetValueFromTbl(xColList(vRow - 1), vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	If afGetTankaUpKbn(vTekiyoKbn, vRow) = 1 Then
		'率の場合Up率を100倍する
		afGetTankaUpNum = CCur(xValue) * 100
	Else
		afGetTankaUpNum = CCur(xValue)
	End If
End Function

Function afGetTankaUpKbn(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afGetTankaUpKbn
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから単価1～4UP設定区分の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：単価1～4UP設定区分の別(IN)
'*	戻り値			: 単価1～4UP設定区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xColList
Dim xValue
	
	afGetTankaUpKbn = 1
	
	xColList = Array( P_CON_TANKA_TIME_COL_UPKBN_1 _
					, P_CON_TANKA_TIME_COL_UPKBN_2 _
					, P_CON_TANKA_TIME_COL_UPKBN_3 _
					, P_CON_TANKA_TIME_COL_UPKBN_4 )
	xValue = afGetValueFromTbl(xColList(vRow - 1), vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	
	afGetTankaUpKbn = CLng(xValue)
End Function

Function afGetTankaNight(vTekiyoKbn, vRow)
'************************************************************************
'*	関数名			: Function afGetTankaNight
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから深夜区分1～4の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*					: vRow：深夜区分1～4の別(IN)
'*	戻り値			: 深夜区分1～4
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xColList
Dim xValue
	
	afGetTankaNight = 0
	
	xColList = Array( P_CON_TANKA_TIME_COL_NIGHT_1 _
					, P_CON_TANKA_TIME_COL_NIGHT_2 _
					, P_CON_TANKA_TIME_COL_NIGHT_3 _
					, P_CON_TANKA_TIME_COL_NIGHT_4 )
	xValue = afGetValueFromTbl(xColList(vRow - 1), vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	
	afGetTankaNight = CLng(xValue)
End Function

Function afGetOverUpNum(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetOverUpNum
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから残業UP設定の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 残業UP設定
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xValue
	
	afGetOverUpNum = 0
	
	xValue = afGetValueFromTbl(P_CON_TANKA_TIME_COL_OVER_UPNUM, vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	If afGetOverUpKbn(vTekiyoKbn) = 1 Then
		'率の場合Up率を100倍する
		afGetOverUpNum = CCur(xValue) * 100
	Else
		afGetOverUpNum = CCur(xValue)
	End If
End Function

Function afGetOverUpKbn(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetOverUpKbn
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから残業UP設定区分の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 残業UP設定区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xValue
	
	afGetOverUpKbn = 1
	
	xValue = afGetValueFromTbl(P_CON_TANKA_TIME_COL_OVER_UPKBN, vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	
	afGetOverUpKbn = CLng(xValue)
End Function

Function afGetBaseUpNum(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetBaseUpNum
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから基本単価UP設定の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 基本単価UP設定
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xValue
	
	afGetBaseUpNum = 0
	
	xValue = afGetValueFromTbl(P_CON_TANKA_TIME_COL_BASE_UPNUM, vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	If afGetBaseUpKbn(vTekiyoKbn) = 1 Then
		'率の場合Up率を100倍する
		afGetBaseUpNum = CCur(xValue) * 100
	Else
		afGetBaseUpNum = CCur(xValue)
	End If
End Function

Function afGetBaseUpKbn(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetBaseUpKbn
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから基本単価UP設定区分の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 基本単価UP設定区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xValue
	
	afGetBaseUpKbn = 1
	
	xValue = afGetValueFromTbl(P_CON_TANKA_TIME_COL_BASE_UPKBN, vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	
	afGetBaseUpKbn = CLng(xValue)
End Function

Function afGetSpecialUpKbn(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetSpecialUpKbn
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから特定単価UP区分の取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 特定単価UP区分
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xValue
	
	afGetSpecialUpKbn = 0
	
	xValue = afGetValueFromTbl(P_CON_TANKA_TIME_COL_SP_UPKBN, vTekiyoKbn)
	If IsNull(xValue) Then
		Exit Function
	End If
	
	afGetSpecialUpKbn = CLng(xValue)
End Function

Function afGetDateFrom(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetDateFrom
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから特殊日付FROMの取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 特殊日付FROM
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xValue
	
	afGetDateFrom = ""
	
	xValue = afGetValueFromTbl(P_CON_TANKA_TIME_COL_DATE_FROM, vTekiyoKbn)
	If IsNull(xValue) Or xValue = "" Then
		Exit Function
	End If
	
	afGetDateFrom = CStr(xValue)
End Function

Function afGetDateTo(vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetDateTo
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから特殊日付TOの取得(HTML用)
'*	引数			: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 特殊日付TO
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xValue
	
	afGetDateTo = ""
	
	xValue = afGetValueFromTbl(P_CON_TANKA_TIME_COL_DATE_TO, vTekiyoKbn)
	If IsNull(xValue) Or xValue = "" Then
		Exit Function
	End If
	
	afGetDateTo = CStr(xValue)
End Function

Function afGetValueFromTbl(vCol, vTekiyoKbn)
'************************************************************************
'*	関数名			: Function afGetValueFromTbl
'*	版数			: 001
'*	機能概要		: apTankaTimeTblから指定内容に対応する値を取得する
'*	引数			: vCol：列INDEX(IN)
'*					: vTekiyoKbn：適用区分(IN)
'*	戻り値			: 指定内容に対応する値またはNull
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xIdx
	
	afGetValueFromTbl = Null
	
	If apTankaTimeCnt = 0 Then
		Exit Function
	End If
	
	For xIdx = LBound(apTankaTimeTbl, 2) To UBound(apTankaTimeTbl, 2)
		If CLng(apTankaTimeTbl(P_CON_TANKA_TIME_COL_TEKIYO_KBN, xIdx)) = vTekiyoKbn Then
			afGetValueFromTbl = apTankaTimeTbl(vCol, xIdx)
			Exit Function
		End If
	Next
	
End Function

%>

