<!-- 0common_vbscript -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: 0common_vbscript.asp
'*	版数			: 001
'*	機能概要		: VBScriptのプロジェクト内共通処理
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　		: Rev 11.12.14 新勤怠管理対応 by 高木
'*	　　　　		: Rev 14.10.17 勤怠ｼﾌﾄ3次対応 by 藤本
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
'グローバル変数
Dim agstrTitle					'タイトル文字列
Dim agstrUserId					'ﾕｰｻﾞID
Dim agstrKigyoCd				'企業CD
Dim agstrTenpoCd				'店舗CD

Dim apintFcKbn					'--- FC区分(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apintTenpoKbn				'--- 店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenbi				'--- 閉店の基点日


Dim agblnImgTimeZoneVisible			'時間帯設定ボタン表示可否
Dim agblnImgWorkKbnVisible			'勤務区分設定ボタン表示可否
Dim apblnImgInputCtrlKbnVisible		'勤怠入力制御ボタン表示可否
Dim apblnImgTimeInputCtrlKbnVisible	'ﾀｲﾑﾚｺｰﾀﾞｰ入力制御ボタン表示可否
Dim apblnImgWorkShiftTime			'勤怠シフト時間帯設定ボタン表示可否
Dim agblnImgDeleteVisible			'削除ボタン表示可否
Dim agblnImgUpdateVisible			'更新ボタン表示可否

Dim agstrMessage			'エラーメッセージ
Dim agstrDetail				'エラー詳細情報（デバッグモード用）

Dim agblnDegugMode			'デバッグモード
Dim agblnDummyMode			'ダミーデータモード

Dim agstrSessionId
Dim agstrCreateDate
Dim agstrServerName

agstrSessionId	 = Session.SessionID    'セッションID
agstrCreateDate	 = cfSetDatetime()      '作成日時
agstrServerName	 = cfGetServerName()    'サーバ名

Dim agblnSaikeisanFlg                   '再計算実行フラグ

agblnSaikeisanFlg = False

'グローバル定数
' タイトル
Const P_CON_LOG_NAME					= "tmf590"
Const P_CON_TITLE						= "勤怠基本マスタ"
Const P_CON_TITLE_CONFIG_TIMEZONE		= "勤怠基本マスタ(単価時間帯設定)"
Const P_CON_TITLE_CONFIG_WORK_KBN		= "勤怠基本マスタ(勤務区分設定)"
Const P_CON_TITLE_CONFIG_INPUT_CTRL		= "勤怠基本マスタ(勤怠入力制御)"
Const P_CON_TITLE_CONFIG_TIMEINPUT_CTRL	= "勤怠基本マスタ(ﾀｲﾑﾚｺｰﾀﾞｰ入力制御)"
Const P_CON_TITLE_CONFIG_WORK_SHIFT_CTRL	= "勤怠基本マスタ(勤怠・シフト時間帯設定)"
Const P_CON_IMG_TANKA					= "../tmf590/images/tanka.gif"
Const P_CON_IMG_CLEAR					= "../tmf590/images/clear.gif"
Const P_CON_IMG_COPY					= "../tmf590/images/copy.gif"
Const P_CON_IMG_INITIALSETTING			= "../tmf590/images/initialsetting.gif"
Const P_CON_IMG_PASSWORD_DEL			= "../tmf590/images/DelPassword.gif"
Const P_CON_IMG_CMD_SHIFT_TIME_ZONE		= "../tmf590/images/cmd_work_shift_time.gif"
Const P_CON_IMG_TENPO_SHIBORIKOMI		= "../tmf590/images/TenpoShiborikomi.gif"

' CSS＆JavaScript
Const P_CON_CSS_TMF590						= "../tmf590/tmf590.css?201407150002"
Const P_CON_JS_ECL							= "../../common/javascript/ecl.js?201105271429"
Const P_CON_JS_TMF590_SEARCH_TENPO			= "../tmf590/search_tenpo/search_tenpo.js?201105271429"
Const P_CON_JS_TMF590_CONFIG_BASE			= "../tmf590/config_base.js?20150716a"
Const P_CON_JS_TMF590_CONFIG_TIMEZONE		= "../tmf590/config_timezone.js?20150717a"
Const P_CON_JS_TMF590_CONFIG_WORK_KBN		= "../tmf590/config_work_kbn.js?20150716a"
Const P_CON_JS_TMF590_CONFIG_SHIFT_TIME		= "../tmf590/config_work_shift_time.js?20150717a"

CONST P_CON_PHASE_UPDATE	= 1 '--- 更新処理
CONST P_CON_PHASE_DELETE	= 2 '--- 削除処理

CONST P_CON_INPUTKBN_KINTAI	        = 1     '--- 入力元区分(勤怠基本マスタ)
CONST P_CON_SAIKEISANKBN_JINKENHI	= 1     '--- 再計算対象区分(人件費)
CONST P_CON_SAIKEISANKBN_KOTSUHI	= 10    '--- 再計算対象区分(交通費)
CONST P_CON_KYUYOKBN_GEKKYU	        = 0     '--- 給与区分(月給)
CONST P_CON_KYUYOKBN_NIKKYU	        = 1     '--- 給与区分(日給)
CONST P_CON_KYUYOKBN_JIKYU	        = 2     '--- 給与区分(時給)
CONST P_CON_SHAINKBN_SHAIN	        = 0     '--- 社員区分(社員)
CONST P_CON_KOTSUHIKBN_TSUKI        = 0     '--- 交通費区分(月単位)
CONST P_CON_KOTSUHIKBN_HI           = 1     '--- 交通費区分(日単位)
CONST P_CON_KOTSUHIKBN_HIARI        = 2     '--- 交通費区分(日単位(上限有))
CONST P_CON_FC_SETTEI_ARI           = 1     '--- FC店舗設定(設定有)

CONST P_CON_MESSAGE_SAIKEISAN       = "<br/><br/>人件費項目(交通費区分含む)、単価項目が変更されています。<br/><br/>変更前に人件費に関わるメニューにて更新処理を行っている場合など、<br/>計算結果が異なってくる場合がありますので、<br/>必要に応じて「違算人件費チェック／再計算」で再計算処理を行ってください。"

CONST P_CON_URL_SAIKEISAN           = "../../tb/tbf320/default.asp"

'初期値設定
	agblnImgTimeZoneVisible = False
	agblnImgWorkKbnVisible = False
	apblnImgInputCtrlKbnVisible = False
	apblnImgTimeInputCtrlKbnVisible = False
	apblnImgWorkShiftTime = False
	agblnImgDeleteVisible = False
	agblnImgUpdateVisible = False
	agstrTitle = P_CON_TITLE

'デバッグモード/ダミーデータモード設定
	agblnDegugMode = False
	agblnDummyMode = False

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	版数			: 001
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
	If agblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", P_CON_LOG_NAME)
	End If
End Sub

Sub asGotoErrorPage()
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	版数			: 001
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
	Call asMake_Html_Message(agstrMessage, agstrDetail)
End Sub

Sub asMake_Html_Message(xstrMessage, xstrDetail)
'************************************************************************
'*	関数名			: Sub asMake_Html_Message
'*	版数			: 001
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: xstrMessage：表示するメッセージ
'*					: xstrDetail：デバッグモード用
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
<script Language="JavaScript">
<!--
	history.forward();
	
function asjOnLoad() {
	// コマンドボタン表示制御
	$("#imgTimeZone").toggle(<% = cfBoolToJs(agblnImgTimeZoneVisible) %>);
	$("#imgWorkKbn").toggle(<% = cfBoolToJs(agblnImgWorkKbnVisible) %>);
	$("#imgInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgInputCtrlKbnVisible) %>);
	$("#imgTimeInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgTimeInputCtrlKbnVisible) %>);
	$("#imgWorkShiftTime").toggle(<% = cfBoolToJs(apblnImgWorkShiftTime) %>);
	$("#imgDelete").toggle(<% = cfBoolToJs(agblnImgDeleteVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(agblnImgUpdateVisible) %>);
	
	return true;
}
//-->
</script>
</head>
<body onload="asjOnLoad();">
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
	<%	Call asMake_Html_Message_Block(xstrMessage, xstrDetail) %>
</div>
</body>
</body>
</html>
<%
End Sub

Sub asMake_Html_Message_Block(xstrMessage, xstrDetail)
'************************************************************************
'*	関数名			: Sub asMake_Html_Message_Block
'*	版数			: 001
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: xstrMessage：表示するメッセージ
'*					: xstrDetail：デバッグモード用
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
	agstrMessage = xstrMessage
	agstrDetail = xstrDetail
%>
	<%'メッセージ用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="message.asp"-->
<%
End Sub

Sub asMakeShimebiList(vintDefault)
'************************************************************************
'*	関数名			: Sub asMakeShimebiList
'*	版数			: 001
'*	機能概要		: 締日指定のリスト作成処理。1～27＆99の<option>を出力する。
'*	引数			: vstrDefault：デフォルト選択値
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
Dim xIdx
Dim xText
	For xIdx = 1 To 27
		Response.Write "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">" & xIdx & "</option>" & vbCrLf
	Next
	Response.Write "<option value=""99"" " & cfCompareToSelected(99, vintDefault) & ">月末</option>" & vbCrLf
End Sub

Function afSessionCheck_t()
'************************************************************************
'*  関数名		: Function afSessionCheck_t()
'*  機能概要	: 新システム向けセッションチェック
'*  引数		: 無し
'*  戻り値		: True:チェックOK、False:チェックNG
'*  備考		: search_tenpoフォルダのファイルからエラーページを呼べないため
'*  　　		: 共通関数部分をここに移動
'*  更新履歴	: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*  			: Rev 12.1.16 デバイス判定処理修正 by 吉村
'************************************************************************
	
	afSessionCheck_t = False
	
	'セッションが切れているかチェック
	If (Trim(CStr(Session("ComType"))) <> "") _
			And (Trim(CStr(Session("ComCD"))) <> "") _
			And (Trim(CStr(Session("BrcCD"))) <> "") _
			And (Trim(CStr(Session("LogonID"))) <> "") Then
		afSessionCheck_t = True
	End If
	
	'セッションが切れていた場合、無操作による切断かチェック
	If (afSessionCheck_t = False) And (Trim(CStr(Request("hidSessionCheck_SystemDate"))) <> "") Then
		Dim xPrevSysDate
		xPrevSysDate = CDate(Trim(CStr(Request("hidSessionCheck_SystemDate"))))
		If DateDiff("n", xPrevSysDate, Now()) < 30 Then
			'無操作時間が30分未満の場合、リクエスト値からセッション値を復帰
			Session("ComType")    = Trim(CStr(Request("hidSessionCheck_ComType")))
			Session("ComCD")      = Trim(CStr(Request("hidSessionCheck_ComCD")))
			Session("ComName")    = Trim(CStr(Request("hidSessionCheck_ComName")))
			Session("BrcCD")      = Trim(CStr(Request("hidSessionCheck_BrcCD")))
			Session("BrcName")    = Trim(CStr(Request("hidSessionCheck_BrcName")))
			Session("LogonID")    = Trim(CStr(Request("hidSessionCheck_LogonID")))
			Session("wk_ComType") = Trim(CStr(Request("hidSessionCheck_wkComType")))
			Session("wk_ComCD")   = Trim(CStr(Request("hidSessionCheck_wkComCD")))
			Session("wk_ComName") = Trim(CStr(Request("hidSessionCheck_wkComName")))
			Session("wk_BrcCD")   = Trim(CStr(Request("hidSessionCheck_wkBrcCD")))
			Session("wk_BrcName") = Trim(CStr(Request("hidSessionCheck_wkBrcName")))
			'セッション復帰
			afSessionCheck_t = True
		End If
	End If
	
	'セッション切れの場合エラーページ表示
	If (afSessionCheck_t = False) Then
		Response.Redirect ("../../../../food/common/errorselect.asp?errorCd=0")
		Exit Function
	End If
	
	'デバイス対応チェック
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		'iPhone or iPadの場合
		If agstrMultiDeviceFlag <> "1" Then
			Response.Redirect ("../../../../food/common/errorselect.asp?errorCd=4")
			afSessionCheck_t = false
		End If
	End If
	
End Function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　		: Function afGetHiduke() 
'*  機能概要　		: 決算日取得
'*  引数　　　		: 無し
'*  戻り値　　		: 無し
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xSql		'SQL文字列
Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xKessanD	'決算日
Dim xKessanM	'決算月
Dim xNendoFlg	'年度ﾌﾗｸﾞ
Dim xGetudoFlg  '月度ﾌﾗｸﾞ
Dim xNendo		'年度
Dim xDefMonth	'月度
Dim xTo
Dim xstrSysDate
Dim xResultCode
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & agstrKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetHiduke(0common_vbscript.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		agstrMessage = MSG_ERR001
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
		
	'決算日を求める
	xKessanD = right("00" & xData(1,0),2)	'決算日
	xKessanM = right("00" & xData(0,0),2)	'決算月
	xNendoFlg = CLng(xData(2,0))			'年度ﾌﾗｸﾞ
	xGetudoFlg = CLng(xData(3,0))			'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(xstrSysDate, xKessanD, xGetudoFlg, xDefMonth)
	'年度を検索
	Call csGetGetudoDate(xDefMonth,xKessanD,xGetudoFlg,apstrKitenbi,xTo)
	'年度を検索
	xNendo = cfGetTaisyoNendo(xDefMonth,xKessanM,xKessanD,xNendoFlg,xGetudoFlg)
	
	afGetHiduke = True

End Function

Function afGet_KintaiSime(ByRef rShimebi, ByRef rGetsudoFlg, ByRef rShimebiPa, ByRef rGetsudoFlgPa, ByRef rCnt)
'************************************************************************
'*	関数名			: Function afGet_KintaiSime
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタ締め情報の取得
'*	引数			: rShimebi     ：締日
'*	    			: rGetsudoFlg  ：月度ﾌﾗｸﾞ
'*	    			: rShimebiPa   ：締日PA
'*	    			: rGetsudoFlgPa：月度ﾌﾗｸﾞPA
'*	    			: rCnt         ：件数
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xListCnt
Dim xListTbl()
Dim xResultCode
	
	afGet_KintaiSime = False
	
	'SQL文(M_勤怠基本、M_企業修正、M_勤怠基本交通費からデータ取得)
	xStr = "SELECT"
	xStr = xStr & "  [M_勤怠基本].[締日]"
	xStr = xStr & ", [M_勤怠基本].[月度ﾌﾗｸﾞ]"
	xStr = xStr & ", [M_勤怠基本].[締日PA]"
	xStr = xStr & ", [M_勤怠基本].[月度ﾌﾗｸﾞPA]"
	xStr = xStr & " FROM [M_勤怠基本] WITH(NOLOCK)"
	xStr = xStr & " WHERE [M_勤怠基本].[企業CD] = " & agstrKigyoCd

	Call asOutputDebugModeSqlLogTxt("afGet_KintaiM(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGet_KintaiSime(0common_vbscript.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rCnt = xListCnt
        rShimebi        = CLng(xListTbl(0, 0))
        rGetsudoFlg     = CLng(xListTbl(1, 0))
        rShimebiPa      = CLng(xListTbl(2, 0))
        rGetsudoFlgPa   = CLng(xListTbl(3, 0))
    Case SQL_DATA_NONE
        rCnt = 0
   		agstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGet_KintaiSime = True
	
End Function

Function afInsert_KintaiSaikeisanKotsuhi()
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanKotsuhi
'*	機能概要		: B_勤怠再計算対象の登録(交通費)
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xRecCnt
Dim xResultCode
	
	afInsert_KintaiSaikeisanKotsuhi = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_KintaiSaikeisanKotsuhi = True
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
	xStr = xStr & "  [WM_再計算対象社員].[再計算対象区分] = " & P_CON_SAIKEISANKBN_KOTSUHI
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
	xStr = xStr & "  )"

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanJinkenhi(0common_vbscript.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afInsert_KintaiSaikeisanKotsuhi = True
	
End Function

Function afGet_WkInsertColumnSql()
'************************************************************************
'*	関数名			: Function afGet_WkInsertColumnSql
'*	機能概要		: WM_再計算対象社員INSERT項目取得SQL
'*	引数			: なし
'*	戻り値			: SQL(SELECT)
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = ""
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[対象月度]"
	xStr = xStr & ",[入力元区分]"
	xStr = xStr & ",[再計算対象区分]"
	xStr = xStr & ",[対象月度開始日]"
	xStr = xStr & ",[対象月度終了日]"
	xStr = xStr & ",[給与区分]"

    afGet_WkInsertColumnSql = xStr
End Function

Function afGet_WkSelectValueSql(ByVal vGetsudo, ByVal vGetsudoFrom, ByVal vGetsudoTo, ByVal vSaikeisanKbn)
'************************************************************************
'*	関数名			: Function afGet_WkSelectValueSql
'*	機能概要		: WM_再計算対象社員INSERT SELECT値取得SQL
'*	引数			: vGetsudo      ：月度
'*	    			: vGetsudoFrom  ：月度開始日
'*	    			: vGetsudoTo    ：月度終了日
'*	    			: vSaikeisanKbn ：再計算区分
'*	戻り値			: SQL(SELECT)
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = ""
	xStr = xStr & "  '" & agstrSessionId & "'"      'SESSIONID
	xStr = xStr & ", '" & agstrCreateDate & "'"     '作成日時
	xStr = xStr & ", '" & agstrServerName & "'"     'サーバー名
	xStr = xStr & ", [TMP_社員].[企業CD]"           '企業CD
	xStr = xStr & ", [TMP_社員].[社員CD]"           '社員CD
	xStr = xStr & ", '" & vGetsudo & "'"            '対象月度
	xStr = xStr & ", " & P_CON_INPUTKBN_KINTAI      '入力元区分(勤怠基本マスタ)
	xStr = xStr & ", " & vSaikeisanKbn              '再計算対象区分(人件費/交通費)
	xStr = xStr & ", '" & vGetsudoFrom & "'"        '対象月度開始日
	xStr = xStr & ", '" & vGetsudoTo & "'"          '対象月度終了日
	xStr = xStr & ", [TMP_社員].[給与区分]"         '給与区分

    afGet_WkSelectValueSql = xStr
End Function

Function afGet_ShimeShukeiFSelectSql(ByVal vGetsudo)
'************************************************************************
'*	関数名			: Function afGet_ShimeShukeiFSelectSql
'*	機能概要		: B_勤怠締集計F 取得SQL
'*	引数			: vGetsudo      ：月度
'*	戻り値			: SQL(SELECT)
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = ""
	xStr = xStr & " SELECT *"
	xStr = xStr & " FROM"
	xStr = xStr & "   [B_勤怠締集計F] WITH(NOLOCK)"
	xStr = xStr & " WHERE"
	xStr = xStr & "   [B_勤怠締集計F].[企業CD]  =[TMP_社員].[企業CD] "
	xStr = xStr & " AND"
	xStr = xStr & "   [B_勤怠締集計F].[社員CD] = [TMP_社員].[社員CD] "
	xStr = xStr & " AND"
	xStr = xStr & "   [B_勤怠締集計F].[年月] = '" & vGetsudo & "'"

    afGet_ShimeShukeiFSelectSql = xStr
End Function

Function afGet_SaikeisanTaishoSelectSql(ByVal vGetsudo, ByVal vSaikeisanKbn)
'************************************************************************
'*	関数名			: Function afGet_SaikeisanTaishoSelectSql
'*	機能概要		: B_勤怠再計算対象 取得SQL
'*	引数			: vGetsudo      ：月度
'*	    			: vSaikeisanKbn ：再計算区分
'*	戻り値			: SQL(SELECT)
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = ""
	xStr = xStr & " SELECT *"
	xStr = xStr & " FROM"
	xStr = xStr & "   [B_勤怠再計算対象] WITH(NOLOCK)"
	xStr = xStr & " WHERE"
	xStr = xStr & "   [B_勤怠再計算対象].[企業CD]  =[TMP_社員].[企業CD] "
	xStr = xStr & " AND"
	xStr = xStr & "   [B_勤怠再計算対象].[社員CD] = [TMP_社員].[社員CD] "
	xStr = xStr & " AND"
	xStr = xStr & "   [B_勤怠再計算対象].[対象月度] = '" & vGetsudo & "'"
	xStr = xStr & " AND"
	xStr = xStr & "   [B_勤怠再計算対象].[入力元区分] = " & P_CON_INPUTKBN_KINTAI
	xStr = xStr & " AND"
	xStr = xStr & "   [B_勤怠再計算対象].[再計算対象区分] = " & vSaikeisanKbn

    afGet_SaikeisanTaishoSelectSql = xStr
End Function

Function afGet_ShinkyuShaniSelectSql(ByVal vDate, ByVal vFcFlg, ByVal vFcChg, ByVal vOptSelect, ByVal vOptWhere)
'************************************************************************
'*	関数名			: Function afGet_ShinkyuShaniSelectSql
'*	機能概要		: M_社員情報(現在)取得SQL
'*	引数			: vDate     ：基準日
'*	    			: vFcFlg    ：FC判定要否(True/False)
'*	    			: vFcChg    ：FC変更有無(True/False)
'*	    			: vOptSelect：追加SELECT
'*	    			: vOptWhere ：追加WHERE
'*	戻り値			: SQL(SELECT)
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = ""
   	xStr = xStr & " SELECT"
   	xStr = xStr & "    [M_社員].[企業CD]"
   	xStr = xStr & "  , [M_社員].[社員CD]"
   	xStr = xStr & "  , [M_社員].[社員区分]"
   	xStr = xStr & "  , [M_社員].[給与区分]"
   	xStr = xStr & "  , [M_社員].[交通費区分]"
   	xStr = xStr & "  , [M_社員].[交通費上限]"
   	xStr = xStr & "  , [M_社員].[交通費]"
   	xStr = xStr & "  , [M_社員].[新交通費]"
	xStr = xStr & "  , CASE WHEN [M_社員].[新店舗開始日] <= '" & vDate & "'"
	xStr = xStr & "      THEN [M_社員].[新店舗CD]"
	xStr = xStr & "      ELSE [M_社員].[店舗CD]"
	xStr = xStr & "    END AS 現店舗CD"
    If vFcFlg Then
       	xStr = xStr & "  , IsNull([M_企業修正].[企業CD], [M_店舗].[企業CD]) AS 参照企業CD"
   	xStr = xStr & "  , [M_店舗].[業態CD]"
    End If
    If vOptSelect <> "" Then
	    xStr = xStr & vOptSelect
    End If
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_社員] WITH(NOLOCK)"
    If vFcFlg Then
   	    xStr = xStr & "  LEFT JOIN "
   	    xStr = xStr & "    [M_店舗]"
   	    xStr = xStr & "  ON"
   	    xStr = xStr & "    [M_社員].[企業CD] = [M_店舗].[企業CD]"
        xStr = xStr & "  AND"
	    xStr = xStr & "    CASE WHEN [M_社員].[新店舗開始日] <= '" & vDate & "'"
	    xStr = xStr & "      THEN [M_社員].[新店舗CD]"
	    xStr = xStr & "      ELSE [M_社員].[店舗CD]"
	    xStr = xStr & "    END = [M_店舗].[店舗CD]"
   	    xStr = xStr & "  LEFT JOIN "
   	    xStr = xStr & "    [M_企業修正]"
   	    xStr = xStr & "  ON"
   	    xStr = xStr & "    [M_店舗].[FCｵｰﾅｰ企業CD] = [M_企業修正].[企業CD]"
        If Not vFcChg Then
            xStr = xStr & "  AND"
	        xStr = xStr & "    [M_企業修正].[FC店舗設定] = " & P_CON_FC_SETTEI_ARI
        End If
    End If
    If vOptWhere <> "" Then
	    xStr = xStr & vOptWhere
    End If

    afGet_ShinkyuShaniSelectSql = xStr
End Function

Function afFormat(ByVal vVal, ByVal vFmt)
'************************************************************************
'*	関数名			: Function afFormat
'*	版数			: 001
'*	機能概要		: 数値のフォーマット
'*	引数			: vVal：フォーマットする数値
'*	    			: vFmt：フォーマット形式("000000"/"000.00")
'*	戻り値			: フォーマット数値
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = CStr(vVal)
    If vFmt = "000.00" Then
        If InStr(xStr, ".") = 0 Then
            xStr = xStr + ".0"
        End If
        xStr = Left(xStr + "00", Len("0.00"))
    End If
    afFormat = Right("000000" + xStr, Len("000000"))

End Function

Function afDate(ByVal vVal)
'************************************************************************
'*	関数名			: Function afDate
'*	版数			: 001
'*	機能概要		: 日付のフォーマット
'*	引数			: vVal   ：フォーマットする日付
'*	戻り値			: フォーマット日付
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	
    If vVal <> "''" Then
       afDate = Replace(vVal, "'", "")
    Else
       afDate = "99/99"
    End If
    	
End Function
%>