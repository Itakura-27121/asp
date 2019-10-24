<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmff10/const.asp"-->
<!--#INCLUDE FILE="../tmff10/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmff10/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apblnAllTenpoCommon			= apRequestDataMap.GetInt("blnAllTenpoCommon", 0)
	apblnGyoutaiCommon			= apRequestDataMap.GetInt("blnGyoutaiCommon", 0)
	apblnTenpoOnly				= apRequestDataMap.GetInt("blnTenpoOnly", 0)
	apidTenpoSelector			= apRequestDataMap.GetStr("idTenpoSelector")
	apidGyotaiSelector			= apRequestDataMap.GetLng("idGyotaiSelector", 0)
	apstrPatternName			= apRequestDataMap.GetStr("strPatternName")
	apintPatternNameMethod		= apRequestDataMap.GetInt("intPatternNameMethod", 0)
	apintHyojiSeigyoMethod		= apRequestDataMap.GetInt("intHyojiSeigyoMethod", 0)
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apintPageHoukou				= apRequestDataMap.GetInt("intPageHoukou", 0)
	aplngRcdNumber				= apRequestDataMap.GetInt("intRcdNumber", 0)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
	apstrTenpoName				= apRequestDataMap.GetStr("idTenpoSelect_Name")
	apintTenpoNum				= apRequestDataMap.GetInt("idTenpoSelect_Num", 0)
	apstrGyotaiName				= apRequestDataMap.GetStr("idGyotaiSelect_Name")
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_MeisaiSearch()

	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If

End Sub


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetWorkDataList = False
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	'SQL文(表示用リスト取得)
	'--------------------------------------------------------
	' 企業共通データ
	'--------------------------------------------------------
	If apblnAllTenpoCommon = 1 Then
		xSql = xSql & " SELECT "
		xSql = xSql & "     0 区分 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
		xSql = xSql & "   , 0 業態CD "
		xSql = xSql & "   , '' 業態名称 "
		xSql = xSql & "   , 0 店舗CD "
		xSql = xSql & "   , ''  店舗名称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.開始時刻 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.終了時刻 "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻1,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻1,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻2,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻2,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻3,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻3,'') "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分  "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD "
		xSql = xSql & " FROM "
		xSql = xSql & "   M_ｼﾌﾄﾊﾟﾀｰﾝ  "
		xSql = xSql & " WHERE "
		xSql = xSql & "      M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = ? "
		xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD = 0 "
		xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD = 0 "
		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
		If apstrPatternName <> "" Then
			Select Case apintPatternNameMethod
				Case P_CON_PATTERNNAME_AIMAI
				'ﾊﾟﾀｰﾝ名称が "部分一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ?  "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   ) "
					Call xParameterList.AddVarchar("%" & apstrPatternName & "%", 32)		'パターン名称(入力), varchar(30)(%入：32)
					Call xParameterList.AddVarchar("%" & apstrPatternName & "%", 32)		'パターン名称(入力), varchar(30)(%入：32)
				Case P_CON_PATTERNNAME_ALLITTI
				'ﾊﾟﾀｰﾝ名称が "完全一致" の場合
					xSql = xSql & "   AND (M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 = ? OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 = ?) "
					Call xParameterList.AddVarchar(apstrPatternName, 30)		'パターン名称(入力), varchar(30)
					Call xParameterList.AddVarchar(apstrPatternName, 30)		'パターン名称(入力), varchar(30)
				Case P_CON_PATTERNNAME_ZENPOITTI
				'ﾊﾟﾀｰﾝ名称が "前方一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ?  "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   ) "
					Call xParameterList.AddVarchar(apstrPatternName & "%", 31)		'パターン名称(入力), varchar(30)(%入：31)
					Call xParameterList.AddVarchar(apstrPatternName & "%", 31)		'パターン名称(入力), varchar(30)(%入：31)
				Case P_CON_PATTERNNAME_KOUHOITTI
				'ﾊﾟﾀｰﾝ名称が "後方一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ? "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ. ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   )"
					Call xParameterList.AddVarchar("%" & apstrPatternName, 31)		'パターン名称(入力), varchar(30)(%入：31)
					Call xParameterList.AddVarchar("%" & apstrPatternName, 31)		'パターン名称(入力), varchar(30)(%入：31)
			End Select
		End If
		Select Case apintHyojiSeigyoMethod
			Case P_CON_HYOJISEIGYO_HYOJI
			'表示制御が"表示する"の場合
				xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0  "
			Case P_CON_HYOJISEIGYO_HYOJI_NONE
			'表示制御が"表示しない"の場合
				xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 1 "
			Case P_CON_HYOJISEIGYO_ALL
		End Select
	End If
	
	If apblnAllTenpoCommon = 1 And apblnGyoutaiCommon = 1 Then
		xSql = xSql & " UNION  "
	End If

	'--------------------------------------------------------
	' 業態共通データ
	'--------------------------------------------------------
	If apblnGyoutaiCommon = 1 Then
		xSql = xSql & " SELECT "
		xSql = xSql & "     1 区分 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD "
		xSql = xSql & "   , M_業態.業態名称 "
		xSql = xSql & "   , 0 店舗CD "
		xSql = xSql & "   , ''  店舗名称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.開始時刻 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.終了時刻 "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻1,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻1,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻2,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻2,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻3,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻3,'') "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分  "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD "
		xSql = xSql & " FROM "
		xSql = xSql & "   M_ｼﾌﾄﾊﾟﾀｰﾝ  "
		xSql = xSql & "   LEFT JOIN M_業態  "
		xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_業態.企業CD  "
		xSql = xSql & "     AND M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD = M_業態.業態CD  "
		If apintWkComType <> CON_TENPO And Left(apidTenpoSelector,1) <> 0 Then
			xSql = xSql & "   LEFT JOIN M_店舗  "
			xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_店舗.企業CD "
			xSql = xSql & "     AND M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD = M_店舗.業態CD "
			xSql = xSql & " INNER JOIN("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apidTenpoSelector, xParameterList)
			xSql = xSql & " ) WK_選択店舗 "
			xSql = xSql & "     ON M_店舗.企業CD = WK_選択店舗.企業CD "
			xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
		End If
		xSql = xSql & " WHERE "
		xSql = xSql & "       M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = ? "
		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
		If apidGyotaiSelector <> 0Then
		'業態名が選択なし以外 
			xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD = ? "
			Call xParameterList.AddNumeric(apidGyotaiSelector, 8, 0)	'業態CD,Numeric(8, 0)
		End If
		xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD <> 0 "
		xSql = xSql & "   AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD = 0"
		If apstrPatternName <> "" Then
			Select Case apintPatternNameMethod
				Case P_CON_PATTERNNAME_AIMAI
				'ﾊﾟﾀｰﾝ名称が "部分一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ?  "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   ) "
					Call xParameterList.AddVarchar("%" & apstrPatternName & "%", 32)		'パターン名称(入力), varchar(30)(%入：32)
					Call xParameterList.AddVarchar("%" & apstrPatternName & "%", 32)		'パターン名称(入力), varchar(30)(%入：32)
				Case P_CON_PATTERNNAME_ALLITTI
				'ﾊﾟﾀｰﾝ名称が "完全一致" の場合
					xSql = xSql & "   AND (M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 = ? OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 = ?) "
					Call xParameterList.AddVarchar(apstrPatternName, 30)		'パターン名称(入力), varchar(30)
					Call xParameterList.AddVarchar(apstrPatternName, 30)		'パターン名称(入力), varchar(30)
				Case P_CON_PATTERNNAME_ZENPOITTI
				'ﾊﾟﾀｰﾝ名称が "前方一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ?  "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   ) "
					Call xParameterList.AddVarchar(apstrPatternName & "%", 31)		'パターン名称(入力), varchar(30)(%入：31)
					Call xParameterList.AddVarchar(apstrPatternName & "%", 31)		'パターン名称(入力), varchar(30)(%入：31)
				Case P_CON_PATTERNNAME_KOUHOITTI
				'ﾊﾟﾀｰﾝ名称が "後方一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ? "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   )"
					Call xParameterList.AddVarchar("%" & apstrPatternName, 31)		'パターン名称(入力), varchar(30)(%入：31)
					Call xParameterList.AddVarchar("%" & apstrPatternName, 31)		'パターン名称(入力), varchar(30)(%入：31)
			End Select
		End If
		Select Case apintHyojiSeigyoMethod
			Case P_CON_HYOJISEIGYO_HYOJI
			'表示制御が"表示する"の場合
				xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0  "
			Case P_CON_HYOJISEIGYO_HYOJI_NONE
			'表示制御が"表示しない"の場合
				xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 1 "
			Case P_CON_HYOJISEIGYO_ALL
		End Select
	End If
	
	If (apblnAllTenpoCommon = 1 Or apblnGyoutaiCommon = 1) And apblnTenpoOnly = 1 Then
		xSql = xSql & " UNION  "
	End If

	'--------------------------------------------------------
	' 店舗個別データ
	'--------------------------------------------------------
	If apblnTenpoOnly = 1 Then
		xSql = xSql & " SELECT "
		xSql = xSql & "     2 区分 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
		xSql = xSql & "   , M_店舗.業態CD "
		xSql = xSql & "   , M_業態.業態名称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD "
		xSql = xSql & "   , M_店舗.店舗名称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.開始時刻 "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.終了時刻 "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻1,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻1,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻2,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻2,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩開始時刻3,'') "
		xSql = xSql & "   , IsNull(M_ｼﾌﾄﾊﾟﾀｰﾝ.休憩終了時刻3,'') "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分  "
		xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD "
		xSql = xSql & " FROM "
		xSql = xSql & "   M_ｼﾌﾄﾊﾟﾀｰﾝ  "
		xSql = xSql & "   LEFT JOIN M_店舗  "
		xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_店舗.企業CD  "
		xSql = xSql & "     AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD = M_店舗.店舗CD  "
		xSql = xSql & "   LEFT JOIN M_業態  "
		xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = M_業態.企業CD  "
		xSql = xSql & "     AND M_店舗.業態CD = M_業態.業態CD  "
		If apintWkComType <> CON_TENPO Then
			xSql = xSql & " INNER JOIN("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apidTenpoSelector, xParameterList)
			xSql = xSql & " ) WK_選択店舗 "
			xSql = xSql & "     ON M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = WK_選択店舗.企業CD "
			xSql = xSql & "    AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD = WK_選択店舗.店舗CD "
		End If
		
		xSql = xSql & "     WHERE "
		xSql = xSql & "           M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = ? "
		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
		If apidGyotaiSelector <> 0Then
		'業態名が選択なし以外 
			xSql = xSql & "   AND M_店舗.業態CD = ? "
			Call xParameterList.AddNumeric(apidGyotaiSelector, 8, 0)	'業態CD,Numeric(8, 0)
		End If
		xSql = xSql & "       AND M_ｼﾌﾄﾊﾟﾀｰﾝ.業態CD = 0 "
		If apintWkComType = CON_TENPO Then
			xSql = xSql & "       AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD = ? "
			Call xParameterList.AddNumeric(aplngLogonTempoCd, 8, 0)	'ﾛｸﾞｲﾝ店舗CD,Numeric(4, 0)
		End If
		xSql = xSql & "       AND M_ｼﾌﾄﾊﾟﾀｰﾝ.店舗CD <> 0 "
		If apstrPatternName <> "" Then
			Select Case apintPatternNameMethod
				Case P_CON_PATTERNNAME_AIMAI
				'ﾊﾟﾀｰﾝ名称が "部分一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ?  "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   ) "
					Call xParameterList.AddVarchar("%" & apstrPatternName & "%", 32)		'パターン名称(入力), varchar(30)(%入：32)
					Call xParameterList.AddVarchar("%" & apstrPatternName & "%", 32)		'パターン名称(入力), varchar(30)(%入：32)
				Case P_CON_PATTERNNAME_ALLITTI
				'ﾊﾟﾀｰﾝ名称が "完全一致" の場合
					xSql = xSql & "   AND (M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 = ? OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 = ?) "
					Call xParameterList.AddVarchar(apstrPatternName, 30)		'パターン名称(入力), varchar(30)
					Call xParameterList.AddVarchar(apstrPatternName, 30)		'パターン名称(入力), varchar(30)
				Case P_CON_PATTERNNAME_ZENPOITTI
				'ﾊﾟﾀｰﾝ名称が "前方一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ?  "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   ) "
					Call xParameterList.AddVarchar(apstrPatternName & "%", 31)		'パターン名称(入力), varchar(30)(%入：31)
					Call xParameterList.AddVarchar(apstrPatternName & "%", 31)		'パターン名称(入力), varchar(30)(%入：31)
				Case P_CON_PATTERNNAME_KOUHOITTI
				'ﾊﾟﾀｰﾝ名称が "後方一致" の場合
					xSql = xSql & "   AND (  "
					xSql = xSql & "     M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称 LIKE ? "
					xSql = xSql & "     OR M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 LIKE ? "
					xSql = xSql & "   )"
					Call xParameterList.AddVarchar("%" & apstrPatternName, 31)		'パターン名称(入力), varchar(30)(%入：31)
					Call xParameterList.AddVarchar("%" & apstrPatternName, 31)		'パターン名称(入力), varchar(30)(%入：31)
			End Select
		End If
		Select Case apintHyojiSeigyoMethod
			Case P_CON_HYOJISEIGYO_HYOJI
			'表示制御が"表示する"の場合
				xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 0  "
			Case P_CON_HYOJISEIGYO_HYOJI_NONE
			'表示制御が"表示しない"の場合
				xSql = xSql & "  AND M_ｼﾌﾄﾊﾟﾀｰﾝ.表示制御区分 = 1 "
			Case P_CON_HYOJISEIGYO_ALL
		End Select
	End If

	xSql = xSql & "    ORDER BY " 
    xSql = xSql & "  業態CD "
    xSql = xSql & "  , 店舗CD "
    xSql = xSql & "  , 表示順 "
    xSql = xSql & "  , 開始時刻 "
    xSql = xSql & "  , 終了時刻 "
    xSql = xSql & "  , ﾊﾟﾀｰﾝCD "
	Select Case cfMkSearchTbl_Param(xSql, xParameterList, apintPageHoukou, apintDisplayCount, aplngRcdNumber, aplngDataCount , aparrRecordTbl, _
                             "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		aplngRecordCnt = 0
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
		apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
		aplngRecordCnt = Ubound(aparrRecordTbl,2)+1
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	
	Dim xKbn				'区分(0:企業共通、1:業態、2:店舗)
	Dim xKeepGyotaiCD		'保持用業態CD
	Dim xKeepTenpoCD		'保持用店舗CD
	Dim xSetteiTani			'明細ヘッダー表示用設定単位
	Dim xHyojiseigyoLbl		'選択表示制御
	
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td colspan="9">
			<div id="divKensakuJyoken" class="divKensakuFrame">
				<table>
				<colgroup>
					<col width="70px">
					<col width="10px">
					<col width="220px"><%'253px：検索条件部とぴっったり%>
					<col width="70px">
					<col width="10px">
					<col width="200px">
				</colgroup>
				<tr>
					<td></td><td></td><td></td><td></td><td></td><td></td>
				</tr>
				<tr>
					<td>設定単位</td>
					<td>：</td>
					<td>
						<%If apblnAllTenpoCommon = 1 Then
							xSetteiTani = xSetteiTani & "企業共通"
						End If
						
						If apblnGyoutaiCommon = 1 Then
							If apblnAllTenpoCommon = 1 Then
								xSetteiTani = xSetteiTani & "、"
							End If
							xSetteiTani = xSetteiTani & "業態共通"
						End If
						
						If apblnTenpoOnly = 1 Then
							If apblnAllTenpoCommon = 1 Or apblnGyoutaiCommon = 1 Then
								xSetteiTani = xSetteiTani & "、"
							End If
							xSetteiTani = xSetteiTani & "店舗個別"
						End If
						%>
						<% = xSetteiTani%>
					</td>
					
					<%If apintWkComType <> CON_TENPO Then%>
						<td>業態名</td>
						<td>：</td>
						<td>
							<% = apstrGyotaiName %>
						</td>
					<%End If%>
				</tr>
				<tr>
					<%If apintWkComType <> CON_TENPO Then%>
						<td>店舗名</td>
						<td>：</td>
						<td><% = apstrTenpoName %><%If apintTenpoNum <> 0 Then%>　他<% = apintTenpoNum %>店舗<%End If%></td>
					<%End If%>
					<td>表示制御</td>
					<td>：</td>
					<td><%
						Select Case apintHyojiSeigyoMethod
							Case  0
								xHyojiseigyoLbl = "表示する"
							Case 1
								xHyojiseigyoLbl = "表示しない"
							Case 2
								xHyojiseigyoLbl = "全て"
						End Select
						%>
						<% = xHyojiseigyoLbl %>
					</td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	<tr>
		<td colspan="6">
			<div class="forMessage" id="spanLinkDataNone_Message" style="text-align:left;"></div>
		</td>
	</tr>
	<tr>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch" style="width:1090px">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	xKbn = 9
	xKeepTenpoCD = 99999
	xKeepGyotaiCD = 99999
	Call asCreateHtml_MeisaiSearch_TableHeader()
	
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			'明細ヘッダー
			
			If xKbn = 9 And aparrRecordTbl(0, xIdx) = 0 Then
			'企業共通
				Call asCreateHtml_MeisaiSearch_AllTenpoHeader(xIdx)
				xKbn = Cint(aparrRecordTbl(0, xIdx))
			End If
			
			If xKeepGyotaiCD <> Cint(aparrRecordTbl(2, xIdx)) And _ 
			   (Cint(aparrRecordTbl(0, xIdx)) = 1 Or (apblnGyoutaiCommon = 1 And apblnTenpoOnly = 1 And Cint(aparrRecordTbl(0, xIdx)) = 2)) Then
			'業態共通
				Call asCreateHtml_MeisaiSearch_GyotaiHeader(xIdx)
				xKeepGyotaiCD =  Cint(aparrRecordTbl(2, xIdx))
			End If
			
			If xKeepTenpoCD <> Cint(aparrRecordTbl(4, xIdx)) And Cint(aparrRecordTbl(0, xIdx)) = 2 Then
			'店舗共通
				Call asCreateHtml_MeisaiSearch_TenpoHeader(xIdx)
				xKeepTenpoCD = Cint(aparrRecordTbl(4, xIdx))
			End If
			'明細(詳細)
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="hidPageHoukou"			value="<% = apintPageHoukou %>" />
<input type="hidden" id="hidRcdNumber"			value="<% = aplngRcdNumber %>" />
<input type="hidden" id="strSourceId"           value="" />

<%'検索条件部情報%>
<input type="hidden" id="hidblnAllTenpoCommon"		value="<% = apblnAllTenpoCommon %>" />
<input type="hidden" id="hidblnGyoutaiCommon"		value="<% = apblnGyoutaiCommon %>" />
<input type="hidden" id="hidblnTenpoOnly"			value="<% = apblnTenpoOnly %>" />
<input type="hidden" id="hididTenpoSelector"		value="<% = apidTenpoSelector %>" />
<input type="hidden" id="hididGyotaiSelector"		value="<% = apidGyotaiSelector %>" />
<input type="hidden" id="hidstrPatternName"			value="<% = apstrPatternName %>" />
<input type="hidden" id="hidintPatternNameMethod"   value="<% = apintPatternNameMethod %>" />
<input type="hidden" id="hidintHyojiSeigyoMethod"	value="<% = apintHyojiSeigyoMethod %>" />
<input type="hidden" id="hidintDisplayCount"		value="<% = apintDisplayCount %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
<colgroup>
	<col width="45px"><%'表示順%>
	<col width="45px"><%'パターン略称%>
	<col width="200px"><%'パターン名称%>
	<col width="90px"><%'シフト時間%>
	<col width="280px"><%'シフト休憩時間%>
	<col width="40px"><%'パターンCD%>
	<col width="70px"><%'複写%>
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap><span class="spanDescriptionLink" onclick="cfShowDescription(this, 'tmff10Hyojijun')">表示順</span></td>
	<td class="cell_header cell_center" nowrap>ﾊﾟﾀｰﾝ<br>略称</td>
	<td class="cell_header cell_center" nowrap>ﾊﾟﾀｰﾝ名称</td>
	<td class="cell_header cell_center" nowrap>ｼﾌﾄ時間</td>
	<td class="cell_header cell_center" nowrap>ｼﾌﾄ休憩時間</td>
	<td class="cell_header cell_center" nowrap>ﾊﾟﾀｰﾝCD</td>
	<td class="cell_header cell_center" nowrap>複写</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_AllTenpoHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_AllTenpoHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する(全店)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
<tr>
	<%'企業共通%>
	<td class="cell_left cell_alltenpo" colspan = "7">企業共通</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_GyotaiHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_GyotaiHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する(業態)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
<tr>
	<%'業態%>
	<td class="cell_left cell_gyotai" colspan = "7"><%=aparrRecordTbl(3, vIdx)%>共通</td>
</tr>
<%
End Sub
Sub asCreateHtml_MeisaiSearch_TenpoHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TenpoHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する(店舗)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
<tr>
	<%'店舗個別%>
		<td class="cell_left cell_tenpo" colspan = "7"><%=aparrRecordTbl(5, vIdx)%>個別</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Const P_CON_KBN						= 0  '区分
	Const P_CON_PATTERN_CD				= 1  'パターンCD
	Const P_CON_GYOTAI_CD				= 2  '業態CD
	Const P_CON_GYOTAI_NAME				= 3  '業態名称
	Const P_CON_TENPO_CD				= 4  '店舗CD
	Const P_CON_TENPO_NAME				= 5  '店舗名称
	Const P_CON_HYOJIJUN				= 6  '表示順
	Const P_CON_PATTERN_RYAKUNAME		= 7  'パターン略称
	Const P_CON_PATTERN_NAME			= 8  'パターン名称
	Const P_CON_START_TIME				= 9  '開始時刻
	Const P_CON_FINISH_TIME				= 10 '終了時刻
	Const P_CON_KYUKEI_START_TIME1		= 11 '休憩開始時刻1
	Const P_CON_KYUKEI_FINISH_TIME1		= 12 '休憩終了時刻1
	Const P_CON_KYUKEI_START_TIME2		= 13 '休憩開始時刻2
	Const P_CON_KYUKEI_FINISH_TIME2		= 14 '休憩終了時刻2
	Const P_CON_KYUKEI_START_TIME3		= 15 '休憩開始時刻3
	Const P_CON_KYUKEI_FINISH_TIME3		= 16 '休憩終了時刻4
	Const P_CON_HYOJISEGYO_KBN			= 17 '表示制御区分
	
	Dim xCellColor
	
	If aparrRecordTbl(P_CON_HYOJISEGYO_KBN, vIdx) = "1" Then
		xCellColor = "cell_gray"
	Else
		xCellColor = "cell_field"
	End If
%>
<tr>
	<td class="<%= xCellColor%> cell_right" nowrap>
	<%'表示順%>
		<%If aparrRecordTbl(P_CON_HYOJIJUN, vIdx) = "9999" Then%>
			&nbsp;
		<%Else%>
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_HYOJIJUN, vIdx)) %>
		<%End If%>
	</td>
	<td class="<%= xCellColor%> cell_center" nowrap>
	<%'パターン略称%>
		<%If apintWkComType <> CON_TENPO  Or aparrRecordTbl(P_CON_KBN, vIdx) = 2 Then
		'本部ログイン Or 店舗個別データ%>
			<span  class="forLinkText" onclick="asOpenPopupUpdateLayer(<% =aparrRecordTbl(P_CON_PATTERN_CD, vIdx) %>, <% =aparrRecordTbl(P_CON_KBN, vIdx) %>);">
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_PATTERN_RYAKUNAME, vIdx)) %>
			</span>
		<%Else
		'店舗ログイン%>
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_PATTERN_RYAKUNAME, vIdx)) %>
		<%End If%>
	</td>
	<td class="<%= xCellColor%> cell_left" nowrap>
	<%'パターン名称%>
		<%If apintWkComType <> CON_TENPO Or aparrRecordTbl(P_CON_KBN, vIdx) = 2 Then
		'本部ログイン Or 店舗個別データ%>
			<span  class="forLinkText"  onclick="asOpenPopupUpdateLayer(<% =aparrRecordTbl(P_CON_PATTERN_CD, vIdx) %>, <% =aparrRecordTbl(P_CON_KBN, vIdx) %>);">
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_PATTERN_NAME, vIdx)) %>
			</span>
		<%Else
		'店舗ログイン%>
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_PATTERN_NAME, vIdx)) %>
		<%End If%>

	</td>
	<td class="<%= xCellColor%> cell_center" nowrap>
	<%'シフト時間%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_START_TIME, vIdx)) %> ～ <% = cfHtmlEncode(aparrRecordTbl(P_CON_FINISH_TIME, vIdx)) %>
	</td>
	<td class="<%= xCellColor%> cell_left" nowrap>
	<%'シフト休憩時間ｰ%>
		<%If cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_START_TIME1, vIdx)) <> "" Then %>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_START_TIME1, vIdx)) %> ～ <% = cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_FINISH_TIME1, vIdx)) %>
		<%End If%>
		<%If cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_START_TIME2, vIdx)) <> "" Then %>
		、<% = cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_START_TIME2, vIdx)) %> ～ <% = cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_FINISH_TIME2, vIdx)) %>
		<%End If%>
		<%If cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_START_TIME3, vIdx)) <> "" Then %>
		、<% = cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_START_TIME3, vIdx)) %> ～ <% = cfHtmlEncode(aparrRecordTbl(P_CON_KYUKEI_FINISH_TIME3, vIdx)) %>
		<%End If%>
	</td>
	<td class="<%= xCellColor%> cell_right" nowrap>
	<%'ﾊﾟﾀｰﾝCD%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_PATTERN_CD, vIdx)) %>
	</td>
	<td class="<%= xCellColor%> cell_center" nowrap>
	<%'複写%>
		<img class="img_left img_button" name="imgBtnCopy" alt="複写" title="複写" src="<% = G_CON_IMG_BTN_COPY %>"
		     onclick="asOpenPopupCopyLayer(<% =aparrRecordTbl(P_CON_PATTERN_CD, vIdx) %>, <% =aparrRecordTbl(P_CON_KBN, vIdx) %>);"/>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
