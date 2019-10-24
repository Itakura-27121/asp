<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->

<!--#INCLUDE FILE="../tgf480/kensaku_nyushukko_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : preview_nyushukko_meisai_ajax.asp
'*  機能概要    : 「食材入出庫明細」帳票出力処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim apintShukeiFlg
    Dim apintHyojijun
    Dim apintSortMode
    Dim apintPreMeisaiGyoKbn
    Dim apintPreMeisaiValueKbn
    Dim apintPreHyojijun
    Dim apintPreSortMode
    '帳票用変数
	Dim apstrMessage		'結果メッセージ（正常時は空文字）
	Dim apintDataCnt
	'===================
	Dim aplngKigyoCd
	Dim apintTaisyoTenpoKbn     '店舗区分(0:選択店舗(振替先)が店舗、1:選択店舗(振替先)が本部・配送部門)
	Dim apintKeihiZaikoKeijoKbn '経費科目在庫計上区分
	Dim apcurZenzanNum      '前残数量
	Dim apcurZenzanMoney    '前残金額
	Dim apcurLastzanNum     '指定期間終了後数量
	Dim apcurLastzanMoney   '指定期間終了後金額
	Dim apstrKigyoShokuzaiName '企業食材名称
	
	'▼移動予定（区分）
	Const P_CON_KBN_NYUKO_SEISAN          = 0   '生産入庫
	Const P_CON_KBN_NYUKO_SHIIRE          = 1   '仕入入庫
	Const P_CON_KBN_NYUKO_HURIKAE         = 2   '本部振替入庫
	Const P_CON_KBN_NYUKO_IDO             = 3   '移動入庫
	Const P_CON_KBN_SHUKO_URIAGE          = 4   '売上出庫
'	Const P_CON_KBN_SHUKO_INPUT           = 5   '入力出庫
	Const P_CON_KBN_SHUKO_HURIKAE         = 6   '本部振替出庫
	Const P_CON_KBN_SHUKO_IDO             = 7   '移動出庫
	Const P_CON_KBN_SHUKO_MENU_HAIKI      = 8   'ﾒﾆｭｰ廃棄出庫
	Const P_CON_KBN_SHUKO_SYOKUZAI_HAIKI  = 9   '食材廃棄出庫
	Const P_CON_KBN_SHUKO_SEISAN          = 10  '生産出庫
	Const P_CON_KBN_SHUKO_TANAOROSHI      = 99  '棚卸出庫

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintMeisaiGyoKbn			= apRequestDataMap.GetInt("intMeisaiGyoKbn", P_CON_KBN_MEISAI_GYO_TENPOBUMON)
    apintMeisaiValueKbn			= apRequestDataMap.GetInt("intMeisaiValueKbn", 1)
    apstrShokuzaiCodeFrom		= apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo			= apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode			= apRequestDataMap.GetStr("strShokuzaiCode")
    apintShokuzaiCodeMethod		= apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName			= apRequestDataMap.GetStr("strShokuzaiName")
    apintTargetDateKbn			= apRequestDataMap.GetInt("rdoDateMode", 1)
    apdateTargetDateFrom        = apRequestDataMap.GetStr("hidTargetDateFrom")
    apdateTargetDateTo          = apRequestDataMap.GetStr("hidTargetDateTo")
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintShukeiFlg				= apRequestDataMap.GetInt("intShukeiFlg", 0)
    apintHyojijun				= apRequestDataMap.GetInt("intHyojijun", 0)
    apintSortMode				= apRequestDataMap.GetInt("intSortMode", 0)
    apstrKigyoShokuzaiCd		= apRequestDataMap.GetStr("strKigyoShokuzaiCd")
    aplngKigyoCd				= apRequestDataMap.GetLng("idKigyoSelector",0)
    apintTenpoCd				= apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBumonCd				= apRequestDataMap.GetInt("intBumonCd", 0)

	apstrPdfName			= ""
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apdateTargetDateFrom = Format(apdateTargetDateFrom,"yyyy/mm/dd")
    'システム日付の取得
	apstrSystemdate = cfSetDatetime()

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_Preview()

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase


	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
    Response.Clear()
	Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing

Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xWhichRpt
	Dim xobjSvfAccessor

	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog_Param(apstrSystemdate)
	End If

   	apstrPdfType = P_CON_PDF_NYUSHUKKO_MEISAI
    '--------------------------------------------------------
	' データ取得
	'--------------------------------------------------------
	If Not(afGetPreviewDataList_NyushukkoMeisaii()) Then
		Exit Sub
	End If
    
	'--------------------------------------------------------
	' ワーク作成
	'--------------------------------------------------------
	If Not(afInsertPreviewDataList_Shokuzai()) Then
		Exit Sub
	End If
        
    If apintDataCnt = 0 Then
    	apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Exit Sub
    End If

	'--------------------------------------------------------
	' 棚卸出庫数・棚卸出庫金額の更新
	'--------------------------------------------------------
	If Not(afUpdatePreviewDataList_Shokuzai_Tana()) Then
		Exit Sub
	End If
	'--------------------------------------------------------
	' ワーク抽出ＳＱＬ構築
	' 【注意】
	'   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
	'   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
	'--------------------------------------------------------

	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [SVG_食材入出庫明細_2015].*"
	xSql = xSql & "  FROM [SVG_食材入出庫明細_2015] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & "   AND [作成日時] = '" & apstrSystemdate & "'"
	xSql = xSql & "   AND [サーバー名] = '" & cfGetServerName() & "'"
    xSql = xSql & " ORDER BY [入出庫日], [区分]"
	'--------------------------------------------------------
	' 帳票出力処理実行
	'--------------------------------------------------------
	Set xobjSvfAccessor = New SvfAccessor
	xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
	xobjSvfAccessor.pSql = xSql
	xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	xobjSvfAccessor.AddItemAssign "指定期間前最終日" , FormatDateTime(DateAdd("d", -1, apdateTargetDateFrom))
	apstrPdfName = xobjSvfAccessor.Execute()
	xWhichRpt = CInt(Request.QueryString("cboReport"))
	Call csOutputLogDebug("asMain_Preview(preview_nyushukko_meisai_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
	Set xobjSvfAccessor = Nothing

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog_Param(apstrSystemdate)
	End If

	If apstrPdfName = "" Then
		'出力エラー
        apintResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
	End If

End Sub


Function afGetPreviewDataList_NyushukkoMeisaii()
'************************************************************************
'*  関数名      : Function afGetPreviewDataList_NyushukkoMeisaii
'*  機能概要    : 必要データ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************

	afGetPreviewDataList_NyushukkoMeisaii = False

    '--------------------------------------------------
    ' 対象食材の情報をワークから取得
    '--------------------------------------------------
    If Not(afGetJissekiData()) Then
		Exit Function
	End If
	
	'----------------------------------------------
	' 在庫ｺﾝﾄﾛｰﾙマスタの経費科目在庫計上区分取得
	'----------------------------------------------
	If Not(afGetZaikoControlMaster()) Then
		Exit Function
	End If

	afGetPreviewDataList_NyushukkoMeisaii = True

End Function

Function afGetJissekiData() 
'************************************************************************
'*  関数名      : Function afGetJissekiData
'*  機能概要    : 抽対象食材の情報をワークから取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode

	afGetJissekiData = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT WTG_在庫照会_実績.企業CD "
	xSql = xSql & "      , WTG_在庫照会_実績.店舗CD "
	xSql = xSql & "      , WTG_在庫照会_実績.部門CD "
	xSql = xSql & "      , WTG_在庫照会_実績.企業食材CD "
	xSql = xSql & "      , WTG_在庫照会_食材.企業食材名称 "
	xSql = xSql & "      , WTG_在庫照会_実績.指定期間前理論在庫数 "
	xSql = xSql & "      , WTG_在庫照会_実績.指定期間前理論在庫金額 "
	xSql = xSql & "      , CASE WHEN 棚卸数 Is Null "
	xSql = xSql & "             THEN WTG_在庫照会_実績.指定期間終了時理論在庫数 "
	xSql = xSql & "             ELSE 棚卸数 END "
	xSql = xSql & "      , CASE WHEN 棚卸金額 Is Null "
	xSql = xSql & "             THEN WTG_在庫照会_実績.指定期間終了時理論在庫金額 "
	xSql = xSql & "             ELSE 棚卸金額 END "
	xSql = xSql & "      , IsNull(WTG_在庫照会_店舗部門.店舗区分,0) "
	xSql = xSql & " FROM [WTG_在庫照会_実績]"
	xSql = xSql & " LEFT JOIN WTG_在庫照会_食材 "
	xSql = xSql & "        ON WTG_在庫照会_食材.SESSIONID = WTG_在庫照会_実績.SESSIONID"
	xSql = xSql & "       AND WTG_在庫照会_食材.作成日時 = WTG_在庫照会_実績.作成日時"
	xSql = xSql & "       AND WTG_在庫照会_食材.サーバー名 = WTG_在庫照会_実績.サーバー名"
	xSql = xSql & "       AND WTG_在庫照会_食材.企業CD = WTG_在庫照会_実績.企業CD"
	xSql = xSql & "       AND WTG_在庫照会_食材.企業食材CD = WTG_在庫照会_実績.企業食材CD"
	xSql = xSql & " LEFT JOIN WTG_在庫照会_店舗部門 "
	xSql = xSql & "        ON WTG_在庫照会_店舗部門.SESSIONID = WTG_在庫照会_実績.SESSIONID"
	xSql = xSql & "       AND WTG_在庫照会_店舗部門.作成日時 = WTG_在庫照会_実績.作成日時"
	xSql = xSql & "       AND WTG_在庫照会_店舗部門.サーバー名 = WTG_在庫照会_実績.サーバー名"
	xSql = xSql & "       AND WTG_在庫照会_店舗部門.企業CD = WTG_在庫照会_実績.企業CD"
	xSql = xSql & "       AND WTG_在庫照会_店舗部門.店舗CD = WTG_在庫照会_実績.店舗CD"
	xSql = xSql & "       AND WTG_在庫照会_店舗部門.部門CD = WTG_在庫照会_実績.部門CD"
	xSql = xSql & " WHERE WTG_在庫照会_実績.SESSIONID = ? "
	xSql = xSql & "   AND WTG_在庫照会_実績.作成日時 = ?"
	xSql = xSql & "   AND WTG_在庫照会_実績.サーバー名 = ?"
	xSql = xSql & "   AND WTG_在庫照会_実績.企業食材CD = ? "
	xSql = xSql & "   AND WTG_在庫照会_実績.店舗CD = ?"
	xSql = xSql & "   AND WTG_在庫照会_実績.部門CD = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call xParameterList.AddVarchar(cfGetServerName(), 19)           'サーバー名, varchar(20)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)        '企業食材CD, varchar(13)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)			'店舗CD, Numeric(4,0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)			'部門CD, Numeric(4,0)


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetJissekiData(preview_nyushukko_meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		aplngKigyoCd = xTempTbl(0,0)
		apintTenpoCd = xTempTbl(1,0)
		apintBumonCd = xTempTbl(2,0)
		apstrKigyoShokuzaiCd = xTempTbl(3,0)
		apstrKigyoShokuzaiName = xTempTbl(4,0)
		apcurZenzanNum    = xTempTbl(5,0)
		apcurZenzanMoney  = xTempTbl(6,0)
		apcurLastzanNum   = xTempTbl(7,0)
		apcurLastzanMoney = xTempTbl(8,0)
		apintTaisyoTenpoKbn = CLng(xTempTbl(9,0))

	    afGetJissekiData = True
    Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    
	Set xParameterList = Nothing
	
End Function

Function afGetZaikoControlMaster()
'************************************************************************
'*  関数名		: Function afGetZaikoControlMaster()
'*  機能概要	: 在庫ｺﾝﾄﾛｰﾙマスタの経費科目在庫計上区分取得
'*  引数		: 
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xResultCode
    Dim xintKeihiZaikoKeijoKbn
    
	afGetZaikoControlMaster = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " ISNULL([経費科目在庫計上区分],1)"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD:Numeric(8, 0)
	'SQL実行

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xintKeihiZaikoKeijoKbn, "afGetZaikoControlMaster(preview_nyushukko_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apintKeihiZaikoKeijoKbn = CLng(xintKeihiZaikoKeijoKbn)
        afGetZaikoControlMaster = True
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
	
End Function

Function afInsertPreviewDataList_Shokuzai()
'************************************************************************
'*  関数名      : Function afInsertPreviewDataList_Shokuzai
'*  機能概要    : 帳票表示用ワーク登録(食材明細)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	'SQL文(表示用リスト取得)
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xResultCode
	Dim xTargetDate       '指定期間(ヘッダー)
	'帳票設定取得用
	Dim xJoinSql
	Dim xItemKigyoL_CD
	Dim xItemKigyoL_NM
	Dim xItemKigyoR_LB
	Dim xItemKigyoR_CD
	Dim xItemKigyoR_NM
	Dim xItemTenpoNM

	afInsertPreviewDataList_Shokuzai = False
	
	Set xParameterList = New ParameterList
	
	'----------------------------------------------
	'　指定期間取得
	'----------------------------------------------
	Select Case apintTargetDateKbn
	Case P_CON_KIKAN_SINGLE_MONTH
		xTargetDate = Left(apdateTargetDateFrom,4) & "年" & Mid(apdateTargetDateFrom,6,2) & "月度" & "(" 
		xTargetDate = xTargetDate & cfFormatDateNengappi(apdateTargetDateFrom) & "(" & WeekDayName(Weekday(apdateTargetDateFrom), True) & ")"
		xTargetDate = xTargetDate & "～" & cfFormatDateNengappi(apdateTargetDateTo) & "(" & WeekDayName(Weekday(apdateTargetDateTo), True) & ")"
		xTargetDate = xTargetDate & ")"
	Case P_CON_KIKAN_SINGLE_DATE
		xTargetDate = cfFormatDateNengappi(apdateTargetDateFrom) & "(" & WeekDayName(Weekday(apdateTargetDateFrom), True) & ")"
	Case P_CON_KIKAN_RANGE
		xTargetDate = cfFormatDateNengappi(apdateTargetDateFrom) & "(" & WeekDayName(Weekday(apdateTargetDateFrom), True) & ")"
		xTargetDate = xTargetDate & "～" & cfFormatDateNengappi(apdateTargetDateTo) & "(" & WeekDayName(Weekday(apdateTargetDateTo), True) & ")"
    End Select
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetBatchParamRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_店舗", "企業CD", "店舗CD" _
	                                  ,xJoinSql, xItemKigyoL_CD, xItemKigyoL_NM, xItemKigyoR_LB, xItemKigyoR_CD, xItemKigyoR_NM, xItemTenpoNM, False) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	
	'INSERT句
	xSql = ""
	xSql = xSql & "INSERT INTO SVG_食材入出庫明細_2015"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , サーバー名"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 入出庫日"
	xSql = xSql & "     , 区分"
	xSql = xSql & "     , 区分名称"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 前月残数量"
	xSql = xSql & "     , 前月残金額"
	xSql = xSql & "     , 当月残数量"
	xSql = xSql & "     , 当月残金額"
	xSql = xSql & "     , 年月"
	xSql = xSql & "     , 明細罫線出力ﾌﾗｸﾞ"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT ? AS SESSIONID"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
	xSql = xSql & "     , ? AS 作成日時"
	Call xParameterList.AddVarchar(apstrSystemdate, 19)    '作成日時, varchar(19)
	xSql = xSql & "     , ? AS サーバー名"
	Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバ名, varchar(20)
	xSql = xSql & "     , ? AS 企業CD"
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)			'企業CD, Numeric(8)
	xSql = xSql & " , " & xItemKigyoL_CD & " 企業CDL"
	xSql = xSql & " , " & xItemKigyoL_NM & " 企業名称L"
	xSql = xSql & "     , ? AS 店舗CD"
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)			'店舗CD, Numeric(4,0)
	xSql = xSql & "     , M_店舗.店舗名称 AS 店舗名称"
	If xItemKigyoR_NM <> "NULL" Then
		xSql = xSql & " , " & xItemKigyoR_NM & " 企業名称R"
	Else
	    xSql = xSql & " , '' 企業名称R"
	End If
	xSql = xSql & "     , ? AS 部門CD"
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)			'部門CD, Numeric(4,0)
	xSql = xSql & "     , ISNULL(M_部門.部門名称,'') AS 部門名称"
	xSql = xSql & "     , ? AS 企業食材CD"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)                   '企業食材CD, varchar(13)
	xSql = xSql & "     , ? AS 企業食材名称"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)                 '企業食材名称, varchar(50)
	xSql = xSql & "     , 入出庫日"
	xSql = xSql & "     , 区分"
	xSql = xSql & "     , 区分名称"
	xSql = xSql & "     , SUM(数量) AS 数量"
	xSql = xSql & "     , SUM(金額) AS 金額"
	xSql = xSql & "     , ? AS 前月残数量"
	Call xParameterList.AddMoney(apcurZenzanNum)		'指定期間前理論在庫数, Money
	xSql = xSql & "     , ? AS 前月残金額"
	Call xParameterList.AddMoney(apcurZenzanMoney)		'指定期間前理論在庫金額, Money
	xSql = xSql & "     , ? AS 当月残数量"
	Call xParameterList.AddMoney(apcurLastzanNum)		'指定期間終了時理論在庫数, Money
	xSql = xSql & "     , ? AS 当月残金額"
	Call xParameterList.AddMoney(apcurLastzanMoney)		'指定期間終了時理論在庫金額, Money
	xSql = xSql & "     , ? AS 年月"
	Call xParameterList.AddVarchar(xTargetDate, 60)     '指定期間, varchar(60)
	xSql = xSql & "     , CASE WHEN ROW_NUMBER() OVER( "
	xSql = xSql & "             PARTITION BY 入出庫日 "
	xSql = xSql & "             ORDER BY 入出庫日 DESC, 区分 DESC "
    xSql = xSql & "  ) = 1 THEN 1 ELSE 0 END "          '明細罫線出力ﾌﾗｸﾞ
	xSql = xSql & " FROM ("
	xSql = xSql & asMakeSql_NyuSyukko(xParameterList)   '仕入入庫.生産入庫.本部振替入庫.入力出庫.売上出庫.生産出庫.本部振替出庫.移動出庫.ﾒﾆｭｰ廃棄出庫.食材廃棄出庫.棚卸出庫
	xSql = xSql & " ) WK_TBL "
    xSql = xSql & " INNER JOIN M_店舗 "
	xSql = xSql & "        ON M_店舗.企業CD = WK_TBL.企業CD "
	xSql = xSql & "       AND M_店舗.店舗CD = WK_TBL.店舗CD "
    xSql = xSql & " LEFT JOIN M_部門 "
	xSql = xSql & "        ON M_部門.企業CD = WK_TBL.企業CD "
	xSql = xSql & "       AND M_部門.店舗CD = WK_TBL.店舗CD "
	xSql = xSql & "       AND M_部門.部門CD = WK_TBL.部門CD "
	xSql = xSql & xJoinSql

	xSql = xSql & " GROUP BY"
	xSql = xSql & "       入出庫日"
	xSql = xSql & "     , 区分"
	xSql = xSql & "     , 区分名称"
	xSql = xSql & "     , WK_企業_L.企業CD"
	xSql = xSql & "     , WK_企業_L.企業略称"
	xSql = xSql & " , " & xItemKigyoL_CD
	xSql = xSql & " , " & xItemKigyoL_NM
	If xItemKigyoR_NM <> "NULL" Then
		xSql = xSql & " , " & xItemKigyoR_NM
	End If
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , M_部門.部門名称"

	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintDataCnt, "afInsertPreviewDataList_Shokuzai(preview_nyushukko_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function    
    End If
   
	Set xParameterList = Nothing
	afInsertPreviewDataList_Shokuzai = True

End Function


Function asMakeSql_NyuSyukko(ByRef rParameterList)
'************************************************************************
'*  関数名      : Sub asMakeSql_NyuSyukko() 
'*  機能概要    : 各入出庫項目のSQL作成
'*  引数        : rParameterList : パタメータ
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
	Dim xSql

    '--------------------------------------------------------
    ' 仕入入庫
    '--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT S_仕入伝票HF.精算仕入日 AS 入出庫日" 
	xSql = xSql & "     , ? AS 区分"
	Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_SHIIRE, 2, 0)               '区分, Numeric(2)
	xSql = xSql & "     , '仕入' as 区分名称"
	xSql = xSql & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分=1"
	xSql = xSql & "                THEN -S_仕入伝票MF.仕入数量"
	xSql = xSql & "                ELSE S_仕入伝票MF.仕入数量"
	xSql = xSql & "            END ) AS 数量"
	xSql = xSql & "     , SUM(CASE WHEN S_仕入伝票HF.伝票区分=1"
	xSql = xSql & "                THEN -S_仕入伝票MF.店舗仕入金額"
	xSql = xSql & "                ELSE S_仕入伝票MF.店舗仕入金額"
	xSql = xSql & "            END ) AS 金額"
	xSql = xSql & "     , S_仕入伝票HF.企業CD"
	xSql = xSql & "     , S_仕入伝票HF.店舗CD"
	xSql = xSql & "     , S_仕入伝票HF.部門CD"
	xSql = xSql & "  FROM (S_仕入伝票MF"
	xSql = xSql & "  LEFT JOIN S_仕入伝票HF" 
	xSql = xSql & "    ON (S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD)"
	xSql = xSql & "   AND (S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号)" 
	'経費科目在庫計上区分 = 0の場合のみ、科目CD <> 経費科目 の伝票のみ抽出
	If apintKeihiZaikoKeijoKbn = 0 Then
    	xSql = xSql & "  INNER JOIN M_科目" 
	    xSql = xSql & "    ON (S_仕入伝票HF.企業CD = M_科目.企業CD"
	    xSql = xSql & "   AND S_仕入伝票HF.科目CD = M_科目.科目CD" 
	    xSql = xSql & "   AND M_科目.経費区分 <> 1)" 
	End If
	xSql = xSql & ")"
	xSql = xSql & " WHERE S_仕入伝票MF.企業食材CD = ? "
	xSql = xSql & "   AND S_仕入伝票HF.企業CD= ? "
	xSql = xSql & "   AND S_仕入伝票HF.店舗CD= ? "
	xSql = xSql & "   AND S_仕入伝票HF.部門CD= ? "
	xSql = xSql & "   AND S_仕入伝票HF.精算仕入日>= ? "
	xSql = xSql & "   AND S_仕入伝票HF.精算仕入日<= ? "
	Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)                   '企業食材CD, varchar(13)
	Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)                         '企業CD, Numeric(8)
	Call rParameterList.AddNumeric(apintTenpoCd, 4, 0)                         '店舗CD, Numeric(4,0)
	Call rParameterList.AddNumeric(apintBumonCd, 4, 0)                         '部門CD, Numeric(4,0)
	Call rParameterList.AddVarchar(apdateTargetDateFrom, 10)                   '精算仕入日From, varchar(10)  
	Call rParameterList.AddVarchar(apdateTargetDateTo, 10)                     '精算仕入日To, varchar(10)
	xSql = xSql & " GROUP BY S_仕入伝票HF.精算仕入日"
	xSql = xSql & "     , S_仕入伝票HF.企業CD"
	xSql = xSql & "     , S_仕入伝票HF.店舗CD"
	xSql = xSql & "     , S_仕入伝票HF.部門CD"
	
	xSql = xSql & " UNION "
    '--------------------------------------------------------
    ' 生産入庫
    '--------------------------------------------------------
    xSql = xSql & "SELECT G_生産入庫F.生産日 AS 入出庫日"
    xSql = xSql & "     , ? as 区分"
    Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_SEISAN, 2, 0)        '区分, Numeric(2)
    xSql = xSql & "     , '生産' as 区分名称"
    xSql = xSql & "     , SUM(G_生産入庫F.入庫数量) as 数量"
    xSql = xSql & "     , SUM(G_生産入庫F.入庫金額) as 金額"
    xSql = xSql & "     , G_生産入庫F.企業CD "
    xSql = xSql & "     , G_生産入庫F.店舗CD "
    xSql = xSql & "     , G_生産入庫F.部門CD "
    xSql = xSql & " FROM G_生産入庫F"
    xSql = xSql & " INNER JOIN WTG_在庫照会_実績"
    xSql = xSql & "         ON WTG_在庫照会_実績.SESSIONID  = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.作成日時    = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.サーバー名 = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.企業CD = G_生産入庫F.企業CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.店舗CD = G_生産入庫F.店舗CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.部門CD = G_生産入庫F.部門CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.企業食材CD = G_生産入庫F.企業食材CD"
	Call rParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call rParameterList.AddVarchar(cfGetServerName(), 19)           'サーバー名, varchar(20)
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & "         ON M_店舗.企業CD = G_生産入庫F.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = G_生産入庫F.店舗CD " 
    xSql = xSql & " WHERE G_生産入庫F.企業食材CD=?"
    xSql = xSql & "   AND G_生産入庫F.企業CD= ? "
    xSql = xSql & "   AND G_生産入庫F.生産日>= ? " 
    xSql = xSql & "   AND G_生産入庫F.生産日<= ? "  
    xSql = xSql & "   AND G_生産入庫F.店舗CD= ? "
    xSql = xSql & "   AND G_生産入庫F.部門CD= ? "
    Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)            '企業食材CD, varchar(13)
    Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)			        '企業CD, Numeric(8)
    Call rParameterList.AddVarchar(apdateTargetDateFrom, 10)            '対象日From, varchar(10)
    Call rParameterList.AddVarchar(apdateTargetDateTo, 10)              '対象日To, varchar(10)
    Call rParameterList.AddNumeric(apintTenpoCd, 4, 0)			        '店舗CD, Numeric(4,0)
    Call rParameterList.AddNumeric(apintBumonCd, 4, 0)			        '部門CD, Numeric(4,0)
    xSql = xSql & " GROUP BY G_生産入庫F.生産日"
    xSql = xSql & "        , 店舗区分"
    xSql = xSql & "        , G_生産入庫F.企業CD "
    xSql = xSql & "        , G_生産入庫F.店舗CD "
    xSql = xSql & "        , G_生産入庫F.部門CD "

	
	xSql = xSql & " UNION "
    '--------------------------------------------------------
    ' 本部振替入庫・移動入庫
    '--------------------------------------------------------
    xSql = xSql & "SELECT G_振替F.振替日 AS 入出庫日"
    If apintTaisyoTenpoKbn = 0 Then
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 THEN ? ELSE ? END AS 区分 "
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 THEN '移動' ELSE '本振' END AS 区分名称"
        xSql = xSql & "     , SUM(G_振替F.振替数量) AS 数量"
        xSql = xSql & "     , SUM(G_振替F.振替金額) AS 金額"
        Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_IDO, 2, 0)               '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_HURIKAE, 2, 0)           '区分, Numeric(2)
    Else 
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 "
        xSql = xSql & "            THEN CASE WHEN 店舗区分=0 THEN ? ELSE ? END"
        xSql = xSql & "            ELSE CASE WHEN 店舗区分=0 THEN ? ELSE ? END END AS 区分 "
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 "
        xSql = xSql & "            THEN CASE WHEN 店舗区分=0 THEN '本振' ELSE '移動' END"
        xSql = xSql & "            ELSE '本振' END AS 区分 "
        xSql = xSql & "     , CASE WHEN 店舗区分=0 THEN -1 * SUM(G_振替F.振替数量) ELSE SUM(G_振替F.振替数量) END AS 数量 "
        xSql = xSql & "     , CASE WHEN 店舗区分=0 THEN -1 * SUM(G_振替F.振替金額) ELSE SUM(G_振替F.振替金額) END AS 金額 "
        Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_IDO, 2, 0)               '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_IDO, 2, 0)               '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_HURIKAE, 2, 0)           '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_HURIKAE, 2, 0)           '区分, Numeric(2)
    End If	
    xSql = xSql & "    , G_振替F.企業CD "
    xSql = xSql & "    , G_振替F.振替先店舗CD "
    xSql = xSql & "    , G_振替F.振替先部門CD "
    xSql = xSql & " FROM G_振替F"
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & "         ON M_店舗.企業CD = G_振替F.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = G_振替F.振替元店舗CD " 
    xSql = xSql & " WHERE G_振替F.企業食材CD=?"
    xSql = xSql & "   AND G_振替F.企業CD= ? "
    xSql = xSql & "   AND G_振替F.振替日>= ? " 
    xSql = xSql & "   AND G_振替F.振替日<= ? "  
    xSql = xSql & "   AND G_振替F.振替先店舗CD= ? "
    xSql = xSql & "   AND G_振替F.振替元店舗CD>=0"
    xSql = xSql & "   AND G_振替F.振替先部門CD= ? "
    xSql = xSql & "   AND G_振替F.振替元部門CD>=0"
    Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)            '企業食材CD, varchar(13)
    Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)			        '企業CD, Numeric(8)
    Call rParameterList.AddVarchar(apdateTargetDateFrom, 10)            '対象日From, varchar(10)
    Call rParameterList.AddVarchar(apdateTargetDateTo, 10)              '対象日To, varchar(10)
    Call rParameterList.AddNumeric(apintTenpoCd, 4, 0)			        '店舗CD, Numeric(4,0)
    Call rParameterList.AddNumeric(apintBumonCd, 4, 0)			        '部門CD, Numeric(4,0)
    'G_振替Fからデータを取得する場合、科目cd <> 経費科目 のデータのみ抽出
    If apintKeihiZaikoKeijoKbn = 0 then
        xSql = xSql & "   AND G_振替F.科目CD  IN (SELECT 科目CD "
        xSql = xSql & "                             FROM M_科目 "
        xSql = xSql & "                            WHERE 企業CD = ? "
        xSql = xSql & "                              AND 経費区分 <> 1)"
        Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)			    '企業CD, Numeric(8)
    End If
    xSql = xSql & " GROUP BY G_振替F.振替日"
    xSql = xSql & "        , G_振替F.振替区分"
    xSql = xSql & "        , 店舗区分"
    xSql = xSql & "        , G_振替F.企業CD "
    xSql = xSql & "        , G_振替F.振替先店舗CD "
    xSql = xSql & "        , G_振替F.振替先部門CD "

	xSql = xSql & " UNION "
    '--------------------------------------------------------
    ' 売上出庫・生産出庫
    '--------------------------------------------------------
    xSql = xSql & "SELECT G_出庫F.出庫日 AS 入出庫日"
    xSql = xSql & "     , CASE WHEN G_出庫F.出庫区分=0 THEN ? "
    xSql = xSql & "            WHEN G_出庫F.出庫区分=2 THEN ? "
    xSql = xSql & "       END AS 区分"
    Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_URIAGE, 2, 0)        '区分, Numeric(2)
    Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_SEISAN, 2, 0)        '区分, Numeric(2)
    xSql = xSql & "     , CASE WHEN G_出庫F.出庫区分=0 THEN '売上' "
    xSql = xSql & "            WHEN G_出庫F.出庫区分=2 THEN '生産' "
    xSql = xSql & "       END AS 区分名称"
    xSql = xSql & "     , SUM(G_出庫F.出庫数量) as 数量"
    xSql = xSql & "     , SUM(G_出庫F.出庫金額) as 金額"
    xSql = xSql & "     , G_出庫F.企業CD "
    xSql = xSql & "     , G_出庫F.店舗CD "
    xSql = xSql & "     , G_出庫F.部門CD "
    xSql = xSql & " FROM G_出庫F"
    xSql = xSql & " INNER JOIN WTG_在庫照会_実績"
    xSql = xSql & "         ON WTG_在庫照会_実績.SESSIONID  = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.作成日時    = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.サーバー名 = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.企業CD = G_出庫F.企業CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.店舗CD = G_出庫F.店舗CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.部門CD = G_出庫F.部門CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.企業食材CD = G_出庫F.企業食材CD"
	Call rParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call rParameterList.AddVarchar(cfGetServerName(), 19)           'サーバー名, varchar(20)
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & "        ON M_店舗.企業CD = G_出庫F.企業CD "
    xSql = xSql & "       AND M_店舗.店舗CD = G_出庫F.店舗CD " 
    xSql = xSql & " WHERE G_出庫F.企業食材CD=?"
    xSql = xSql & "   AND G_出庫F.企業CD= ? "
    xSql = xSql & "   AND G_出庫F.出庫日>= ? " 
    xSql = xSql & "   AND G_出庫F.出庫日<= ? "  
    xSql = xSql & "   AND G_出庫F.店舗CD= ? "
    xSql = xSql & "   AND G_出庫F.部門CD= ? "
    xSql = xSql & "   AND G_出庫F.出庫区分 <> 1 "
    Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)            '企業食材CD, varchar(13)
    Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)			        '企業CD, Numeric(8)
    Call rParameterList.AddVarchar(apdateTargetDateFrom, 10)            '対象日From, varchar(10)
    Call rParameterList.AddVarchar(apdateTargetDateTo, 10)              '対象日To, varchar(10)
    Call rParameterList.AddNumeric(apintTenpoCd, 4, 0)			        '店舗CD, Numeric(4,0)
    Call rParameterList.AddNumeric(apintBumonCd, 4, 0)			        '部門CD, Numeric(4,0)
    xSql = xSql & " GROUP BY G_出庫F.出庫日"
    xSql = xSql & "        , G_出庫F.出庫区分"
    xSql = xSql & "        , 店舗区分"
    xSql = xSql & "        , G_出庫F.企業CD "
    xSql = xSql & "        , G_出庫F.店舗CD "
    xSql = xSql & "        , G_出庫F.部門CD "            
	
	xSql = xSql & " UNION "
    '--------------------------------------------------------
    ' 本部振替出庫・移動出庫
    '--------------------------------------------------------
    xSql = xSql & "SELECT G_振替F.振替日 AS 入出庫日"
    If apintTaisyoTenpoKbn = 0 Then
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 "
        xSql = xSql & "            THEN CASE WHEN 店舗区分=0 THEN ? ELSE ? END"
        xSql = xSql & "            ELSE CASE WHEN 店舗区分=0 THEN ? ELSE ? END END AS 区分 "
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 "
        xSql = xSql & "            THEN CASE WHEN 店舗区分=0 THEN '移動' ELSE '本振' END"
        xSql = xSql & "            ELSE '本振' END AS 区分名称 "
        xSql = xSql & "     , CASE WHEN 店舗区分=0 THEN SUM(G_振替F.振替数量) ELSE -1 * SUM(G_振替F.振替数量) END AS 数量 "
        xSql = xSql & "     , CASE WHEN 店舗区分=0 THEN SUM(G_振替F.振替金額) ELSE -1 * SUM(G_振替F.振替金額) END AS 金額 "
        Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_IDO, 2, 0)               '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_IDO, 2, 0)               '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_HURIKAE, 2, 0)           '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_NYUKO_HURIKAE, 2, 0)           '区分, Numeric(2)
    Else 
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 THEN ? ELSE ? END AS 区分 "
        xSql = xSql & "     , CASE WHEN G_振替F.振替区分=1 THEN '移動' ELSE '本振' END AS 区分名称"
        xSql = xSql & "     , SUM(G_振替F.振替数量) AS 数量"
        xSql = xSql & "     , SUM(G_振替F.振替金額) AS 金額"
        Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_IDO, 2, 0)               '区分, Numeric(2)
        Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_HURIKAE, 2, 0)           '区分, Numeric(2)
    End If
    xSql = xSql & " , G_振替F.企業CD "
    xSql = xSql & " , G_振替F.振替元店舗CD "
    xSql = xSql & " , G_振替F.振替元部門CD "
    xSql = xSql & " FROM G_振替F"
    xSql = xSql & " INNER JOIN WTG_在庫照会_実績"
    xSql = xSql & "         ON WTG_在庫照会_実績.SESSIONID  = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.作成日時    = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.サーバー名 = ?"
    xSql = xSql & "        AND WTG_在庫照会_実績.企業CD = G_振替F.企業CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.店舗CD = G_振替F.振替元店舗CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.部門CD = G_振替F.振替元部門CD"
    xSql = xSql & "        AND WTG_在庫照会_実績.企業食材CD = G_振替F.企業食材CD"
	Call rParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	
	Call rParameterList.AddVarchar(cfGetServerName(), 19)           'サーバー名, varchar(20)
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & "         ON M_店舗.企業CD = G_振替F.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = G_振替F.振替先店舗CD " 
    'G_振替Fからデータを取得する場合、科目cd <> 経費科目 のデータのみ抽出
    If apintKeihiZaikoKeijoKbn = 0 Then
        xSql = xSql & " LEFT JOIN S_振替伝票HF "
        xSql = xSql & "   ON S_振替伝票HF.企業CD = G_振替F.企業CD"
        xSql = xSql & "  AND S_振替伝票HF.振替伝票番号 = G_振替F.振替伝票番号"
        xSql = xSql & " INNER JOIN M_科目"
        xSql = xSql & "    ON M_科目.企業CD = G_振替F.企業CD"
        xSql = xSql & "   AND M_科目.科目CD = CASE WHEN S_振替伝票HF.振替元科目CD = 0"
        xSql = xSql & "                            THEN WTG_在庫照会_実績.科目CD"
        xSql = xSql & "                            ELSE ISNULL(S_振替伝票HF.振替元科目CD, G_振替F.科目CD)"
        xSql = xSql & "                        END "
        xSql = xSql & "   AND M_科目.経費区分 <> 1"
    End If
    xSql = xSql & " WHERE G_振替F.企業食材CD=?"
    xSql = xSql & "   AND G_振替F.企業CD= ? "
    xSql = xSql & "   AND G_振替F.振替日>= ? " 
    xSql = xSql & "   AND G_振替F.振替日<= ? "  
    xSql = xSql & "   AND G_振替F.振替元店舗CD= ? "
    xSql = xSql & "   AND G_振替F.振替先店舗CD>=0"
    xSql = xSql & "   AND G_振替F.振替元部門CD= ? "
    xSql = xSql & "   AND G_振替F.振替先部門CD>=0"
    Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)            '企業食材CD, varchar(13)
    Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)			        '企業CD, Numeric(8)
    Call rParameterList.AddVarchar(apdateTargetDateFrom, 10)            '対象日From, varchar(10)
    Call rParameterList.AddVarchar(apdateTargetDateTo, 10)              '対象日To, varchar(10)
    Call rParameterList.AddNumeric(apintTenpoCd, 4, 0)			        '店舗CD, Numeric(4,0)
    Call rParameterList.AddNumeric(apintBumonCd, 4, 0)			        '部門CD, Numeric(4,0)
    xSql = xSql & " GROUP BY  G_振替F.振替日"
    xSql = xSql & "         , G_振替F.振替区分"
    xSql = xSql & "         , 店舗区分"
    xSql = xSql & "         , G_振替F.企業CD "
    xSql = xSql & "         , G_振替F.振替元店舗CD "
    xSql = xSql & "         , G_振替F.振替元部門CD "
	
	xSql = xSql & " UNION "
    '--------------------------------------------------------
    ' ﾒﾆｭｰ廃棄出庫・食材廃棄出庫
    '--------------------------------------------------------
    xSql = xSql & "SELECT G_食材廃棄F.廃棄日 AS 入出庫日"
    xSql = xSql & "    , CASE WHEN G_食材廃棄F.廃棄区分=0 "
    xSql = xSql & "           THEN ? ELSE ? END AS 区分"
    Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_MENU_HAIKI, 2, 0)    '区分, Numeric(2)
    Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_SYOKUZAI_HAIKI, 2, 0)'区分, Numeric(2)
    xSql = xSql & "    , CASE WHEN G_食材廃棄F.廃棄区分=0 "
    xSql = xSql & "           THEN 'メ廃' ELSE '食廃' END AS 区分名称"
    xSql = xSql & "    , SUM(G_食材廃棄F.廃棄数量) as 数量"
    xSql = xSql & "    , SUM(G_食材廃棄F.廃棄金額) as 金額"
    xSql = xSql & "    , G_食材廃棄F.企業CD "
    xSql = xSql & "    , G_食材廃棄F.店舗CD "
    xSql = xSql & "    , G_食材廃棄F.部門CD "
    xSql = xSql & " FROM G_食材廃棄F"
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & "         ON M_店舗.企業CD = G_食材廃棄F.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = G_食材廃棄F.店舗CD " 
    xSql = xSql & " WHERE G_食材廃棄F.企業食材CD=?"
    xSql = xSql & "   AND G_食材廃棄F.企業CD= ? "
    xSql = xSql & "   AND G_食材廃棄F.廃棄日>= ? " 
    xSql = xSql & "   AND G_食材廃棄F.廃棄日<= ? "  
    xSql = xSql & "   AND G_食材廃棄F.店舗CD= ? "
    xSql = xSql & "   AND G_食材廃棄F.部門CD= ? "
    Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)            '企業食材CD, varchar(13)
    Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)			        '企業CD, Numeric(8)
    Call rParameterList.AddVarchar(apdateTargetDateFrom, 10)            '対象日From, varchar(10)
    Call rParameterList.AddVarchar(apdateTargetDateTo, 10)              '対象日To, varchar(10)
    Call rParameterList.AddNumeric(apintTenpoCd, 4, 0)			        '店舗CD, Numeric(4,0)
    Call rParameterList.AddNumeric(apintBumonCd, 4, 0)			        '部門CD, Numeric(4,0)
    xSql = xSql & " GROUP BY G_食材廃棄F.廃棄日"
    xSql = xSql & "        , G_食材廃棄F.廃棄区分"
    xSql = xSql & "        , 店舗区分"
    xSql = xSql & "        , G_食材廃棄F.企業CD "
    xSql = xSql & "        , G_食材廃棄F.店舗CD "
    xSql = xSql & "        , G_食材廃棄F.部門CD "

	xSql = xSql & " UNION "
    '--------------------------------------------------------
    ' 棚卸出庫
    '--------------------------------------------------------
	xSql = xSql & "SELECT G_棚卸F.年月日 AS 入出庫日"
    xSql = xSql & "    , ? as 区分"
    Call rParameterList.AddNumeric(P_CON_KBN_SHUKO_TANAOROSHI, 2, 0)    '区分, Numeric(2)
    xSql = xSql & "    , '棚卸' as 区分名称"
    xSql = xSql & "    , ? - SUM(G_棚卸F.棚卸数) as 数量"
    Call rParameterList.AddMoney(apcurZenzanNum)                        '指定期間前理論在庫数, Money
    xSql = xSql & "    , ? - SUM(G_棚卸F.棚卸金額) as 金額"
    Call rParameterList.AddMoney(apcurZenzanMoney)                      '指定期間前理論在庫金額, Money
    xSql = xSql & "    , G_棚卸F.企業CD "
    xSql = xSql & "    , G_棚卸F.店舗CD "
    xSql = xSql & "    , G_棚卸F.部門CD "
    xSql = xSql & " FROM G_棚卸F"
    xSql = xSql & " INNER JOIN M_店舗 ON M_店舗.企業CD = G_棚卸F.企業CD "
    xSql = xSql & "        AND M_店舗.店舗CD = G_棚卸F.店舗CD " 
    xSql = xSql & " WHERE G_棚卸F.企業食材CD=?"
    xSql = xSql & "   AND G_棚卸F.企業CD= ? "
    xSql = xSql & "   AND G_棚卸F.年月日>= ? " 
    xSql = xSql & "   AND G_棚卸F.年月日<= ? "  
    xSql = xSql & "   AND G_棚卸F.店舗CD= ? "
    xSql = xSql & "   AND G_棚卸F.部門CD= ? "
    Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)            '企業食材CD, varchar(13)
    Call rParameterList.AddNumeric(aplngKigyoCD, 8, 0)			        '企業CD, Numeric(8)
    Call rParameterList.AddVarchar(apdateTargetDateFrom, 10)            '対象日From, varchar(10)
    Call rParameterList.AddVarchar(apdateTargetDateTo, 10)              '対象日To, varchar(10)
    Call rParameterList.AddNumeric(apintTenpoCd, 4, 0)			        '店舗CD, Numeric(4,0)
    Call rParameterList.AddNumeric(apintBumonCd, 4, 0)			        '部門CD, Numeric(4,0)
    xSql = xSql & " GROUP BY G_棚卸F.年月日"
    xSql = xSql & "       , 店舗区分"
    xSql = xSql & "       , G_棚卸F.企業CD "
    xSql = xSql & "       , G_棚卸F.店舗CD "
    xSql = xSql & "       , G_棚卸F.部門CD "
	
    asMakeSql_NyuSyukko = xSql
End Function

Function afUpdatePreviewDataList_Shokuzai_Tana()
'************************************************************************
'*  関数名      : Function afUpdatePreviewDataList_Shokuzai_Tana
'*  機能概要    : 帳票表示用ワーク更新(棚卸数・棚卸金額)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
	'SQL文(表示用リスト取得)
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx

	afUpdatePreviewDataList_Shokuzai_Tana = False

    '--------------------------------------------------------
    ' 棚卸日取得処理
    '--------------------------------------------------------
    If Not(afGetTanaDate(xTempCnt, xTempTbl)) Then
        Exit Function
    End If
    
    If xTempCnt = 0 Then
    '棚卸日取得できなかったら、棚卸項目更新必要なし
        afUpdatePreviewDataList_Shokuzai_Tana = True
        Exit Function
    End If
    
    For xIdx = 0 To Ubound(xTempTbl,2)
        '--------------------------------------------------------
        ' 棚卸項目更新処理
        '--------------------------------------------------------
        If Not(afUpdateTanaData(xTempTbl(0, xIdx))) Then
            Exit Function
        End If
    Next
    
	afUpdatePreviewDataList_Shokuzai_Tana = True

End Function

Function afGetTanaDate(ByRef rTempCnt, ByRef rTempTbl)
'************************************************************************
'*  関数名		: Function afGetTanaDate()
'*  機能概要	: 棚卸日取得処理
'*  引数		: rTempCnt : 取得件数
'*              : rTempTbl : 取得配列
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xResultCode

	afGetTanaDate = False
	
   Set xParameterList = New ParameterList

    xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "  入出庫日 "
	xSql = xSql & "  FROM [SVG_食材入出庫明細_2015] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ? "
	xSql = xSql & "   AND [作成日時] =  ? "
	xSql = xSql & "   AND [サーバー名] = ? "
	xSql = xSql & "   AND [区分] = ? "
    xSql = xSql & " ORDER BY [入出庫日], [区分]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrSystemdate, 19)                 '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)               'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(P_CON_KBN_SHUKO_TANAOROSHI, 2, 0)    '区分, Numeric(2)
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rTempCnt, rTempTbl, "afGetTanaDate(preview_nyushukko_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	
	Set xParameterList = Nothing
	afGetTanaDate = True
	
End Function

Function afUpdateTanaData(ByVal vTanaDate)
'************************************************************************
'*  関数名		: Function afUpdateTanaData()
'*  機能概要	: 棚卸項目更新処理
'*  引数		: vTanaDate : 棚卸日
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xTempCnt
    Dim xResultCode
	afUpdateTanaData = False
	
    Set xParameterList = New ParameterList
    'UPDATE句
    xSql = ""
    xSql = xSql & "UPDATE SVG_食材入出庫明細_2015"
    xSql = xSql & "   SET 数量 = 数量 + 棚卸数"
    xSql = xSql & "      ,金額 = 金額 + 棚卸金額 "
    xSql = xSql & " FROM ("
    xSql = xSql & "     SELECT"
    xSql = xSql & "         IsNull(SUM(CASE WHEN 区分 < 4 THEN 数量 ELSE (-数量) END),0) 棚卸数 "
    xSql = xSql & "       , IsNull(SUM(CASE WHEN 区分 < 4 THEN 金額 ELSE (-金額) END),0) 棚卸金額 "
    xSql = xSql & "     FROM SVG_食材入出庫明細_2015"
    xSql = xSql & "     WHERE SESSIONID = ? "
    xSql = xSql & "       AND 作成日時 = ? "
    xSql = xSql & "       AND サーバー名 = ?"
    xSql = xSql & "       AND 入出庫日 >= ? "
    xSql = xSql & "       AND 入出庫日 <= ? "
    xSql = xSql & "       AND NOT(区分 = 99 And 入出庫日 = ? )"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSystemdate, 19)                        '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                      'サーバ名, varchar(20)
    Call xParameterList.AddVarchar(apdateTargetDateFrom, 10)                   '入出庫日From, varchar(10)
    Call xParameterList.AddVarchar(vTanaDate, 10)                              '棚卸入出庫日, varchar(10)  
    Call xParameterList.AddVarchar(vTanaDate, 10)                              '棚卸入出庫日, varchar(10)  
    xSql = xSql & " ) SUBTABLE"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & "   AND 作成日時 = ?"
    xSql = xSql & "   AND サーバー名 = ?"
    xSql = xSql & "   AND 区分 = 99"
    xSql = xSql & "   AND 入出庫日 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSystemdate, 19)                        '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                      'サーバ名, varchar(20)
    Call xParameterList.AddVarchar(vTanaDate, 10)                              '棚卸入出庫日, varchar(10)  

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateTanaData(preview_nyushukko_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function    
    End If
	
	Set xParameterList = Nothing
	afUpdateTanaData = True
	
End Function

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19  新規作成 by 安田
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"表示対象データはありませんでした。"
        xMessage = "表示対象データはありません。"
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラー"
        xMessage = MSG_ERR057
    End Select
    
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strMessage"       : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
