<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../ter220/const.asp"-->
<!--#INCLUDE FILE="../ter220/default_vbs.asp"-->
<!--#INCLUDE FILE="../ter220/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : preview_ajax.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : 縦の帳票も横の帳票もこのファイルで同じように処理するが、
'*              : 最終的にAjaxコールバックから呼ばれるpop_pdf.asp内で処理が分岐する
'*  更新履歴    : Rev 14.10.3  新規作成 by 安田
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 24hシフトの時間帯判定バグ対応 by 吉村
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
	'■変数宣言
	Dim bHeaderAdded		'SendHTMLHeader内で使用するグローバル変数・
	Dim apstrPdfType		'"ter220_1"：時間表示、"ter220_2":ｼﾌﾄﾊﾟﾀｰﾝ表示
	Dim apstrPdfName		'PDFファイル名
	Dim apstrMessage		'結果メッセージ（正常時は空文字）
	Dim apstrJugyoinName	'表示従業員名称

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName			= apRequestDataMap.GetStr("strLogName")
	apstrPdfType			= apRequestDataMap.GetStr("strPdfType")
	apstrPdfName			= ""

	'検索条件部
	apintKigyoCD			= apRequestDataMap.GetLng("idKigyoSelector",0)
	apstrTenpoCD			= apRequestDataMap.GetStr("idTenpoSelector")
	apstrBushoCD			= apRequestDataMap.GetStr("idBushoSelector")
	apintFcMode             = apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
	apintKikanShiteiMethod  = apRequestDataMap.GetInt("intKikanShiteiMethod", P_CON_GATUDO_SHITEI) '対象期間
	apstrKikanDateFrom		= apRequestDataMap.GetStr("dateKikanDateFrom")	         '期間指定(From)
	apstrKikanDateTo		= apRequestDataMap.GetStr("dateKikanDateTo")	         '期間指定(To)
	apstrKikanDateNissu		= apRequestDataMap.GetInt("dateKikanDateFrom_Kikan", 0)	 '期間指定(日数)
	apstrGatudoDate			= Left(apRequestDataMap.GetStr("dateGatudoDateFrom"),7)	 '月度
	apintSyukeiHyoji_Busho  = apRequestDataMap.GetInt("intSyukeiHyoji_Busho", 0)     '集計表示内容(部署計)
	apintSyukeiHyoji_Tenpo  = apRequestDataMap.GetInt("intSyukeiHyoji_Tenpo", 0)     '集計表示内容(店舗計)
	apintJugyoinKbnMethod   = apRequestDataMap.GetInt("intJugyoinKbnMethod", 2)      '従業員区分
	aplngJyugyoinCD			= apRequestDataMap.GetStr("txtJyugyoin")         	     '社員CD
	apintShiftHyojiKbnMethod   = apRequestDataMap.GetInt("intShiftHyojiKbnMethod", P_CON_SHIFTPATTERN_SHITEI)      'ｼﾌﾄ表示区分
	apstrWorkCreateDate		= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())	'←引数になければ、現在時刻をセット
	apstrKitenDay           = apRequestDataMap.GetStr("idSelect_Common_KitenDay")     '基点日
    
	'--------------------------------------------------
	' データ取得時アクセスログの出力
	'--------------------------------------------------
    Call csWriteAccessLog("期間シフト表")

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
	Call asCreateJSON_Preview()


Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xWhichRpt
	Dim objSvfAccessor
	Dim xintOuenFlg

	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrWorkCreateDate)
	End If

	'--------------------------------------------------
	' ワークデータ登録処理
	'--------------------------------------------------
	apstrMessage = MSG_ERR001
	If Not asWk_Insert() Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	' ワークデータ応援存在チェック
	'--------------------------------------------------
	If Not asOuenCheck(xintOuenFlg) Then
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
		xSql = xSql & " [SVE_ｼﾌﾄ表期間指定].*"
		xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,[SVE_ｼﾌﾄ表期間指定].企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,[SVE_ｼﾌﾄ表期間指定].店舗CD), 4) AS 改ページキー "
		If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
		'【月度】
			xSql = xSql & ", DATEDIFF(d, 年月日, DATEADD(m, 1, 年月日)) AS 日数 "
		Else
		'【期間指定】
			xSql = xSql & ", DATEDIFF(d, '" & apstrKikanDateFrom & "', '" & apstrKikanDateTo & "') + 1 AS 日数 "
		End If
		If (apintSyukeiHyoji_Busho = 1 And (aplngJyugyoinCD <> "" Or apintJugyoinKbnMethod <> P_CON_ALL_SHITEI)) _
		 OR (apintSyukeiHyoji_Tenpo = 1 And (aplngJyugyoinCD <> "" Or apintJugyoinKbnMethod <> P_CON_ALL_SHITEI Or apstrBushoCD <> "0")) Then
			xSql = xSql & ", 1 AS 絞り込みﾌﾗｸﾞ "
		Else
			xSql = xSql & ", 0 AS 絞り込みﾌﾗｸﾞ "
		End If
		xSql = xSql & " , [VM_店舗別勤怠設定].時間表示方法 "
	    xSql = xSql & "," & cfConvertDecimalToSexagesimalSql("[SVE_ｼﾌﾄ表期間指定].[ｼﾌﾄ時間]","ｼﾌﾄ時間_60進")
		xSql = xSql & " FROM [SVE_ｼﾌﾄ表期間指定] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] "
        xSql = xSql & "        ON [VM_店舗別勤怠設定].[企業CD] = [SVE_ｼﾌﾄ表期間指定].[企業CD] "
        xSql = xSql & "       AND [VM_店舗別勤怠設定].[店舗CD] = [SVE_ｼﾌﾄ表期間指定].[店舗CD] "
        xSql = xSql & " LEFT JOIN [M_店舗部署設定] "
        xSql = xSql & "        ON [M_店舗部署設定].[企業CD] = [SVE_ｼﾌﾄ表期間指定].[企業CD] "
        xSql = xSql & "       AND [M_店舗部署設定].[店舗CD] = [SVE_ｼﾌﾄ表期間指定].[店舗CD] "
        xSql = xSql & "       AND [M_店舗部署設定].[部署CD] = [SVE_ｼﾌﾄ表期間指定].[部署CD] "
		xSql = xSql & " WHERE [作成日時] = '" & apstrWorkCreateDate & "'"
        xSql = xSql & "   AND [SESSIONID] = '" & Session.SessionID & "'"
		xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = '" & cfGetServerName() & "'"
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ", CASE WHEN [VM_店舗別勤怠設定].部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END "
		xSql = xSql & ",[部署CD]"
		xSql = xSql & ",[社員区分]"
		xSql = xSql & ",[表示用社員CD]"


	'--------------------------------------------------------
	' データ存在チェック
	'--------------------------------------------------------
	Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Sub
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Sub
	End Select

	'--------------------------------------------------------
	' 帳票出力処理実行
	'--------------------------------------------------------
	Set objSvfAccessor = New SvfAccessor
	objSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
	objSvfAccessor.pSql = xSql
	objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	objSvfAccessor.AddItemAssign "応援説明ﾌﾗｸﾞ", xintOuenFlg
	
	apstrPdfName = objSvfAccessor.Execute()
	xWhichRpt = CLng(Request.QueryString("cboReport"))
	Call csOutputLogDebug("asMain_Preview(preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
	Set objSvfAccessor = Nothing

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrWorkCreateDate)
	End If

	If apstrPdfName = "" Then
		'出力エラー
		apstrMessage = MSG_ERR055
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
	Else
		'正常終了
		apstrMessage = ""
        '--------------------------------------------------
	    ' データ取得時アクセスログの出力
	    '--------------------------------------------------
        Call csWriteAccessLogSuccess("期間シフト表")
	End If

End Sub

Function asWk_Insert()
'************************************************************************
'*  関数名      : Function asWk_Insert()
'*  機能概要    : ワークデータ登録処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 追加修正 by 藤本
'************************************************************************
	Dim xIdx
		
	asWk_Insert = False
	
	'--------------------------------------------------------
	' 対象企業を取得する
	'--------------------------------------------------------
	If Not afSetOutputKigyo() Then
		Exit Function
	End If

	'--------------------------------------------------------
	' 従業員名称を取得する
	'--------------------------------------------------------
	If aplngJyugyoinCD <> "" Then
		If Not afGetJugyoinName(aparrKigyoDataTbl) Then
			Exit Function
		End If
	Else
		apstrJugyoinName = ""
	End If
	
	'--------------------------------------------------------
	' 対象期間取得(月度指定 And 従業員の絞り込みなし And 従業員区分:全員)
	'--------------------------------------------------------
	If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI And aplngJyugyoinCD = "" And apintJugyoinKbnMethod = P_CON_ALL_SHITEI Then
		If Not afGetTaisyoKikan() Then
			Exit Function
		End If
	End If
	
	If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
		apstrKikanDateNissu = 31
	End If

	'--------------------------------------------------------
	' 企業毎ループでワーク登録処理実行
	'--------------------------------------------------------
	For xIdx = 0 To (apintKigyoCdCnt - 1)
	   ' 対象社員(シフトデータ)を取得し、SVE_シフト表期間指定に登録する
		If Not afInsert_ShiftData(aparrKigyoDataTbl(0,xIdx)) Then
			Exit Function
		End If
	Next
	
	'--------------------------------------------------------
	' ｼﾌﾄ作成日時を更新する
	'--------------------------------------------------------
	If Not afUpdate_ShiftCreateData() Then
		Exit Function
	End If
	
	'--------------------------------------------------------
	' 対象社員のシフト日数とシフト時間帯を更新する
	'--------------------------------------------------------
	If Not afUpdateShiftData() Then
		Exit Function
	End If

	'--------------------------------------------------------
	' 対象社員の必要人数を更新する
	'--------------------------------------------------------
	If Not afUpdateNeedNum() Then
		Exit Function
	End If

	'--------------------------------------------------------
	' 時間帯・ﾊﾟﾀｰﾝごとに正味人数を登録する
	'--------------------------------------------------------
	If Not afInsert_ShomiNinzu() Then
		Exit Function
	End If

	'--------------------------------------------------------
	' 曜日区分を更新する
	'--------------------------------------------------------
	If Not afUpdateWeekKubun() Then
		Exit Function
	End If

	asWk_Insert = True

End Function

Function afGetTaisyoKikan()
'************************************************************************
'*  関数名      : Function afGetTaisyoKikan
'*  機能概要    : 勤怠基本情報取得(月度指定時)
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx

	afGetTaisyoKikan = False

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	'【FCｵｰﾅｰあり & FCｵｰﾅｰ準拠】=================
	xSql = xSql & " SELECT "
	xSql = xSql & "     締日 "
	xSql = xSql & "   , 月度ﾌﾗｸﾞ "
	xSql = xSql & "   , 締日PA "
	xSql = xSql & "   , 月度ﾌﾗｸﾞPA "
	xSql = xSql & " FROM M_勤怠基本 "
	xSql = xSql & "   LEFT JOIN M_店舗  "
	xSql = xSql & "     ON M_勤怠基本.企業CD = M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "   LEFT JOIN M_企業修正  "
	xSql = xSql & "     ON M_企業修正.企業CD = M_店舗.FCｵｰﾅｰ企業CD "
	If apintWkComType <> CON_TENPO Then
		xSql = xSql & "   INNER JOIN (  "
	 	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apintKigyoCD, apstrTenpoCD, xParameterList)
		xSql = xSql & "    ) AS WK_選択店舗  "
		xSql = xSql & "      ON M_店舗.企業CD = WK_選択店舗.企業CD  "
		xSql = xSql & "      AND M_店舗.店舗CD = WK_選択店舗.店舗CD  "
	End If
	xSql = xSql & " WHERE M_企業修正.FC店舗設定 = 1 "
	If apintWkComType = CON_TENPO Then
		xSql = xSql & "  AND M_店舗.企業CD = ?  "
		Call xParameterList.AddNumeric(apintKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
		xSql = xSql & "  AND M_店舗.店舗CD = ?  "
		Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)	'店舗CD…Numeric(4, 0)
	End If

	'【FCｵｰﾅｰあり & FCｵｰﾅｰ準拠でない】=================
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT "
	xSql = xSql & "     締日 "
	xSql = xSql & "   , 月度ﾌﾗｸﾞ "
	xSql = xSql & "   , 締日PA "
	xSql = xSql & "   , 月度ﾌﾗｸﾞPA "
	xSql = xSql & " FROM M_勤怠基本 "
	xSql = xSql & "   LEFT JOIN M_店舗  "
	xSql = xSql & "     ON M_勤怠基本.企業CD = M_店舗.企業CD "
	xSql = xSql & "   LEFT JOIN M_企業修正  "
	xSql = xSql & "     ON M_企業修正.企業CD = M_店舗.FCｵｰﾅｰ企業CD "
	If apintWkComType <> CON_TENPO Then
		xSql = xSql & "   INNER JOIN (  "
	 	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apintKigyoCD, apstrTenpoCD, xParameterList)
		xSql = xSql & "    ) AS WK_選択店舗  "
		xSql = xSql & "      ON M_店舗.企業CD = WK_選択店舗.企業CD  "
		xSql = xSql & "      AND M_店舗.店舗CD = WK_選択店舗.店舗CD  "
	End If
	xSql = xSql & " WHERE M_企業修正.FC店舗設定 = 0 "
	If apintWkComType = CON_TENPO Then
		xSql = xSql & "  AND M_店舗.企業CD = ?  "
		Call xParameterList.AddNumeric(apintKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
		xSql = xSql & "  AND M_店舗.店舗CD = ?  "
		Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)	'店舗CD…Numeric(4, 0)
	End If

	'【FCｵｰﾅｰなし】=================
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT "
	xSql = xSql & "     締日 "
	xSql = xSql & "   , 月度ﾌﾗｸﾞ "
	xSql = xSql & "   , 締日PA "
	xSql = xSql & "   , 月度ﾌﾗｸﾞPA "
	xSql = xSql & " FROM M_勤怠基本 "
	xSql = xSql & "   LEFT JOIN M_店舗  "
	xSql = xSql & "     ON M_勤怠基本.企業CD = M_店舗.企業CD "
	If apintWkComType <> CON_TENPO Then
		xSql = xSql & "   INNER JOIN (  "
	 	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apintKigyoCD, apstrTenpoCD, xParameterList)
		xSql = xSql & "    ) AS WK_選択店舗  "
		xSql = xSql & "      ON M_店舗.企業CD = WK_選択店舗.企業CD  "
		xSql = xSql & "      AND M_店舗.店舗CD = WK_選択店舗.店舗CD  "
	End If
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = 0 "
	If apintWkComType = CON_TENPO Then
		xSql = xSql & "  AND M_店舗.企業CD = ?  "
		Call xParameterList.AddNumeric(apintKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
		xSql = xSql & "  AND M_店舗.店舗CD = ?  "
		Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)	'店舗CD…Numeric(4, 0)
	End If
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCount, apintResultKintaiKihon, "afGetTaisyoKikan(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase apintResultKintaiKihon
			apstrMessage	   = MSG_INF007
			Set xParameterList = Nothing
			Exit Function
		Case Else
			'SQL_SUCCESS
			For xIdx = 0 To (xRcdCount - 1)
				If  CLng(apintResultKintaiKihon(0,xIdx)) <> CLng(apintResultKintaiKihon(2,xIdx)) _
			     Or CLng(apintResultKintaiKihon(1,xIdx)) <> CLng(apintResultKintaiKihon(3,xIdx)) Then
					apstrMessage	   = P_CON_MSG_KINTAISHIME
					Set xParameterList = Nothing
					Exit Function
				End If
			Next
	End Select

	Set xParameterList = Nothing
	afGetTaisyoKikan = True

End Function


Function afSetOutputKigyo()
'************************************************************************
'*  関数名      : Function afSetOutputKigyo()
'*  機能概要    : 出力対象企業の設定
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	Dim xArray

	afSetOutputKigyo = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT DISTINCT "
	xSql = xSql & " 表示企業CD AS 企業CD"

	Select Case CLng(apintFcMode)
	Case G_CON_FC_MODE_NORMAL
		xSql = xSql & " FROM MT_店舗選択表示"
	Case G_CON_FC_MODE_SEE
		xSql = xSql & " FROM MT_店舗選択表示_See"
	Case G_CON_FC_MODE_SER
		xSql = xSql & " FROM MT_店舗選択表示_Sor"
	Case G_CON_FC_MODE_SVR
		xSql = xSql & " FROM MT_店舗選択表示_Svr"
	End Select

	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)

	If CLng(apintFcMode) = G_CON_FC_MODE_SVR Then
		xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	End If

	If CStr(apintKigyoCD) <> "0" Then
		xSql = xSql & " AND 表示企業CD = ?"
		Call xParameterList.AddNumeric(apintKigyoCD, 8, 0)	'表示企業CD…Numeric(8, 0)
	End If
	
	If apintWkComType <> CON_TENPO Then
		If InStr("," & Trim(CStr(apstrTenpoCD)) & ",", ",0,") = 0 Then
			xArray = Split(apstrTenpoCD, ",")
			
			xSql = xSql & " AND 表示順 IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call xParameterList.AddNumeric(xArray(xIdx), 3, 0)		'表示順…Numeric(3, 0)
			Next
			xSql = xSql & ")"
		End If
	End If

	If CStr(apstrKitenDay) <> "" Then
		xSql = xSql & " AND 表示切替日 >= ?"
		Call xParameterList.AddVarchar(apstrKitenDay, 10)		'表示切替日…Varchar(10)
	End If
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintKigyoCdCnt, aparrKigyoDataTbl, "afSetOutputKigyo(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase aparrKigyoDataTbl
			apstrMessage	   = MSG_INF007
			Set xParameterList = Nothing
			Exit Function
	End Select

	Set xParameterList = Nothing
	afSetOutputKigyo = True

End Function


Function afInsert_ShiftData(ByVal vstrKigyoCD)
'************************************************************************
'*  関数名      : Function afInsert_ShiftData
'*  機能概要    : 対象社員(シフトデータ)を取得し、SVE_ｼﾌﾄ表期間指定に登録する
'*  引数        : vstrKigyoCD:企業CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xTenpoFlg

	'帳票設定取得用
	Dim xJoinSql
	Dim xItemKigyoL_CD
	Dim xItemKigyoL_NM
	Dim xItemKigyoR_NM
	Dim xItemTenpoNM

	afInsert_ShiftData = False

	'----------------------------------------------
	'　店舗ﾌﾗｸﾞ判断
	'----------------------------------------------
	If apintSyukeiHyoji_Tenpo = 1 And apintSyukeiHyoji_Busho = 1 Then
	'部署計+店舗計表示
		xTenpoFlg = 3
	ElseIf apintSyukeiHyoji_Tenpo = 1 Then
	'店舗計表示
		xTenpoFlg = 2
	ElseIf apintSyukeiHyoji_Busho = 1 Then
	'部署計表示
		xTenpoFlg = 1
	Else
	'表示なし
		xTenpoFlg = 0
	End If

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_店舗", "企業CD", "店舗CD" _
	                                  ,xJoinSql, xItemKigyoL_CD, xItemKigyoL_NM, xItemKigyoR_NM, xItemTenpoNM, False) Then
		Exit Function
	End If

	Set xParameterList = New ParameterList
	'SQL文

	xSql = xSql & ""
	xSql = xSql & " INSERT INTO SVE_ｼﾌﾄ表期間指定(  "
	xSql = xSql & "     作成日時 "
    xSql = xSql & "   , SESSIONID "
	xSql = xSql & "   , ｻｰﾊﾞｰ名 "
	xSql = xSql & "   , 企業CD "
	xSql = xSql & "   , 企業CDL "
	xSql = xSql & "   , 企業名称L "
	xSql = xSql & "   , 企業名称R "
	xSql = xSql & "   , 年月日 "
	xSql = xSql & "   , 店舗ﾌﾗｸﾞ "
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & "   , 店舗名称 "
	xSql = xSql & "   , 部署CD "
	xSql = xSql & "   , 部署名称 "
	xSql = xSql & "   , 社員CD "
	xSql = xSql & "   , 社員区分 "
	xSql = xSql & "   , 氏名 "
	xSql = xSql & "   , 入社年月日 "
	xSql = xSql & "   , 退社年月日 "
	xSql = xSql & "   , データ区分 "
	xSql = xSql & "   , 表示順 "
	xSql = xSql & "   , 応援ﾌﾗｸﾞ"
    xSql = xSql & "   , 表示用社員CD " 
	xSql = xSql & " )  "
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & " ? 作成日時"                                                '作成日時
    xSql = xSql & ",? SESSIONID"                                               'SESSIONID(0)
	xSql = xSql & ",? ｻｰﾊﾞｰ名 "                                                'ｻｰﾊﾞｰ名
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)
	xSql = xSql & ",人員配置.企業CD AS 企業CD"                                 '企業CD
	xSql = xSql & ", " & xItemKigyoL_CD & " 企業CDL "                          '企業CDL
	xSql = xSql & ", " & xItemKigyoL_NM & " 企業名称L "                        '企業名称L
	xSql = xSql & ", " & xItemKigyoR_NM & " 企業名称R "                        '企業名称R
	
	If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
	'【月度】
		xSql = xSql & ",CASE WHEN M_社員.社員区分 = 0"
		xSql = xSql & " THEN Left(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ),10)"
		xSql = xSql & " ELSE Left(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA),10)"
		xSql = xSql & " END AS 年月日"
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
	Else
	'【期間指定】
		xSql = xSql & ",? 年月日 "
		Call xParameterList.AddVarchar(apstrKikanDateFrom, 10)			            '年月日, varchar(10)
	End If
	xSql = xSql & ",? 店舗ﾌﾗｸﾞ "
	xSql = xSql & ",人員配置.店舗CD"
	xSql = xSql & ", " & xItemTenpoNM & " 店舗名称 "
	xSql = xSql & ",人員配置.部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",人員配置.社員CD"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",M_社員.氏名"
	xSql = xSql & ",M_社員.入社年月日"
	xSql = xSql & ",M_社員.退社年月日"
	xSql = xSql & ",0 ﾃﾞｰﾀ区分"
	xSql = xSql & ",0 表示順"
	xSql = xSql & ",MAX(応援ﾌﾗｸﾞ)"
    xSql = xSql & ",M_社員.表示用社員CD"
	Call xParameterList.AddNumeric(xTenpoFlg, 1, 0)				              	'店舗ﾌﾗｸﾞ,Numeric(1, 0)
	xSql = xSql & " FROM ( "
	xSql = xSql & "    SELECT "
	xSql = xSql & "         E_勤怠F.企業CD"
	xSql = xSql & "       , E_勤怠F.社員CD"
	xSql = xSql & "       , E_勤怠F.年月日"
	xSql = xSql & "       , E_勤怠F.店舗CD"
	xSql = xSql & "       , E_勤怠F.部署CD"
	xSql = xSql & "       , E_勤怠F.勤務区分"
	xSql = xSql & "       , 0 応援ﾌﾗｸﾞ"
	xSql = xSql & "    FROM E_勤怠F "
	xSql = xSql & "	   INNER JOIN ( "
	xSql = xSql & "         SELECT  企業CD"
	xSql = xSql & "               , 社員CD"
	xSql = xSql & "               , 年月日"
	xSql = xSql & "               , 店舗CD"
	xSql = xSql & "               , 部署CD"
	xSql = xSql & "               , 勤務区分 "
	xSql = xSql & "         FROM E_人員配置F "
	xSql = xSql & "        GROUP BY 企業CD"
	xSql = xSql & "                ,社員CD"
	xSql = xSql & "                ,年月日"
	xSql = xSql & "                ,店舗CD"
	xSql = xSql & "                ,部署CD"
	xSql = xSql & "                ,勤務区分 "
	xSql = xSql & "    ) E_人員配置F "
	xSql = xSql & "    ON E_勤怠F.企業CD = E_人員配置F.企業CD "
	xSql = xSql & "   AND E_勤怠F.店舗CD = E_人員配置F.店舗CD "
	xSql = xSql & "   AND E_勤怠F.部署CD = E_人員配置F.部署CD "
	xSql = xSql & "   AND E_勤怠F.年月日 = E_人員配置F.年月日 "
	xSql = xSql & "   AND E_勤怠F.社員CD = E_人員配置F.社員CD "
	xSql = xSql & "   AND E_勤怠F.勤務区分 = E_人員配置F.勤務区分 "
	xSql = xSql & "	UNION ALL "
	xSql = xSql & "	    SELECT E_応援F.企業CD"
	xSql = xSql & "          , E_応援F.社員CD"
	xSql = xSql & "          , E_応援F.年月日"
	xSql = xSql & "          , E_応援F.店舗CD"
	xSql = xSql & "          , E_応援F.部署CD "
	xSql = xSql & "          , 0 勤務区分"
	xSql = xSql & "          , 1 応援ﾌﾗｸﾞ"
	xSql = xSql & "	     FROM E_応援F "
	xSql = xSql & "		 INNER JOIN E_勤怠F "
	xSql = xSql & "      ON E_応援F.企業CD = E_勤怠F.企業CD "
	xSql = xSql & "      AND E_応援F.年月日 = E_勤怠F.年月日 "
	xSql = xSql & "      AND E_応援F.社員CD = E_勤怠F.社員CD "
	xSql = xSql & "  ) 人員配置  "
	
	xSql = xSql & "   LEFT JOIN M_店舗 "
	xSql = xSql & "     ON 人員配置.企業CD = M_店舗.企業CD  "
	xSql = xSql & "     AND 人員配置.店舗CD = M_店舗.店舗CD  "
	If apintWkComType <> CON_TENPO Then
		xSql = xSql & "    INNER JOIN (  "
	 	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vstrKigyoCD, apstrTenpoCD, xParameterList)
		xSql = xSql & "    ) AS WK_選択店舗  "
		xSql = xSql & "      ON M_店舗.企業CD = WK_選択店舗.企業CD  "
		xSql = xSql & "     AND M_店舗.店舗CD = WK_選択店舗.店舗CD  "
	End If
	xSql = xSql & "   LEFT JOIN M_部署 "
	xSql = xSql & "     ON 人員配置.企業CD = M_部署.企業CD  "
	xSql = xSql & "    AND 人員配置.部署CD = M_部署.部署CD  "
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON 人員配置.企業CD = M_社員.企業CD  "
	xSql = xSql & "    AND 人員配置.社員CD = M_社員.社員CD  "
	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 勤務区分  "
	xSql = xSql & "     ON 人員配置.企業CD    = 勤務区分.企業CD  "
	xSql = xSql & "    AND 人員配置.店舗CD    = 勤務区分.店舗CD  "
	xSql = xSql & "    AND 人員配置.勤務区分  = 勤務区分.区分 "
	xSql = xSql & "   LEFT JOIN M_企業修正 AS FC判定用企業修正 "
	xSql = xSql & "     ON FC判定用企業修正.企業CD = M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "    AND FC判定用企業修正.FC店舗設定 = 1 "
	xSql = xSql & "   LEFT JOIN M_勤怠基本 "
	xSql = xSql & "     ON M_勤怠基本.企業CD = ISNULL(FC判定用企業修正.企業CD, 人員配置.企業CD) "
	xSql = xSql &  xJoinSql
	
	xSql = xSql & " WHERE "
	xSql = xSql & "       人員配置.企業CD = ? "
	Call xParameterList.AddNumeric(vstrKigyoCD, 8, 0)							'企業CD, Numeric(8)

	If aplngJyugyoinCD <> "" Then
		xSql = xSql & "   AND M_社員.表示用社員CD = ? "
		Call xParameterList.AddNumeric(Clng(aplngJyugyoinCD), 8, 0)			    '社員CD, Numeric(8)
	End If
	If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
	'【月度指定】
		xSql = xSql & "AND 人員配置.年月日  >= CASE WHEN M_社員.社員区分 = 0"
		xSql = xSql & " THEN Left(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ),10)"
		xSql = xSql & " ELSE Left(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA),10)"
		xSql = xSql & " END "
		xSql = xSql & "AND 人員配置.年月日  <= CASE WHEN M_社員.社員区分 = 0"
		xSql = xSql & " THEN Right(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ),10)"
		xSql = xSql & " ELSE Right(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA),10)"
		xSql = xSql & " END "
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
	Else
	'【期間指定】
		xSql = xSql & "       AND 人員配置.年月日  >= ? "
		xSql = xSql & "       AND 人員配置.年月日  <= ? "
		Call xParameterList.AddVarchar(apstrKikanDateFrom, 10)			        '対象期間From, varchar(10)
		Call xParameterList.AddVarchar(apstrKikanDateTo, 10)			        '対象期間To, varchar(10)
	End If
	xSql = xSql & "       AND 勤務区分.種別     = 0 "

	If apintWkComType = CON_TENPO Then
		xSql = xSql & "   AND 人員配置.店舗CD = ? "
		Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)						'店舗CD, Numeric(4)
	End If

	If apstrBushoCD <> "0" Then
        xSql = xSql & "   AND RIGHT('00000000' + CONVERT(VARCHAR,人員配置.企業CD), 8) + RIGHT('0000' + CONVERT(VARCHAR,人員配置.部署CD), 4) = ?  "
		Call xParameterList.AddVarchar(apstrBushoCD, 12)			            '部署CD, varchar(12)
	End If

	If apintJugyoinKbnMethod = P_CON_SYAIN_SHITEI Then
		xSql = xSql & "  AND M_社員.社員区分   = 0 "
	ElseIf apintJugyoinKbnMethod = P_CON_PA_SHITEI Then
		xSql = xSql & "  AND (M_社員.社員区分   = 1 "
		xSql = xSql & "  OR M_社員.社員区分   = 2 )"
	End If
	xSql = xSql & " GROUP BY "
	xSql = xSql & " 人員配置.企業CD "
	If xItemKigyoL_CD <> "NULL" Then
		xSql = xSql & ", " & xItemKigyoL_CD
	End If
	If xItemKigyoL_NM  <> "NULL"  Then
		xSql = xSql & ", " & xItemKigyoL_NM
	End If
	If xItemKigyoR_NM  <> "NULL"  Then
		xSql = xSql & ", " & xItemKigyoR_NM
	End If

	xSql = xSql & ",人員配置.店舗CD"
	xSql = xSql & ", " & xItemTenpoNM
	xSql = xSql & ",人員配置.部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",人員配置.社員CD"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",M_社員.氏名"
	xSql = xSql & ",M_社員.入社年月日"
	xSql = xSql & ",M_社員.退社年月日"
    xSql = xSql & ",M_社員.表示用社員CD"
	If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
	'【月度】
		xSql = xSql & ",M_社員.社員区分"
		xSql = xSql & ",M_勤怠基本.締日"
		xSql = xSql & ",M_勤怠基本.月度ﾌﾗｸﾞ"
		xSql = xSql & ",M_勤怠基本.締日PA"
		xSql = xSql & ",M_勤怠基本.月度ﾌﾗｸﾞPA"
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_ShiftData(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing

	afInsert_ShiftData = True

End Function



Function afUpdate_ShiftCreateData()
'************************************************************************
'*  関数名      : Function afUpdate_ShiftCreateData
'*  機能概要    : ｼﾌﾄ作成日時を更新する
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xTenpoFlg

	afUpdate_ShiftCreateData = False

	Set xParameterList = New ParameterList
	'SQL文
	xSql = xSql & ""
    xSql = xSql & " UPDATE SVE_シフト表期間指定"
    xSql = xSql & "    SET ｼﾌﾄ作成日時 = '最終ｼﾌﾄ作成日時：'"
    xSql = xSql & "                     + LEFT(W_シフト作成日付.シフト作成日時,4)+'年'"
    xSql = xSql & "                     + RIGHT(LEFT(W_シフト作成日付.シフト作成日時,7),2)+'月'"
    xSql = xSql & "                     + RIGHT(LEFT(W_シフト作成日付.シフト作成日時,10),2)+'日 '"
    xSql = xSql & "                     +RIGHT(W_シフト作成日付.シフト作成日時,9) "
    xSql = xSql & " FROM SVE_シフト表期間指定 "
    xSql = xSql & "  INNER JOIN"
    xSql = xSql & " ("
    xSql = xSql & "  SELECT"
    xSql = xSql & "       人員配置.企業CD"
    xSql = xSql & "       , 人員配置.店舗CD"
    xSql = xSql & "       , MAX(人員配置.更新日付) AS シフト作成日時 "
    xSql = xSql & "     FROM"
    xSql = xSql & "       ( "
    xSql = xSql & "         SELECT"
    xSql = xSql & "           E_勤怠F.企業CD"
    xSql = xSql & "           , E_勤怠F.社員CD"
    xSql = xSql & "           , E_勤怠F.年月日"
    xSql = xSql & "           , E_勤怠F.店舗CD"
    xSql = xSql & "           , E_勤怠F.部署CD"
    xSql = xSql & "           , E_勤怠F.勤務区分"
    xSql = xSql & "           , E_勤怠F.更新日付 "
    xSql = xSql & "         FROM"
    xSql = xSql & "           E_勤怠F "
    xSql = xSql & "           INNER JOIN ( "
    xSql = xSql & "             SELECT"
    xSql = xSql & "                 企業CD"
    xSql = xSql & "               , 社員CD"
    xSql = xSql & "               , 年月日"
    xSql = xSql & "               , 店舗CD"
    xSql = xSql & "               , 部署CD"
    xSql = xSql & "               , 勤務区分 "
    xSql = xSql & "             FROM"
    xSql = xSql & "               E_人員配置F "
    xSql = xSql & "           ) E_人員配置F "
    xSql = xSql & "              ON E_勤怠F.企業CD = E_人員配置F.企業CD "
    xSql = xSql & "             AND E_勤怠F.店舗CD = E_人員配置F.店舗CD "
    xSql = xSql & "             AND E_勤怠F.部署CD = E_人員配置F.部署CD "
    xSql = xSql & "             AND E_勤怠F.年月日 = E_人員配置F.年月日 "
    xSql = xSql & "             AND E_勤怠F.社員CD = E_人員配置F.社員CD "
    xSql = xSql & "             AND E_勤怠F.勤務区分 = E_人員配置F.勤務区分 "
    xSql = xSql & "         UNION ALL "
    xSql = xSql & "         SELECT"
    xSql = xSql & "             E_応援F.企業CD"
    xSql = xSql & "           , E_応援F.社員CD"
    xSql = xSql & "           , E_応援F.年月日"
    xSql = xSql & "           , E_応援F.店舗CD"
    xSql = xSql & "           , E_応援F.部署CD"
    xSql = xSql & "           , 0 勤務区分"
    xSql = xSql & "           , E_応援F.更新日付 "
    xSql = xSql & "         FROM"
    xSql = xSql & "           E_応援F "
    xSql = xSql & "           INNER JOIN E_勤怠F "
    xSql = xSql & "              ON E_応援F.企業CD = E_勤怠F.企業CD "
    xSql = xSql & "             AND E_応援F.年月日 = E_勤怠F.年月日 "
    xSql = xSql & "             AND E_応援F.社員CD = E_勤怠F.社員CD"
    xSql = xSql & "       ) 人員配置"
    xSql = xSql & " 	  INNER JOIN SVE_シフト表期間指定"
    xSql = xSql & " 	     ON SVE_シフト表期間指定.企業CD = 人員配置.企業CD"
    xSql = xSql & " 		AND SVE_シフト表期間指定.店舗CD = 人員配置.店舗CD"
    xSql = xSql & " 	    AND SVE_シフト表期間指定.部署CD = 人員配置.部署CD"
    xSql = xSql & " 		AND SVE_シフト表期間指定.社員CD = 人員配置.社員CD"
    xSql = xSql & " 		AND 作成日時 = ?"
    xSql = xSql & " 		AND	SESSIONID = ?"
    xSql = xSql & " 		AND ｻｰﾊﾞｰ名 = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)
    xSql = xSql & "     WHERE"
    If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
	'【月度指定】
	    xSql = xSql & "         人員配置.年月日 >= SVE_シフト表期間指定.年月日"
	    xSql = xSql & "     AND 人員配置.年月日 < DATEADD(m,1,SVE_シフト表期間指定.年月日)"
	Else
		xSql = xSql & " 	    人員配置.年月日 >= ? "
	    xSql = xSql & "     AND 人員配置.年月日 <= ? "
		Call xParameterList.AddVarchar(apstrKikanDateFrom, 10)			        '対象期間From, varchar(10)
		Call xParameterList.AddVarchar(apstrKikanDateTo, 10)			        '対象期間To, varchar(10)
	End If
    xSql = xSql & "     GROUP BY"
    xSql = xSql & "         人員配置.企業CD"
    xSql = xSql & "       , 人員配置.店舗CD"
    xSql = xSql & " ) W_シフト作成日付 "
    xSql = xSql & "      ON SVE_シフト表期間指定.企業CD =  W_シフト作成日付.企業CD"
    xSql = xSql & "     AND SVE_シフト表期間指定.店舗CD = W_シフト作成日付.店舗CD"
    xSql = xSql & "   WHERE 作成日時 = ?"
    xSql = xSql & "     AND SESSIONID = ?"
    xSql = xSql & "     AND ｻｰﾊﾞｰ名 = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_ShiftCreateData(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing

	afUpdate_ShiftCreateData = True

End Function

Function afUpdateShiftData()
'************************************************************************
'*  関数名      : Function afUpdateShiftData
'*  機能概要    : 対象社員のシフト日数とシフト時間帯を更新する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xSyainTbl() 'ワークに登録されている社員情報
	Dim xShiftTbl() 'E_人員配置Fからシフト表出力対象の従業員のデータ
	Dim xShiftTimeTotal 'シフト時間合計
	Dim xShiftDateTotal 'シフト日数
	Dim xIdx

	afUpdateShiftData = False
	'--------------------------------------------------------
	' ワークテーブルに登録されているレコードを取得
	'--------------------------------------------------------
	If Not afGetWkTableData(xSyainTbl) Then
		Exit Function
	End If

	' 取得した1レコードずつシフト情報を取得してワークテーブルに更新
	For xIdx = 0 To Ubound(xSyainTbl,2)

		'--------------------------------------------------------
		' E_人員配置Fからシフト表出力対象の従業員のデータを取得
		'--------------------------------------------------------
		If Not afGetJugyoinData_JininHaichi(xSyainTbl,xIdx,xShiftTbl) Then
			Exit Function
		End If

		' エラーデータが1件でもある場合はワーク更新は行わない
		xShiftTimeTotal = 0
		xShiftDateTotal = 0

		'--------------------------------------------------------
		' 対象社員のシフト日数とシフト時間帯を更新する
		'--------------------------------------------------------
		If Not afUpdateShift(xSyainTbl,xIdx,xShiftTbl,xShiftTimeTotal,xShiftDateTotal) Then
			Exit Function
		End If
	Next

	afUpdateShiftData = True

End Function

Function afGetWkTableData(ByRef rSyainTbl)
'************************************************************************
'*  関数名      : Function afGetWkTableData()
'*  機能概要    : ' ワークテーブルに登録されているレコードを取得
'*  引数        : rSyainTbl:取得レコード格納配列
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount

	afGetWkTableData = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     作成日時 "
    xSql = xSql & "   , SESSIONID "
	xSql = xSql & "   , 企業CD "
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & "   , 部署CD "
	xSql = xSql & "   , 社員CD "
	xSql = xSql & "   , 年月日 "
	xSql = xSql & " FROM SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " WHERE "
	xSql = xSql & "       作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
	xSql = xSql & " ORDER BY "
	xSql = xSql & "     社員CD "
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & "   , 部署CD "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCount, rSyainTbl, "afGetWkTableData(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase rSyainTbl
			apstrMessage	   = MSG_INF007
			Set xParameterList = Nothing
			Exit Function
	End Select

	Set xParameterList = Nothing
	afGetWkTableData = True

End Function

Function afGetJugyoinData_JininHaichi(ByVal vSyainTbl, ByVal vIdx, ByRef rShiftTbl)
'************************************************************************
'*  関数名      : Function afGetJugyoinData_JininHaichi()
'*  機能概要    : E_人員配置Fからシフト表出力対象の従業員のデータを取得
'*  引数        : vSyainTbl:ワークテーブルに登録されているレコード
'*              : vIdx:vSyainTblのIndex
'*              : rShiftTbl:E_人員配置Fからシフト表出力対象の従業員のデータ
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount

	Const P_CON_KIGYOCD = 2
	Const P_CON_TENPOCD = 3
	Const P_CON_BUSHOCD = 4
	Const P_CON_SYAINCD = 5
	Const P_CON_YEAR_MON_DAY = 6

	afGetJugyoinData_JininHaichi = False

	Set xParameterList = New ParameterList

	xSql = xSql & ""
	xSql = xSql & " SELECT "
	xSql = xSql & "   年月日 "
	xSql = xSql & "   , 人員配置.出勤時間 "
	xSql = xSql & "   , 人員配置.退勤時間 "
	xSql = xSql & "   , 人員配置.実労働時間 "
	xSql = xSql & "   , 人員配置.ｼﾌﾄﾊﾟﾀｰﾝCD "
	xSql = xSql & "   , CASE  "
	xSql = xSql & "     WHEN 人員配置.ｼﾌﾄﾊﾟﾀｰﾝCD = 0  "
	xSql = xSql & "     THEN CASE  "
	xSql = xSql & "       WHEN 人員配置.出勤時間 = ''  "
	xSql = xSql & "       AND 人員配置.退勤時間 = ''  "
	xSql = xSql & "       THEN ''  "
	xSql = xSql & "       ELSE 人員配置.出勤時間  "
	xSql = xSql & "       END  "
	xSql = xSql & "     ELSE CASE  "
	xSql = xSql & "       WHEN 人員配置.出勤時間 = M_ｼﾌﾄﾊﾟﾀｰﾝ.開始時刻  "
	xSql = xSql & "       AND 人員配置.退勤時間 = M_ｼﾌﾄﾊﾟﾀｰﾝ.終了時刻  "
	xSql = xSql & "       THEN M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称  "
	xSql = xSql & "       ELSE '(' + M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称 + ')'  "
	xSql = xSql & "       END  "
	xSql = xSql & "     END AS ﾊﾟﾀｰﾝ略称 "
	xSql = xSql & " FROM ( "
	xSql = xSql & "    SELECT "
	xSql = xSql & "         E_勤怠F.企業CD"
	xSql = xSql & "       , E_勤怠F.社員CD"
	xSql = xSql & "       , E_勤怠F.年月日"
	xSql = xSql & "       , E_勤怠F.店舗CD"
	xSql = xSql & "       , E_勤怠F.部署CD"
	xSql = xSql & "       , E_勤怠F.勤務区分"
	xSql = xSql & "       , CASE WHEN E人員配置F.出勤時間 < '24:00' "
	xSql = xSql & "              THEN E人員配置F.出勤時間 "
	xSql = xSql & "              ELSE RIGHT('00' + CONVERT(varchar,Left( E人員配置F.出勤時間,2) - 24),2) + Right(E人員配置F.出勤時間,3)"
	xSql = xSql & "              END 出勤時間"
	xSql = xSql & "       , CASE WHEN E人員配置F.退勤時間 < '24:00' "
	xSql = xSql & "              THEN E人員配置F.退勤時間 "
	xSql = xSql & "              ELSE RIGHT('00' + CONVERT(varchar,Left( E人員配置F.退勤時間,2) - 24),2) + Right(E人員配置F.退勤時間,3)"
	xSql = xSql & "              END 退勤時間"
	xSql = xSql & "       , E人員配置F.実労働時間"
	xSql = xSql & "       , E_勤怠F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	xSql = xSql & "       , E人員配置F.FC企業CD "
	xSql = xSql & "    FROM E_勤怠F "
	xSql = xSql & "	   INNER JOIN ( "
	xSql = xSql & "         SELECT  E_人員配置F.企業CD"
	xSql = xSql & "               , E_人員配置F.社員CD"
	xSql = xSql & "               , E_人員配置F.年月日"
	xSql = xSql & "               , E_人員配置F.店舗CD"
	xSql = xSql & "               , E_人員配置F.部署CD"
	xSql = xSql & "               , E_人員配置F.勤務区分 "
	xSql = xSql & "              , MIN( "
	xSql = xSql & "                 CASE "
	xSql = xSql & "                   WHEN E_人員配置F.出勤時間 >= Left(M_ｼﾌﾄ基本.開始時間,3) + '00'"
	xSql = xSql & "                   Then E_人員配置F.出勤時間 "
	xSql = xSql & "                   ELSE CONVERT(varchar, Left (E_人員配置F.出勤時間, 2) + 24) + Right (E_人員配置F.出勤時間, 3) END"
	xSql = xSql & "                 ) 出勤時間"
	xSql = xSql & "              , MAX(CASE "
	xSql = xSql & "                   WHEN E_人員配置F.退勤時間 > Left(M_ｼﾌﾄ基本.開始時間,3) + '00'"
	xSql = xSql & "                   Then E_人員配置F.退勤時間 "
	xSql = xSql & "                   ELSE CONVERT(varchar, Left (E_人員配置F.退勤時間, 2) + 24) +  Right (E_人員配置F.退勤時間, 3) END"
	xSql = xSql & "                 ) 退勤時間"
	xSql = xSql & "               , SUM(労働時間) 実労働時間 "
	xSql = xSql & "               , M_企業修正.企業CD FC企業CD "
	xSql = xSql & "         FROM E_人員配置F "
	xSql = xSql & "         LEFT JOIN M_店舗 "
	xSql = xSql & "           ON  E_人員配置F.企業CD = M_店舗.企業CD "
	xSql = xSql & "          AND  E_人員配置F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "         LEFT JOIN M_企業修正  "
	xSql = xSql & "           ON M_企業修正.企業CD = M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "          AND M_企業修正.ＦＣ店舗設定 = 1 "
	xSql = xSql & "         LEFT JOIN M_ｼﾌﾄ基本"
	xSql = xSql & "           ON  M_ｼﾌﾄ基本.企業CD = IsNull (M_企業修正.企業CD, M_店舗.企業CD)"
	xSql = xSql & "        GROUP BY E_人員配置F.企業CD"
	xSql = xSql & "                ,E_人員配置F.社員CD"
	xSql = xSql & "                ,E_人員配置F.年月日"
	xSql = xSql & "                ,E_人員配置F.店舗CD"
	xSql = xSql & "                ,E_人員配置F.部署CD"
	xSql = xSql & "                ,E_人員配置F.勤務区分 "
	xSql = xSql & "               , M_企業修正.企業CD "
	xSql = xSql & "    ) E人員配置F "
	xSql = xSql & "    ON E_勤怠F.企業CD = E人員配置F.企業CD "
	xSql = xSql & "   AND E_勤怠F.店舗CD = E人員配置F.店舗CD "
	xSql = xSql & "   AND E_勤怠F.部署CD = E人員配置F.部署CD "
	xSql = xSql & "   AND E_勤怠F.年月日 = E人員配置F.年月日 "
	xSql = xSql & "   AND E_勤怠F.社員CD = E人員配置F.社員CD "
	xSql = xSql & "   AND E_勤怠F.勤務区分 = E人員配置F.勤務区分 "
	xSql = xSql & "	UNION ALL "
	xSql = xSql & "	    SELECT E応援F.企業CD"
	xSql = xSql & "          , E応援F.社員CD"
	xSql = xSql & "          , E応援F.年月日"
	xSql = xSql & "          , E応援F.店舗CD"
	xSql = xSql & "          , E応援F.部署CD "
	xSql = xSql & "          , 0勤務区分"
	xSql = xSql & "          , CASE WHEN E応援F.出勤時間 < '24:00' "
	xSql = xSql & "                 THEN E応援F.出勤時間 "
	xSql = xSql & "                 ELSE RIGHT('00' + CONVERT(varchar,Left( E応援F.出勤時間,2) - 24),2) + Right(E応援F.出勤時間,3)"
	xSql = xSql & "                 END 出勤時間"
	xSql = xSql & "          , CASE WHEN E応援F.退勤時間 < '24:00' "
	xSql = xSql & "                 THEN E応援F.退勤時間 "
	xSql = xSql & "                 ELSE RIGHT('00' + CONVERT(varchar,Left( E応援F.退勤時間,2) - 24),2) + Right(E応援F.退勤時間,3)"
	xSql = xSql & "                 END 退勤時間"
	xSql = xSql & "          , E応援F.実労働時間"
	xSql = xSql & "          , E応援F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	xSql = xSql & "          , E応援F.FC企業CD "
	xSql = xSql & "	     FROM ( "
	xSql = xSql & "	        SELECT E_応援F.企業CD"
	xSql = xSql & "              , E_応援F.社員CD"
	xSql = xSql & "              , E_応援F.年月日"
	xSql = xSql & "              , E_応援F.店舗CD"
	xSql = xSql & "              , E_応援F.部署CD "
	xSql = xSql & "              , 0 勤務区分"
	xSql = xSql & "              , MIN( "
	xSql = xSql & "                 CASE "
	xSql = xSql & "                   WHEN E_応援F.応援開始時間 >= Left(M_ｼﾌﾄ基本.開始時間,3) + '00'"
	xSql = xSql & "                   Then E_応援F.応援開始時間 "
	xSql = xSql & "                   ELSE CONVERT(varchar, Left (E_応援F.応援開始時間, 2) + 24) + Right (E_応援F.応援開始時間, 3) END"
	xSql = xSql & "                 ) 出勤時間"
	xSql = xSql & "              , MAX(CASE "
	xSql = xSql & "                   WHEN E_応援F.応援終了時間 > Left(M_ｼﾌﾄ基本.開始時間,3) + '00'"
	xSql = xSql & "                   Then E_応援F.応援終了時間 "
	xSql = xSql & "                   ELSE CONVERT(varchar, Left (E_応援F.応援終了時間, 2) + 24) +  Right (E_応援F.応援終了時間, 3) END"
	xSql = xSql & "                 ) 退勤時間"
	xSql = xSql & "              , SUM(E_応援F.実労働時間) 実労働時間"
	xSql = xSql & "              , E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	xSql = xSql & "              , M_企業修正.企業CD FC企業CD "
	xSql = xSql & "	         FROM E_応援F "
	xSql = xSql & "		     INNER JOIN E_勤怠F "
	xSql = xSql & "          ON E_応援F.企業CD = E_勤怠F.企業CD "
	xSql = xSql & "          AND E_応援F.年月日 = E_勤怠F.年月日 "
	xSql = xSql & "          AND E_応援F.社員CD = E_勤怠F.社員CD "
	xSql = xSql & "          LEFT JOIN M_店舗 "
	xSql = xSql & "           ON  E_応援F.企業CD = M_店舗.企業CD "
	xSql = xSql & "          AND  E_応援F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "          LEFT JOIN M_企業修正  "
	xSql = xSql & "           ON M_企業修正.企業CD = M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "          AND M_企業修正.ＦＣ店舗設定 = 1 "
	xSql = xSql & "          LEFT JOIN M_ｼﾌﾄ基本"
	xSql = xSql & "           ON  M_ｼﾌﾄ基本.企業CD = IsNull (M_企業修正.企業CD, M_店舗.企業CD)"
	xSql = xSql & "	        GROUP BY "
	xSql = xSql & "            E_応援F.企業CD"
	xSql = xSql & "          , E_応援F.社員CD"
	xSql = xSql & "          , E_応援F.年月日"
	xSql = xSql & "          , E_応援F.店舗CD"
	xSql = xSql & "          , E_応援F.部署CD "
	xSql = xSql & "          , 勤務区分"
	xSql = xSql & "          , E_応援F.ｼﾌﾄﾊﾟﾀｰﾝCD"
	xSql = xSql & "          , M_企業修正.企業CD "
	xSql = xSql & "       )E応援F"
	xSql = xSql & " ) 人員配置  "

	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 勤務区分  "
	xSql = xSql & "     ON 人員配置.企業CD = 勤務区分.企業CD  "
	xSql = xSql & "     AND 人員配置.店舗CD = 勤務区分.店舗CD  "
	xSql = xSql & "     AND 人員配置.勤務区分 = 勤務区分.区分  "
	xSql = xSql & "   LEFT JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ  "
	xSql = xSql & "     ON 人員配置.企業CD = M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD  "
	xSql = xSql & "     AND 人員配置.ｼﾌﾄﾊﾟﾀｰﾝCD = M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON 人員配置.企業CD = M_社員.企業CD  "
	xSql = xSql & "     AND 人員配置.社員CD = M_社員.社員CD  "
	xSql = xSql & "    LEFT JOIN M_勤怠基本 "
	xSql = xSql & "         ON M_勤怠基本.企業CD = ISNULL(人員配置.FC企業CD, 人員配置.企業CD) "
	xSql = xSql & " WHERE 人員配置.企業CD = ? "
	xSql = xSql & "     AND 人員配置.社員CD = ? "
	Call xParameterList.AddNumeric(vSyainTbl(P_CON_KIGYOCD, vIdx), 8, 0)        '企業CD, Numeric(8)
	Call xParameterList.AddNumeric(vSyainTbl(P_CON_SYAINCD, vIdx), 9, 0)        '社員CD, Numeric(9)
	If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
		xSql = xSql & "AND 人員配置.年月日  >= CASE WHEN M_社員.社員区分 = 0"
		xSql = xSql & " THEN Left(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ),10)"
		xSql = xSql & " ELSE Left(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA),10)"
		xSql = xSql & " END "
		xSql = xSql & "AND 人員配置.年月日  <= CASE WHEN M_社員.社員区分 = 0"
		xSql = xSql & " THEN Right(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ),10)"
		xSql = xSql & " ELSE Right(dbo.fn_GetGetsudoHanni2(?, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA),10)"
		xSql = xSql & " END "
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
		Call xParameterList.AddVarchar(apstrGatudoDate, 7)			            '月度, varchar(7)
	Else
		xSql = xSql & "     AND 人員配置.年月日 >= ? "
		xSql = xSql & "     AND 人員配置.年月日 <= ? "
		Call xParameterList.AddVarchar(apstrKikanDateFrom, 10)			            '対象期間From, varchar(10)
		Call xParameterList.AddVarchar(apstrKikanDateTo, 10)			            '対象期間To, varchar(10)
	End If
	xSql = xSql & "     AND 人員配置.店舗CD = ? "
	xSql = xSql & "     AND 人員配置.部署CD = ? "
	xSql = xSql & "     AND 勤務区分.種別 = 0  "
	xSql = xSql & " ORDER BY "
	xSql = xSql & "   年月日 "

	Call xParameterList.AddNumeric(vSyainTbl(P_CON_TENPOCD, vIdx), 4, 0)        '店舗CD, Numeric(4)
	Call xParameterList.AddNumeric(vSyainTbl(P_CON_BUSHOCD, vIdx), 4, 0)        '部署CD, Numeric(4)


	'SQL実行(SELECT)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCount, rShiftTbl, "afGetJugyoinData_JininHaichi(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase rShiftTbl
			apstrMessage	   = MSG_INF007
			Set xParameterList = Nothing
			Exit Function
	End Select

	Set xParameterList = Nothing
	afGetJugyoinData_JininHaichi = True

End Function

Function afUpdateShift(ByVal vSyainTbl, ByVal vIdx, ByVal vShiftTbl ,ByRef rShiftTimeTotal, ByRef rShiftDateTotal)
'************************************************************************
'*  関数名      : Function afUpdateShift()
'*  機能概要    : 対象社員のシフト日数とシフト時間帯を更新する
'*  引数        : vSyainTbl:ワークテーブルに登録されているレコード
'*              : vIdx:ワークテーブルに登録されているレコードIndex
'*              : vShiftTbl:E_人員配置Fからシフト表出力対象の従業員のデータ
'*              : rShiftTimeTotal:ｼﾌﾄ時間合計
'*              : rShiftDateTotal:ｼﾌﾄ日数
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xJdx
	Dim xRcdCount
	Dim xTaisyoIdx

	'vSyainTbl
	Const P_CON_KIGYOCD = 2
	Const P_CON_TENPOCD = 3
	Const P_CON_BUSHOCD = 4
	Const P_CON_SYAINCD = 5
	Const P_CON_YEAR_MON_DAY = 6

	'vShiftTbl
	Const P_CON_SHIFT_YEAR_MON_DAY = 0
	Const P_CON_SHIFT_SHUKKIN = 1
	Const P_CON_SHIFT_TAIKIN = 2
	Const P_CON_SHIFT_ROUDOU = 3
	Const P_CON_SHIFT_SHIFT_PATTERNCD = 4
	Const P_CON_SHIFT_PATTERN_RYAKUNAME = 5

	afUpdateShift = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " UPDATE SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " SET "
	For xJdx = 0 To Ubound(vShiftTbl,2)
	' 取得した情報でワークテーブルを更新するクエリを作成

		If xJdx > 0 Then
			xSql = xSql & ", "
		End If

		xTaisyoIdx = DateDiff("d", vSyainTbl(P_CON_YEAR_MON_DAY,vIdx), vShiftTbl(P_CON_SHIFT_YEAR_MON_DAY, xJdx)) + 1

		xSql = xSql & "  時間帯出勤" & xTaisyoIdx & " = ? "
		xSql = xSql & ", 時間帯退勤" & xTaisyoIdx & " = ? "
		xSql = xSql & ", ｼﾌﾄ時間" & xTaisyoIdx & " = ? "
		xSql = xSql & ", ﾊﾟﾀｰﾝCD" & xTaisyoIdx & " = ? "
		xSql = xSql & ", ﾊﾟﾀｰﾝ略称" & xTaisyoIdx & " = ? "

		Call xParameterList.AddVarchar(vShiftTbl(P_CON_SHIFT_SHUKKIN, xJdx), 5)                  '時間帯出勤, varchar(5)
		Call xParameterList.AddVarchar(vShiftTbl(P_CON_SHIFT_TAIKIN, xJdx), 5)                   '時間帯退勤, varchar(5)
		Call xParameterList.AddMoney(vShiftTbl(P_CON_SHIFT_ROUDOU, xJdx))	    				 'シフト時間, Money
		Call xParameterList.AddNumeric(vShiftTbl(P_CON_SHIFT_SHIFT_PATTERNCD, xJdx), 5, 0)       'ﾊﾟﾀｰﾝCD, AddNumeric(5)
		Call xParameterList.AddVarchar(vShiftTbl(P_CON_SHIFT_PATTERN_RYAKUNAME, xJdx), 5)        'ﾊﾟﾀｰﾝ略称, varchar(5)

		' ｼﾌﾄ時間を合計
		rShiftTimeTotal = rShiftTimeTotal + CCur(vShiftTbl(P_CON_SHIFT_ROUDOU, xJdx))

		' ｼﾌﾄ日数をインクリメント
		rShiftDateTotal = rShiftDateTotal + 1

	Next

	xSql = xSql & ", ｼﾌﾄ時間 = ? "
	xSql = xSql & ", ｼﾌﾄ日数 = ? "
	Call xParameterList.AddMoney(rShiftTimeTotal)	    					    'シフト時間, Money
	Call xParameterList.AddNumeric(rShiftDateTotal, 4, 0)			            'シフト日数, Numeric(8)

	xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & "   AND 企業CD = ? "
	xSql = xSql & "   AND 店舗CD = ? "
	xSql = xSql & "   AND 部署CD = ? "
	xSql = xSql & "   AND 社員CD = ? "

	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)
	Call xParameterList.AddNumeric(vSyainTbl(P_CON_KIGYOCD, vIdx), 8, 0)        '企業CD, Numeric(8)
	Call xParameterList.AddNumeric(vSyainTbl(P_CON_TENPOCD, vIdx), 4, 0)        '店舗CD, Numeric(4)
	Call xParameterList.AddNumeric(vSyainTbl(P_CON_BUSHOCD, vIdx), 4, 0)        '部署CD, Numeric(4)
	Call xParameterList.AddNumeric(vSyainTbl(P_CON_SYAINCD, vIdx), 9, 0)        '社員CD, Numeric(9)

	'UPDATET実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShift(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	afUpdateShift = True

End Function

Function afUpdateNeedNum()
'************************************************************************
'*  関数名      : Function afUpdateNeedNum()
'*  機能概要    : 対象社員の必要人数を更新する
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
	Dim xIdx
	Dim xNinzuTbl()
	Dim xNinzuCnt

	afUpdateNeedNum = False

	'--------------------------------------------------------
	' 必要人数を取得
	'--------------------------------------------------------
	If Not afGetNeedNum(xNinzuTbl, xNinzuCnt) Then
		Exit Function
	End If


	If xNinzuCnt <> 0 Then
		'--------------------------------------------------------
		' 必要人数を更新
		'--------------------------------------------------------
		If Not afUpdateNeedNum_Update(xNinzuTbl) Then
			Exit Function
		End If
	End If

	afUpdateNeedNum = True

End Function

Function afGetNeedNum(ByRef rNinzuTbl, ByRef rNinzuCnt)
'************************************************************************
'*  関数名      : Function afGetNeedNum()
'*  機能概要    : 必要人数取得
'*  引数        : rNinzuTbl：取得した必要人数格納配列
'*              : rNinzuCnt：配列件数
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx

	afGetNeedNum = False

	Set xParameterList = New ParameterList

	Const P_CON_KIGYOCD         = 0
	Const P_CON_TENPOCD         = 1
	Const P_CON_BUSHOCD         = 2
	Const P_CON_YEAR_MON_DAY    = 3
	Const P_CON_NINZU           = 4
	Const P_CON_KIGYO_RYAKUNAME = 5
	Const P_CON_TENPO_RYAKUNAME = 6
	Const P_CON_BUSHO_RYAKUNAME = 7

	' 必要人数を取得
	xSql = xSql & ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     日別時間別人員.企業CD"
	xSql = xSql & "   , 日別時間別人員.店舗CD"
	xSql = xSql & "   , 日別時間別人員.部署CD"
	xSql = xSql & "   , 日別時間別人員.年月日"
	xSql = xSql & "   , SUM(日別時間別人員.人数)"
	xSql = xSql & "   , M_企業.企業略称"
	xSql = xSql & "   , M_店舗.店舗名称"
	xSql = xSql & "   , M_部署.部署名称 "
	xSql = xSql & "   , WKTBL.年月日 "
	xSql = xSql & " FROM"
	xSql = xSql & "   E_日別時間別人員F 日別時間別人員 "
	xSql = xSql & "   INNER JOIN ( "
	xSql = xSql & "     SELECT"
	xSql = xSql & "         企業CD"
	xSql = xSql & "       , 店舗CD"
	xSql = xSql & "       , 部署CD "
	xSql = xSql & "       , 年月日 "
	xSql = xSql & "     FROM"
	xSql = xSql & "       SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & "     WHERE"
	xSql = xSql & "           作成日時 = ? "
    xSql = xSql & "       AND SESSIONID = ? "
	xSql = xSql & "       AND ｻｰﾊﾞｰ名 = ? "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)
	xSql = xSql & "     GROUP BY"
	xSql = xSql & "         企業CD"
	xSql = xSql & "       , 店舗CD"
	xSql = xSql & "       , 部署CD"
	xSql = xSql & "       , 年月日 "
	xSql = xSql & "   ) WKTBL "
	xSql = xSql & "      ON 日別時間別人員.企業CD = WKTBL.企業CD "
	xSql = xSql & "     AND 日別時間別人員.店舗CD = WKTBL.店舗CD "
	xSql = xSql & "     AND 日別時間別人員.部署CD = WKTBL.部署CD "
	xSql = xSql & "   LEFT JOIN M_企業 "
	xSql = xSql & "     ON 日別時間別人員.企業CD = M_企業.企業CD "
	xSql = xSql & "   LEFT JOIN M_店舗"
	xSql = xSql & "      ON 日別時間別人員.企業CD = M_店舗.企業CD "
	xSql = xSql & "     AND 日別時間別人員.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "   LEFT JOIN M_部署"
	xSql = xSql & "      ON 日別時間別人員.企業CD = M_部署.企業CD "
	xSql = xSql & "     AND 日別時間別人員.部署CD = M_部署.部署CD "
	xSql = xSql & " WHERE"
	If apintKikanShiteiMethod = P_CON_GATUDO_SHITEI Then
		xSql = xSql & "     日別時間別人員.年月日 >= WKTBL.年月日 "
		xSql = xSql & " AND 日別時間別人員.年月日 < DATEADD(m, 1, WKTBL.年月日) "
	Else
		xSql = xSql & "       日別時間別人員.年月日 >= ? "
		xSql = xSql & "   AND 日別時間別人員.年月日 <= ? "
		Call xParameterList.AddVarchar(apstrKikanDateFrom, 10)		            '対象期間From, varchar(10)
		Call xParameterList.AddVarchar(apstrKikanDateTo, 10)		            '対象期間To, varchar(10)
	End If
	xSql = xSql & "   AND 日別時間別人員.時間 = 99 "
	xSql = xSql & "   AND 日別時間別人員.分 = 99 "


	xSql = xSql & " GROUP BY"
	xSql = xSql & "     日別時間別人員.企業CD"
	xSql = xSql & "   , 日別時間別人員.店舗CD"
	xSql = xSql & "   , 日別時間別人員.部署CD"
	xSql = xSql & "   , 日別時間別人員.年月日"
	xSql = xSql & "   , M_企業.企業略称"
	xSql = xSql & "   , M_店舗.店舗名称"
	xSql = xSql & "   , M_部署.部署名称 "
	xSql = xSql & "   , WKTBL.年月日 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     日別時間別人員.企業CD"
	xSql = xSql & "   , 日別時間別人員.店舗CD"
	xSql = xSql & "   , 日別時間別人員.部署CD"
	xSql = xSql & "   , 日別時間別人員.年月日"

		'SQL実行(SELECT)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rNinzuCnt, rNinzuTbl, "afGetNeedNum(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase rNinzuTbl
	End Select

	Set xParameterList = Nothing
	afGetNeedNum = True

End Function

Function afUpdateNeedNum_Update(ByVal vNinzuTbl)
'************************************************************************
'*  関数名      : Function afUpdateNeedNum_Update()
'*  機能概要    : 必要人数更新
'*  引数        : vNinzuTbl：必要人数配列
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xSubSql
	Dim xParameterList
	Dim xRcdCount
	Dim xCurrentDate
	Dim xIdx
	Dim xIdx2
	Dim xBreakKey
	Dim xBreakKey2
	Dim xKeepCount

	Const P_CON_KIGYOCD         = 0
	Const P_CON_TENPOCD         = 1
	Const P_CON_BUSHOCD         = 2
	Const P_CON_YEAR_MON_DAY    = 3
	Const P_CON_NINZU           = 4
	Const P_CON_KIGYO_RYAKUNAME = 5
	Const P_CON_TENPO_RYAKUNAME = 6
	Const P_CON_BUSHO_RYAKUNAME = 7
	Const P_CON_YEAR_MON_DAY_SVETABLE = 8

	afUpdateNeedNum_Update = False

	Set xParameterList = New ParameterList

	xSubSql = ""
	
	xKeepCount = 0
	
	For xIdx = 0 To Ubound(vNinzuTbl,2)
		xParameterList.Clear()
		
		' ブレークキーを設定 (企業CD + 店舗CD + 部署CD)
		xBreakKey = Right("00000000" & vNinzuTbl(P_CON_KIGYOCD, xIdx), 8) & Right("0000" & vNinzuTbl(P_CON_TENPOCD, xIdx), 4) & Right("0000" & vNinzuTbl(P_CON_BUSHOCD, xIdx), 4)
		
		' 基点日を判定用に設定
		xCurrentDate = vNinzuTbl(P_CON_YEAR_MON_DAY_SVETABLE,xIdx)
		
		For xIdx2 = xKeepCount To Ubound(vNinzuTbl,2)
			' ブレークキー2を設定 (企業CD + 店舗CD + 部署CD)
			xBreakKey2 = Right("00000000" & vNinzuTbl(P_CON_KIGYOCD, xIdx2), 8) & Right("0000" & vNinzuTbl(P_CON_TENPOCD, xIdx2), 4) & Right("0000" & vNinzuTbl(P_CON_BUSHOCD, xIdx2), 4)
			
			If xBreakKey = xBreakKey2 Then
				If xSubSql = "" then
					xSubSql = xSubSql & " 必要人数" & CLng(DateDiff("d",xCurrentDate,vNinzuTbl(P_CON_YEAR_MON_DAY, xIdx2))) + 1 & "=" & vNinzuTbl(P_CON_NINZU, xIdx2) & " "
				Else
					xSubSql = xSubSql & ",必要人数" & CLng(DateDiff("d",xCurrentDate,vNinzuTbl(P_CON_YEAR_MON_DAY, xIdx2))) + 1 & "=" & vNinzuTbl(P_CON_NINZU, xIdx2) & " "
				End if
			Else
				xKeepCount = xIdx2
				Exit For
			End If
		Next
	
		xSql = ""
		xSql = " UPDATE SVE_ｼﾌﾄ表期間指定 SET "
		xSql = xSql & xSubSql
		xSql = xSql & " WHERE 作成日時 = ?"
        xSql = xSql & "   AND SESSIONID = ? "
		xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ?"
		xSql = xSql & "   AND 企業CD = ? "
		xSql = xSql & "   AND 店舗CD = ? "
		xSql = xSql & "   AND 部署CD = ? "
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)
		Call xParameterList.AddNumeric(vNinzuTbl(P_CON_KIGYOCD, xIdx), 8, 0)        '企業CD, Numeric(8)
		Call xParameterList.AddNumeric(vNinzuTbl(P_CON_TENPOCD, xIdx), 4, 0)        '店舗CD, Numeric(4)
		Call xParameterList.AddNumeric(vNinzuTbl(P_CON_BUSHOCD, xIdx), 4, 0)        '部署CD, Numeric(4)

		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateNeedNum_Update(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		
		If xIdx2 > Ubound(vNinzuTbl,2) Then
			Exit For
		Else
			xIdx = xIdx2 - 1
			xSubSql = ""
		End If
	Next
	Set xParameterList = Nothing
	afUpdateNeedNum_Update = True

End Function

Function afInsert_ShomiNinzu()
'************************************************************************
'*  関数名      : Function afInsert_ShomiNinzu()
'*  機能概要    : 時間帯・ﾊﾟﾀｰﾝごとのを正味人数を登録する
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xRcdCount
	Dim xarrRecordTbl()

	'時間帯正味人数登録必要項目
	Dim xlngKigyoCD
	Dim xintTenpoCD
	Dim xstrTimeRyakuName
	Dim xstrStartTime
	Dim xstrFinishTime

	afInsert_ShomiNinzu = False

	If apintShiftHyojiKbnMethod = P_CON_TIME_SHITEI Then
  '【時間表示】
		'--------------------------------------------------------
		' 時間帯を取得する
		'--------------------------------------------------------
		If Not afGetJikantai_SyomiNinzu(xarrRecordTbl, xRcdCount) Then
			Exit Function
		End If

		For xIdx = 0 To  CLng(xRcdCount) - 1
			'--------------------------------------------------------
			' 取得したデータで設定がある時間帯分ループして時間帯ごとの正味人数を登録する
			'--------------------------------------------------------
			For xIdx2 = 1 To 10

				xlngKigyoCD = xarrRecordTbl(0,xIdx)
				xintTenpoCD = xarrRecordTbl(1,xIdx)

				xstrTimeRyakuName = xarrRecordTbl(1+xIdx2,xIdx) '時間帯略称 2～11
				xstrStartTime = xarrRecordTbl(11+xIdx2,xIdx)    '開始時刻  12～21
				xstrFinishTime = xarrRecordTbl(21+xIdx2,xIdx)   '終了時刻  22～31
				If xstrTimeRyakuName = "" Or  IsNull(xstrTimeRyakuName)  Then Exit For

				If Not afInsertSyomiNinzu_Jikantai(xlngKigyoCD, xintTenpoCD, xstrTimeRyakuName, xstrStartTime, xstrFinishTime, xIdx2) Then
					Exit Function
				End If
			Next
		Next

	Else
  '【シフトパターン略称表示】
		'--------------------------------------------------------
		' シフトパターンを取得する
		'--------------------------------------------------------
		If Not afGetShiftPattern_SyomiNinzu(xarrRecordTbl, xRcdCount) Then
			Exit Function
		End If

		For xIdx = 0 To  CLng(xRcdCount) - 1
			'--------------------------------------------------------
			' 取得したﾊﾟﾀｰﾝCD分ループしてﾊﾟﾀｰﾝCD毎の正味人数を登録する
			'--------------------------------------------------------
			If Not afInsertSyomiNinzu_ShiftPattern(xarrRecordTbl,xIdx) Then
				Exit Function
			End If
		Next
	End If

	'--------------------------------------------------------
	' 正味人数計の更新
	'--------------------------------------------------------
	If Not afUpdate_Sum_SyomiNinzu() Then
		Exit Function
	End If

	afInsert_ShomiNinzu = True

End Function

Function afGetJikantai_SyomiNinzu(ByRef rarrRecordTbl,ByRef rRcdCount )
'************************************************************************
'*  関数名      : Function afGetJikantai_SyomiNinzu()
'*  機能概要    :  時間帯を取得する
'*  引数        : rarrRecordTbl：取得した時間帯格納配列
'*              : rRcdCount：取得件数
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx

	afGetJikantai_SyomiNinzu = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "     SVE_ｼﾌﾄ表期間指定.企業CD"
	xSql = xSql & "   , SVE_ｼﾌﾄ表期間指定.店舗CD"
	For xIdx = 1 To 10
		xSql = xSql & "   , CASE "
		xSql = xSql & "     WHEN 時間帯略称" & xIdx & " <> '' "
		xSql = xSql & "     THEN 時間帯略称" & xIdx & " "
		xSql = xSql & "     ELSE CONVERT(VARCHAR, SUBSTRING(CONVERT(TEXT, 時間帯名称" & xIdx & "), 1, 4)) END AS 時間帯略称" & xIdx & ""
	Next

	For xIdx = 1 To 10
		xSql = xSql & "   , 開始時刻" & xIdx & ""
	Next

	For xIdx = 1 To 10
		xSql = xSql & "   , 終了時刻" & xIdx & " "
	Next
	xSql = xSql & " FROM"
	xSql = xSql & "   SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & "   LEFT JOIN M_店舗 "
	xSql = xSql & "      ON SVE_ｼﾌﾄ表期間指定.企業CD = M_店舗.企業CD "
	xSql = xSql & "     AND SVE_ｼﾌﾄ表期間指定.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "   INNER JOIN ( "

	xSql = xSql & "  	    SELECT"
	xSql = xSql & "          SVE_ｼﾌﾄ表期間指定.企業CD"
	xSql = xSql & "        , SVE_ｼﾌﾄ表期間指定.店舗CD"
	For xIdx = 1 To 10
		xSql = xSql & "        , CASE "
		xSql = xSql & "          WHEN ISNULL(時間帯店舗設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯店舗設定.時間帯略称" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯FCｵｰﾅｰ企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯FCｵｰﾅｰ企業設定.時間帯略称" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯業態設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯業態設定.時間帯略称" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯企業設定.時間帯略称" & xIdx & " "
		xSql = xSql & "           END 時間帯略称" & xIdx & ""
		xSql = xSql & "        , CASE "
		xSql = xSql & "          WHEN ISNULL(時間帯店舗設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯店舗設定.時間帯名称" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯FCｵｰﾅｰ企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯FCｵｰﾅｰ企業設定.時間帯名称" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯業態設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯業態設定.時間帯名称" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯企業設定.時間帯名称" & xIdx & " "
		xSql = xSql & "           END 時間帯名称" & xIdx & ""
		xSql = xSql & "        , CASE "
		xSql = xSql & "          WHEN ISNULL(時間帯店舗設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯店舗設定.開始時刻" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯FCｵｰﾅｰ企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯FCｵｰﾅｰ企業設定.開始時刻" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯業態設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯業態設定.開始時刻" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯企業設定.開始時刻" & xIdx & " "
		xSql = xSql & "           END 開始時刻" & xIdx & ""
		xSql = xSql & "        , CASE "
		xSql = xSql & "          WHEN ISNULL(時間帯店舗設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯店舗設定.終了時刻" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯FCｵｰﾅｰ企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯FCｵｰﾅｰ企業設定.終了時刻" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯業態設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯業態設定.終了時刻" & xIdx & " "
		xSql = xSql & "          WHEN ISNULL(時間帯企業設定.時間帯名称1, '') <> '' "
		xSql = xSql & "          THEN 時間帯企業設定.終了時刻" & xIdx & " "
		xSql = xSql & "           END 終了時刻" & xIdx & ""
	Next

	xSql = xSql & "      FROM"
	xSql = xSql & "        SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & "        LEFT JOIN M_店舗 "
	xSql = xSql & "           ON SVE_ｼﾌﾄ表期間指定.企業CD = M_店舗.企業CD "
	xSql = xSql & "          AND SVE_ｼﾌﾄ表期間指定.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "        LEFT JOIN M_企業修正 "
	xSql = xSql & "           ON M_企業修正.企業CD = M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "          AND M_企業修正.FC店舗設定 = 1 "
	xSql = xSql & "        LEFT JOIN M_勤怠ｼﾌﾄ時間帯設定 時間帯店舗設定 "
	xSql = xSql & "           ON SVE_ｼﾌﾄ表期間指定.企業CD = 時間帯店舗設定.企業CD "
	xSql = xSql & "          AND SVE_ｼﾌﾄ表期間指定.店舗CD = 時間帯店舗設定.店舗CD "
	xSql = xSql & "        LEFT JOIN M_勤怠ｼﾌﾄ時間帯設定 時間帯業態設定 "
	xSql = xSql & "           ON SVE_ｼﾌﾄ表期間指定.企業CD = 時間帯業態設定.企業CD "
	xSql = xSql & "          AND M_店舗.業態CD = 時間帯業態設定.業態CD "
	xSql = xSql & "        LEFT JOIN M_勤怠ｼﾌﾄ時間帯設定 時間帯企業設定 "
	xSql = xSql & "           ON SVE_ｼﾌﾄ表期間指定.企業CD = 時間帯企業設定.企業CD "
	xSql = xSql & "          AND 時間帯企業設定.店舗CD = 0 "
	xSql = xSql & "          AND 時間帯企業設定.業態CD = 0 "
	xSql = xSql & "        LEFT JOIN M_勤怠ｼﾌﾄ時間帯設定 時間帯FCｵｰﾅｰ企業設定 "
	xSql = xSql & "           ON 時間帯FCｵｰﾅｰ企業設定.企業CD = M_企業修正.企業CD "
	xSql = xSql & "          AND 時間帯FCｵｰﾅｰ企業設定.店舗CD = 0 "
	xSql = xSql & "          AND 時間帯FCｵｰﾅｰ企業設定.業態CD = 0 "
	xSql = xSql & "      WHERE"
	xSql = xSql & "            作成日時 = ?"
    xSql = xSql & "        AND SESSIONID = ? "
	xSql = xSql & "        AND ｻｰﾊﾞｰ名 = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)

	xSql = xSql & " ) M勤怠ｼﾌﾄ時間帯設定 "
	xSql = xSql & "      ON SVE_ｼﾌﾄ表期間指定.企業CD = M勤怠ｼﾌﾄ時間帯設定.企業CD "
	xSql = xSql & "     AND SVE_ｼﾌﾄ表期間指定.店舗CD = M勤怠ｼﾌﾄ時間帯設定.店舗CD "
	xSql = xSql & " WHERE   作成日時 = ? "
    xSql = xSql & "     AND SESSIONID = ? "
	xSql = xSql & "     AND ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     SVE_ｼﾌﾄ表期間指定.企業CD"
	xSql = xSql & "   , SVE_ｼﾌﾄ表期間指定.店舗CD"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)

	'SQL実行(SELECT)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rRcdCount, rarrRecordTbl, "afGetJikantai_SyomiNinzu(prexiew_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
	End Select

	Set xParameterList = Nothing
	afGetJikantai_SyomiNinzu = True

End Function

Function afInsertSyomiNinzu_Jikantai (ByVal vlngKigyoCD, ByVal vintTenpoCD, ByVal vstrTimeRyakuName, ByVal vstrStartTime, ByVal vstrFinishTime, ByVal vIdx)
'************************************************************************
'*  関数名      : Function afInsertSyomiNinzu_Jikantai()
'*  機能概要    : 取得したデータで設定がある時間帯分ループして時間帯ごとの正味人数を登録する
'*  引数        : vlngKigyoCD：企業CD
'*              : vintTenpoCD：店舗CD
'*              : vstrTimeRyakuName：時間帯略称
'*              : vstrStartTime：開始時間
'*              : vstrFinishTime：終了時間
'*              : vIdx：時間帯名称の種類
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3  新規作成 by 安田
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 24hシフトの時間帯判定バグ対応 by 吉村
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx

	afInsertSyomiNinzu_Jikantai = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " INSERT INTO SVE_ｼﾌﾄ表期間指定( "
	xSql = xSql & "     作成日時"
    xSql = xSql & "   , SESSIONID"
	xSql = xSql & "   , ｻｰﾊﾞｰ名"
	xSql = xSql & "   , 企業CD"
	xSql = xSql & "   , 企業CDL "
	xSql = xSql & "   , 企業名称L "
	xSql = xSql & "   , 企業名称R "
	xSql = xSql & "   , 年月日"
	xSql = xSql & "   , ｼﾌﾄ作成日時"
	xSql = xSql & "   , 店舗ﾌﾗｸﾞ"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 店舗名称"
	xSql = xSql & "   , 部署CD"
	xSql = xSql & "   , 社員CD"
	xSql = xSql & "   , 時間帯"
	xSql = xSql & "   , データ区分"
	xSql = xSql & "   , 表示順"
	xSql = xSql & "   , 応援ﾌﾗｸﾞ"
	For xIdx = 1 To apstrKikanDateNissu
		xSql = xSql & "   , 正味人数" & xIdx
	Next
	xSql = xSql & " ) "
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "     作成日時"
    xSql = xSql & "   , SESSIONID"
	xSql = xSql & "   , ｻｰﾊﾞｰ名"
	xSql = xSql & "   , 企業CD"
	xSql = xSql & "   , 企業CDL "
	xSql = xSql & "   , 企業名称L "
	xSql = xSql & "   , 企業名称R "
	xSql = xSql & "   , 年月日"
	xSql = xSql & "   , ｼﾌﾄ作成日時"
	xSql = xSql & "   , 店舗ﾌﾗｸﾞ"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 店舗名称"
	xSql = xSql & "   , 99999 "
	xSql = xSql & "   , 0 "
	xSql = xSql & "   , ? + '(' + ? + '～' + ? + ')' AS 時間帯"
	Call xParameterList.AddVarchar(vstrTimeRyakuName, 4)              	'時間帯略称, varchar(4)
	Call xParameterList.AddVarchar(vstrStartTime, 5)              	    '開始時刻, varchar(5)
	Call xParameterList.AddVarchar(vstrFinishTime, 5)              	    '終了時刻, varchar(5)
	xSql = xSql & "   ,1 ﾃﾞｰﾀ区分"
	xSql = xSql & "   ,? 表示順"
	Call xParameterList.AddNumeric(vIdx, 3, 0)			        'ループカウンタ, Numeric(3)
	xSql = xSql & "   , 0 "
	For xIdx = 1 To apstrKikanDateNissu
		xSql = xSql & "   , SUM( "
		xSql = xSql & "     CASE "
		If vstrFinishTime = "" Then
			vstrFinishTime = vstrStartTime
		End If
		
		If vstrStartTime < vstrFinishTime Then
            xSql = xSql & " WHEN "
            xSql = xSql & " (? <= 時間帯出勤" & xIdx & " AND 時間帯出勤" & xIdx & " < ?)"
            Call xParameterList.AddVarchar(vstrStartTime, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vstrFinishTime, 5) '終了時刻:Varchar(5)
            xSql = xSql & " OR (? < 時間帯退勤" & xIdx & " AND 時間帯退勤" & xIdx & " <= ?)"
            Call xParameterList.AddVarchar(vstrStartTime, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vstrFinishTime, 5) '終了時刻:Varchar(5)
            xSql = xSql & " OR (時間帯出勤" & xIdx & " <= ? AND ? <= 時間帯退勤" & xIdx & ")"
            Call xParameterList.AddVarchar(vstrStartTime, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vstrFinishTime, 5) '終了時刻:Varchar(5)
            xSql = xSql & " OR (時間帯退勤" & xIdx & " < 時間帯出勤" & xIdx & " AND (時間帯出勤" & xIdx & " <= ? OR ? <= 時間帯退勤" & xIdx & "))"
            Call xParameterList.AddVarchar(vstrStartTime, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vstrFinishTime, 5) '終了時刻:Varchar(5)
		Else
			xSql = xSql & "     WHEN (時間帯出勤" & xIdx & " >= 時間帯退勤" & xIdx & ") "                    '出勤 > 退勤
			xSql = xSql & "       OR ('00:00' <= 時間帯出勤" & xIdx & " AND 時間帯出勤" & xIdx & " < ?) "   '00:00 <= 出勤 < 終了時刻
			xSql = xSql & "       OR (? < 時間帯退勤" & xIdx & " AND 時間帯退勤" & xIdx & " <= '24:00') "   '開始時刻 < 退勤 <= 24:00
			
			Call xParameterList.AddVarchar(vstrFinishTime, 5)              	    '終了時刻, varchar(5)
			Call xParameterList.AddVarchar(vstrStartTime, 5)              	    '開始時刻, varchar(5)
		End If
		xSql = xSql & "       THEN 1 "
		xSql = xSql & "       ELSE 0 "
		xSql = xSql & "       END"
		xSql = xSql & "   ) AS 正味人数" & xIdx
	Next
		
	xSql = xSql & " FROM"
	xSql = xSql & "   SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " WHERE"
	xSql = xSql & "       作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & "   AND 企業CD = ? "
	xSql = xSql & "   AND 店舗CD = ? "
	xSql = xSql & "   AND データ区分 = 0 "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)               'ｻｰﾊﾞｰ名, varchar(20)
	Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)			        '企業CD, Numeric(8)
	Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)			        '店舗CD, Numeric(4)

	xSql = xSql & " GROUP BY"
	xSql = xSql & "     作成日時"
    xSql = xSql & "   , SESSIONID"
	xSql = xSql & "   , ｻｰﾊﾞｰ名"
	xSql = xSql & "   , 企業CD"
	xSql = xSql & "   , 企業CDL "
	xSql = xSql & "   , 企業名称L "
	xSql = xSql & "   , 企業名称R "
	xSql = xSql & "   , 年月日"
	xSql = xSql & "   , ｼﾌﾄ作成日時"
	xSql = xSql & "   , 店舗ﾌﾗｸﾞ"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 店舗名称"

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertSyomiNinzu_Jikantai(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	afInsertSyomiNinzu_Jikantai = True

End Function



Function afGetShiftPattern_SyomiNinzu(ByRef rarrRecordTbl,ByRef rRcdCount )
'************************************************************************
'*  関数名      : Function afGetShiftPattern_SyomiNinzu()
'*  機能概要    :  シフトパターンを取得する
'*  引数        : rarrRecordTbl：取得した時間帯格納配列
'*              : rRcdCount：取得件数
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx

	afGetShiftPattern_SyomiNinzu = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     SVE_ｼﾌﾄ表期間指定.企業CD"
	xSql = xSql & "   , SVE_ｼﾌﾄ表期間指定.店舗CD"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.開始時刻"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.終了時刻"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順 "
	xSql = xSql & " FROM"
	xSql = xSql & "   SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & "   INNER JOIN M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "      ON SVE_ｼﾌﾄ表期間指定.企業CD = M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "     AND ("
	For xIdx = 1 To apstrKikanDateNissu
		If xIdx <> 1 Then
			xSql = xSql & " OR "
		End If
		xSql = xSql & "     SVE_ｼﾌﾄ表期間指定.ﾊﾟﾀｰﾝCD" & xIdx & " = M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
	Next
	xSql = xSql & " ) "
	xSql = xSql & " WHERE"
	xSql = xSql & "       作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     SVE_ｼﾌﾄ表期間指定.企業CD"
	xSql = xSql & "   , SVE_ｼﾌﾄ表期間指定.店舗CD"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ略称"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.開始時刻"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.終了時刻"
	xSql = xSql & "   , M_ｼﾌﾄﾊﾟﾀｰﾝ.表示順 "
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT"
	xSql = xSql & "     企業CD"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 0 AS ﾊﾟﾀｰﾝCD"
	xSql = xSql & "   , 'ﾊﾟﾀｰﾝ外' AS ｼﾌﾄﾊﾟﾀｰﾝ略称"
	xSql = xSql & "   , '' AS 開始時刻"
	xSql = xSql & "   , '' AS 終了時刻"
	xSql = xSql & "   , 999999 AS 表示順 "
	xSql = xSql & " FROM"
	xSql = xSql & "   SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " WHERE"
	xSql = xSql & "       作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     企業CD"
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     SVE_ｼﾌﾄ表期間指定.企業CD"
	xSql = xSql & "   , SVE_ｼﾌﾄ表期間指定.店舗CD"
	xSql = xSql & "   , 表示順"
	xSql = xSql & "   , 開始時刻"
	xSql = xSql & "   , 終了時刻"
	xSql = xSql & "   , ﾊﾟﾀｰﾝCD"

	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)

	'SQL実行(SELECT)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rRcdCount, rarrRecordTbl, "afGetShiftPattern_SyomiNinzu(prexiew_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
	End Select

	Set xParameterList = Nothing
	afGetShiftPattern_SyomiNinzu = True

End Function


Function afInsertSyomiNinzu_ShiftPattern(ByVal varrRecordTbl, ByVal vIdx)
'************************************************************************
'*  関数名      : Function afInsertSyomiNinzu_ShiftPattern()
'*  機能概要    : 取得したﾊﾟﾀｰﾝCD分ループしてﾊﾟﾀｰﾝCD毎の正味人数を登録する
'*  引数        : varrRecordTbl：ｼﾌﾄﾊﾟﾀｰﾝ格納配列
'*              : vIdx：ｼﾌﾄﾊﾟﾀｰﾝ格納配列Index
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx

	Const P_CON_KIGYOCD = 0
	Const P_CON_TENPOCD = 1
	Const P_CON_PATTERNCD = 2
	Const P_CON_PATTERNNAME = 3
	Const P_CON_STARTTIME = 4
	Const P_CON_FINISHTIME = 5
	Const P_CON_HYOKIJUN = 6

	afInsertSyomiNinzu_ShiftPattern = False

	Set xParameterList = New ParameterList

	xSql = xSql & ""
	xSql = xSql & " INSERT INTO SVE_ｼﾌﾄ表期間指定( "
	xSql = xSql & "     作成日時"
    xSql = xSql & "   , SESSIONID"
	xSql = xSql & "   , ｻｰﾊﾞｰ名"
	xSql = xSql & "   , 企業CD"
	xSql = xSql & "   , 企業CDL "
	xSql = xSql & "   , 企業名称L "
	xSql = xSql & "   , 企業名称R "
	xSql = xSql & "   , 年月日"
	xSql = xSql & "   , ｼﾌﾄ作成日時"
	xSql = xSql & "   , 店舗ﾌﾗｸﾞ"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 店舗名称"
	xSql = xSql & "   , 部署CD"
	xSql = xSql & "   , 社員CD"
	xSql = xSql & "   , 時間帯"
	xSql = xSql & "   , データ区分 "
	xSql = xSql & "   , 表示順"
	xSql = xSql & "   , 応援ﾌﾗｸﾞ"
	For xIdx = 1 To apstrKikanDateNissu
		xSql = xSql & "   , 正味人数" & xIdx
	Next
	xSql = xSql & " ) "
	xSql = xSql & " SELECT"
	xSql = xSql & "     作成日時"
    xSql = xSql & "   , SESSIONID"
	xSql = xSql & "   , ｻｰﾊﾞｰ名"
	xSql = xSql & "   , 企業CD"
	xSql = xSql & "   , 企業CDL "
	xSql = xSql & "   , 企業名称L "
	xSql = xSql & "   , 企業名称R "
	xSql = xSql & "   , 年月日"
	xSql = xSql & "   , ｼﾌﾄ作成日時"
	xSql = xSql & "   , 店舗ﾌﾗｸﾞ"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 店舗名称"
	xSql = xSql & "   , 99999"
	xSql = xSql & "   , 0"
	xSql = xSql & "   , CASE "
	xSql = xSql & "     WHEN 0 = ? "
	xSql = xSql & "     THEN 'ﾊﾟﾀｰﾝ外(時間入力)' "
	xSql = xSql & "     ELSE ? + '(' + ? + '～' + ? + ')' "
	xSql = xSql & "     END AS 氏名"
	Call xParameterList.AddNumeric(varrRecordTbl(P_CON_PATTERNCD,vIdx), 5, 0)			        'ﾊﾟﾀｰﾝCD, Numeric(5)
	Call xParameterList.AddVarchar(varrRecordTbl(P_CON_PATTERNNAME,vIdx), 30)              	    'ﾊﾟﾀｰﾝ略称, varchar(30)
	Call xParameterList.AddVarchar(varrRecordTbl(P_CON_STARTTIME,vIdx), 5)              	    '開始時刻, varchar(5)
	Call xParameterList.AddVarchar(varrRecordTbl(P_CON_FINISHTIME,vIdx), 5)              	    '終了時刻, varchar(5)

	xSql = xSql & "   ,1 ﾃﾞｰﾀ区分"
	xSql = xSql & "   , ? "
	xSql = xSql & "   , 0"
	Call xParameterList.AddNumeric(vIdx, 3, 0)			        'ループカウンタ, Numeric(3)
	For xIdx = 1 To apstrKikanDateNissu
		xSql = xSql & "   , SUM(CASE WHEN ﾊﾟﾀｰﾝCD" & xIdx & " = ? AND 時間帯出勤" & xIdx & " <> '' "
		Call xParameterList.AddNumeric(varrRecordTbl(P_CON_PATTERNCD,vIdx), 5, 0)			    'ﾊﾟﾀｰﾝCD, Numeric(5)
		xSql = xSql & "       THEN 1 ELSE 0  END"
		xSql = xSql & "   ) AS 正味人数" & xIdx
	Next
	xSql = xSql & " FROM"
	xSql = xSql & "   SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " WHERE"
	xSql = xSql & "       作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & "   AND 企業CD = ? "
	xSql = xSql & "   AND 店舗CD = ? "
	'xSql = xSql & "   AND ﾊﾟﾀｰﾝCD = ? "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     作成日時"
    xSql = xSql & "   , SESSIONID"
	xSql = xSql & "   , ｻｰﾊﾞｰ名"
	xSql = xSql & "   , 企業CD"
	xSql = xSql & "   , 企業CDL "
	xSql = xSql & "   , 企業名称L "
	xSql = xSql & "   , 企業名称R "
	xSql = xSql & "   , 年月日"
	xSql = xSql & "   , ｼﾌﾄ作成日時"
	xSql = xSql & "   , 店舗ﾌﾗｸﾞ"
	xSql = xSql & "   , 店舗CD"
	xSql = xSql & "   , 店舗名称"

	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	   		 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       	 'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                      		 'ｻｰﾊﾞｰ名, varchar(20)
	Call xParameterList.AddNumeric(varrRecordTbl(P_CON_KIGYOCD,vIdx), 8, 0)			 '企業CD, Numeric(8)
	Call xParameterList.AddNumeric(varrRecordTbl(P_CON_TENPOCD,vIdx), 4, 0)			 '店舗CD, Numeric(4)
	'Call xParameterList.AddNumeric(varrRecordTbl(P_CON_PATTERNCD,vIdx), 5, 0) 		 'ﾊﾟﾀｰﾝCD, AddNumeric(5)

	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertSyomiNinzu_ShiftPattern(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	afInsertSyomiNinzu_ShiftPattern = True

End Function

Function afUpdate_Sum_SyomiNinzu ()
'************************************************************************
'*  関数名      : Function afUpdate_Sum_SyomiNinzu()
'*  機能概要    : 正味人数計の更新
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*            　: Rev15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx

	afUpdate_Sum_SyomiNinzu = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " UPDATE SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " SET "
	xSql = xSql & "   正味人数計 = ("
	For xIdx = 1 To apstrKikanDateNissu
		If xIdx <> 1 Then
			xSql = xSql & " + "
		End If
		xSql = xSql & "    正味人数" & xIdx
	Next
	xSql = xSql & " ) "
	xSql = xSql & "   WHERE 作成日時 = ? "
    xSql = xSql & "     AND SESSIONID = ? "
	xSql = xSql & "     AND ｻｰﾊﾞｰ名 = ? "
	xSql = xSql & "     AND データ区分 = 1 "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)               'ｻｰﾊﾞｰ名, varchar(20)

	'Update実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_Sum_SyomiNinzu(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	afUpdate_Sum_SyomiNinzu = True

End Function



Function afUpdateWeekKubun()
'************************************************************************
'*  関数名      : Function afUpdateWeekKubun()
'*  機能概要    : 曜日区分の更新
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 15.9.18  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx

	afUpdateWeekKubun = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " UPDATE SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " SET "
	For xIdx = 1 To apstrKikanDateNissu
		If xIdx <> 1 Then
			xSql = xSql & " , "
		End If
		xSql = xSql & " 曜日区分" & xIdx
        xSql = xSql & " = CASE WHEN EXISTS ( SELECT * FROM M_祝祭日 WHERE M_祝祭日.年月日 = DATEADD(day, " & xIdx - 1 & ", SVE_ｼﾌﾄ表期間指定.年月日) )"
        xSql = xSql & "        THEN 2 "
        xSql = xSql & "        ELSE "
        xSql = xSql & "            CASE DATEPART(DW, DATEADD(day, " & xIdx - 1 & ", SVE_ｼﾌﾄ表期間指定.年月日)) "
        xSql = xSql & "            WHEN 7 THEN 1 "
        xSql = xSql & "            WHEN 1 THEN 2 "
        xSql = xSql & "                   ELSE 0 "
        xSql = xSql & "            END "
        xSql = xSql & "        END "
	Next
	xSql = xSql & "  FROM SVE_ｼﾌﾄ表期間指定 "
    xSql = xSql & "  LEFT JOIN M_祝祭日 "
    xSql = xSql & "         ON M_祝祭日.年月日 = SVE_ｼﾌﾄ表期間指定.年月日 "
	xSql = xSql & "  WHERE 作成日時 = ? "
    xSql = xSql & "    AND SESSIONID = ? "
	xSql = xSql & "    AND ｻｰﾊﾞｰ名 = ? "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)               'ｻｰﾊﾞｰ名, varchar(20)

	'Update実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWeekKubun(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	afUpdateWeekKubun = True

End Function


Function afGetJugyoinName(ByVal varrKigyoCD)
'************************************************************************
'*  関数名      : Function afGetJugyoinName()
'*  機能概要    : 従業員名称を取得する
'*  引数        : varrKigyoCD:企業CD
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 21.7.14 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xParameterList
	Dim xarrJugyoinInfoCnt
	Dim xarrJugyoinInfo()

	afGetJugyoinName = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "   M_社員.氏名 "
	xSql = xSql & " FROM M_社員 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   企業CD IN( "
	For xIdx = 0 To UBound(varrKigyoCD,2)
		If xIdx = 0 Then
			xSql = xSql & " ? "
		Else
			xSql = xSql & " ,? "
		End If
		Call xParameterList.AddNumeric(varrKigyoCD(0,xIdx), 8, 0)              	'企業CD, Numeric(8)
	Next
	xSql = xSql & "  ) "
	xSql = xSql & " AND M_社員.表示用社員CD = ? "
	Call xParameterList.AddNumeric(aplngJyugyoinCD, 8, 0)                   	'従業員CD, Numeric(8)
	If apintJugyoinKbnMethod = P_CON_SYAIN_SHITEI Then
		xSql = xSql & "  AND M_社員.社員区分   = 0 "
	ElseIf apintJugyoinKbnMethod = P_CON_PA_SHITEI Then
		xSql = xSql & "  AND (M_社員.社員区分   = 1 "
		xSql = xSql & "  OR M_社員.社員区分   = 2 )"
	End If

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xarrJugyoinInfoCnt, xarrJugyoinInfo, "afGetJugyoinName(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			apstrMessage	   = MSG_INF007
			Set xParameterList = Nothing
			Exit Function
		Case Else
			'SQL_SUCCESS
			If xarrJugyoinInfoCnt > 1 Then
				apstrJugyoinName = ""
			Else
				apstrJugyoinName = xarrJugyoinInfo(0,0)
			End If
	End Select

	Set xParameterList = Nothing
	afGetJugyoinName = True

End Function


Function asOuenCheck(ByRef rintOuenFlg )
'************************************************************************
'*  関数名      : Function asOuenCheck()
'*  機能概要    : 応援ﾃﾞｰﾀ存在チェック
'*  引数        : rarrRecordTbl：取得した時間帯格納配列
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 21.7.12 No.230 シフト管理表示用社員CD使用可能対応 by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xarrRecordTbl()

	asOuenCheck = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "   企業CD"
	xSql = xSql & " FROM"
	xSql = xSql & "   SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & "      WHERE"
	xSql = xSql & "            作成日時 = ?"
    xSql = xSql & "        AND SESSIONID = ? "
	xSql = xSql & "        AND ｻｰﾊﾞｰ名 = ?"
	xSql = xSql & "        AND 応援ﾌﾗｸﾞ = 1"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)              	    '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'ｻｰﾊﾞｰ名, varchar(20)

	'SQL実行(SELECT)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCount, xarrRecordTbl, "asOuenCheck(prexiew_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			rintOuenFlg = 0
		Case Else
			rintOuenFlg = 1
	End Select
	Set xParameterList = Nothing
	asOuenCheck = True

End Function

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************

	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strMessage" : "<% = apstrMessage %>",
"strPdfName" : "<% = apstrPdfName %>",
"strPdfType" : "<% = apstrPdfType %>",
"strJugyoinName" : "<% = apstrJugyoinName %>"
}
<%
End Sub
%>
