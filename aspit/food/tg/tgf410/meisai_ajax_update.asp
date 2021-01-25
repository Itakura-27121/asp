<!-- meisai_ajax_update.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../tgf410/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf410/const.asp"-->
<!--#INCLUDE FILE="../tgf410/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
''<!--#INCLUDE FILE="../common/vbs_vbscript2.asp"-->

'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : 2014/05/21 Rev 14.5.21 レシピ展開DLLオブジェクト作成処理変更 by 福岡
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	'■変数宣言
	Dim xintTenpo				'-- 店舗
	Dim xintBumon				'-- 部門
	Dim xstrProductionDate		'-- 生産日
	
	Dim xstrUpdateErrCnt		'-- 更新エラー件数
	Dim xstrUpdateErrList()		'-- 更新エラー情報（企業食材CD、企業食材名称）

	Dim objBASP

    Call csCollectOperationLog("更新")

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
	Call asRequestDataSet_Update()
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
	'--------------------------------------------------
	' メイン処理（ワーク更新、データ登録）
	'--------------------------------------------------
	Call asMeisai_Update_Main()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成（HTML作成）
	'--------------------------------------------------------
	Response.Clear()

	Select Case apintResult
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE		'-- 処理タイムアウト
		Call afReturnErrorHtml("timeout","")
	Case P_CON_MEISAI_RESULT_ERROR					'-- エラー発生
		Call afReturnErrorHtml("err","")
	Case P_CON_MEISAI_RESULT_DATA_NONE				'-- 更新データ無し
		Call afReturnErrorHtml("data_none","")
	Case P_CON_MEISAI_RESULT_SUCCESS				'-- 処理成功
		if xstrUpdateErrCnt = 0 Then
		'-- 全データ更新成功
			Call afReturnErrorHtml("success","")
		Else
		'-- 更新エラーデータあり
			Call afReturnErrorHtml("success", asMakeHtml_UpdateErrorList)
		End If
	End Select


Sub asRequestDataSet_Update
'************************************************************************
'*	関数名		: Sub asRequestDataSet_Update
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	
	'----------------------------------------------
	' セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apstrSysDate		= cfSetDatetime()	
	aplngTenpoCd		= Trim(CStr(Session("wk_BrcCD")))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	
	apintResult			= ""

	'----------------------------------------------
	' リクエスト値の取得
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")

	apstrLogName   				= cfRequestToCStr("strLogName")
	apintKessanDay   			= cfRequestToCStr("hidKessanDay")
	apintGatsudoFlg   			= cfRequestToCStr("hidGatsudoFlg")
	apstrZaikoShimeYM			= cfRequestToCStr("hidZaikoShimeYM")
	apintMZaikoCtrlFlg			= cfRequestToCStr("hidMZaikoCtrlFlg")
	apstrNextZaikoShimeDay		= cfRequestToCStr("hidNextZaikoShimeDay")

	apintOutputPDFFlg			= cfRequestToCLng("intOutputPDFFlg", 0)
	apstrStartUpDateTime		= cfRequestToCStr("strStartUpDateTime")

	xintTenpo					= cfRequestToCLng("hidTenpoCd", 0)
	xintBumon					= cfRequestToCLng("hidBumonCd", 0)
	xstrProductionDate			= cfRequestToCStr("hidProductionDate")
	
	xstrDataList_SyokuzaiCd		= cfRequestToCStr("strDataList_SyokuzaiCd")
	xstrDataList_Input_Recip	= cfRequestToCStr("strDataList_Input_Recip")
	xstrDataList_Input_Zaiko	= cfRequestToCStr("strDataList_Input_Zaiko")
	
	apstrZaikoShimeJyokyoYM		= cfRequestToCStr("hidZaikoShimeJyokyoYM")
	apstrZaikoShimeJyokyoStatus	= cfRequestToCStr("hidZaikoShimeJyokyoStatus")
	
	Set objBASP = Nothing
	
End Sub

Sub asMeisai_Update_Main
'************************************************************************
'*	関数名		: Sub asMeisai_Update_Main
'*	機能概要	: ワーク更新、トランザクション登録・更新
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************

	'--------------------------------------------------
	' ワークテーブル「生産数」の更新
	'--------------------------------------------------
	If Not(afUpdateWK_Seisansu(apstrSessionID, _
								apstrStartUpDateTime, _
								xstrDataList_SyokuzaiCd, _
								xstrDataList_Input_Recip, _
								xstrDataList_Input_Zaiko, _
								apstrLogName)) Then

		Exit Sub
	End If
	
	
	'----------------------------------------------
	' 登録対象のデータ取得
	'----------------------------------------------				
	If Not (afGetWKData(apstrSessionID, apstrStartUpDateTime)) Then 
		Exit Sub
	End if


	'----------------------------------------------
	' トランザクションデータ登録・更新
	'----------------------------------------------	
	apintResult = P_CON_MEISAI_RESULT_ERROR			

	If Not (afUpdateTran_Meisai_Update(apstrHanseihinList)) Then 
		Exit Sub
	End If
	
	apintResult = P_CON_MEISAI_RESULT_SUCCESS

End Sub

Function afGetWKData(ByVal vstrSessionID, ByVal vstrStartUpDateTime)
'************************************************************************
'*  関数名      : Function afGetWKData
'*  機能概要    : トランザクション登録対象のデータをワークテーブルから取得
'*  引数        : ByVal vstrSessionID			: SessionID(IN)
'*		        : ByVal vstrStartUpDateTime		: 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	afGetWKData = False

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT "
    xSql = xSql & "	  企業食材CD "
    xSql = xSql & " , 企業食材名称 "
    xSql = xSql & " , レシピ登録数 "
    xSql = xSql & " , 在庫単位名 "
    xSql = xSql & " , 生産数_レシピ登録単位 "
    xSql = xSql & " , 生産数_在庫単位 "
	xSql = xSql & " FROM [SVG_半製品生産入力]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [生産数_在庫単位] <> [更新前生産数_在庫単位]"
	xSql = xSql & " ORDER BY 表示順"
	Call xParameterList.AddVarchar(vstrSessionID, 20)		'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrStartUpDateTime, 19)	'-- 作成日時…Varchar(19)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintHanseihinListCnt, apstrHanseihinList, "afGetWKData(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetWKData(meisai_ajax_update.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintResult = P_CON_MEISAI_RESULT_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

	afGetWKData = True

End Function

Function afGetTanaoroshiDay(ByVal vSyokuzaiCd, ByRef rTanaDay)
'************************************************************************
'*  関数名      : Function afGetTanaoroshiDay
'*  機能概要    : 対象食材の最終棚卸日を取得
'*  引数        : ByRef vSyokuzaiCd	: 対象の食材CD(IN)
'*		        : ByRef rTanaDay	: 最終棚卸日(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	afGetTanaoroshiDay = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "		MAX(年月日)"
	xSql = xSql & " FROM [G_棚卸F] WITH (NOLOCK)"	
	xSql = xSql & " 	WHERE 企業CD = ? "
	xSql = xSql & " 	AND 店舗CD = ? "
	xSql = xSql & " 	AND 部門CD = ? "
	xSql = xSql & " 	AND 企業食材CD = ? "
	xSql = xSql & " GROUP BY"
	xSql = xSql & " 	企業CD, 店舗CD, 部門CD, 企業食材CD "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTanaoroshiDay(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rTanaDay = xTempTbl(0,0)
    Case SQL_DATA_NONE
		rTanaDay = "0000/00/00"
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing

	afGetTanaoroshiDay = True
	
End Function

Function afUpdateTran_Meisai_Update(ByVal vGetWKData())
'************************************************************************
'*	関数名		: Function afUpdateTran_Meisai_Update
'*  機能概要    : トランザクションテーブルのデータ登録・更新
'*  引数        : vGetWKData()		: 取得のワークデータ
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*            　: 2014/05/21 Rev 14.5.21 レシピ展開DLLオブジェクト作成処理変更 by 福岡
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRecCnt
	Dim xIdx

	Dim xGetData
	Dim xGetDataList()
	Dim xGetDataListCnt
	Dim xValue
	Dim xTarget
	Dim xTenpoKbn
	Dim xTanaDay
	
	Dim xblnZaikoShimeCheck '在庫締状況のチェックフラグ
	xblnZaikoShimeCheck = True
	
	If cfConnectDatabase = False Then
		Response.End
	End If	
	afUpdateTran_Meisai_Update = false
	
	xstrUpdateErrCnt = 0
	Erase xstrUpdateErrList
	
	'＜在庫更新対象判定＞
	If apstrNextZaikoShimeDay >= xstrProductionDate Then
	'-- 対象日が次回在庫締日より前
		xTarget = "当月"
	Else
	'-- 対象日が次回在庫締日より後
		xTarget = "翌月"
	End If

	'-- 店舗区分取得
	If Not(afGetTenpoKbn(aplngLogonKigyoCd, xintTenpo, xTenpoKbn)) Then Exit Function

	Set xParameterList = New ParameterList
	
	'▼▼▼ 取得した≪手動生産入庫食材≫毎にループ ここから ▼▼▼	
	For xIdx = 0 To Ubound(vGetWKData, 2)
		Do	'-- ループ制御（ループ中の次ループへをexit Doにて実装）
		
		'----------------------------------------------
		' 在庫締状況のチェック（トランザクション前） ※一度NGとなったら以降は全てNG
		'----------------------------------------------
		If xblnZaikoShimeCheck Then
			Dim xstrZaikoShimeJyokyoYM
			Dim xstrZaikoShimeJyokyoStatus
			If afGetZaikoShimeJyokyo(xstrZaikoShimeJyokyoYM, xstrZaikoShimeJyokyoStatus) Then
				If (apstrZaikoShimeJyokyoYM <> xstrZaikoShimeJyokyoYM) Or (apstrZaikoShimeJyokyoStatus <> xstrZaikoShimeJyokyoStatus) Then
					Call csOutputLogTxt(err.number, "afUpdateTran_Meisai_Update(meisai_ajax_update.asp):在庫締状況変動のため以降の処理を全てNGとする", "Error", "tgf410")
					xblnZaikoShimeCheck = False
				End If
			Else
				Call csOutputLogTxt(err.number, "afUpdateTran_Meisai_Update(meisai_ajax_update.asp):在庫締状況取得エラー", "Error", "tgf410")
				xblnZaikoShimeCheck = False
			End If
		End If
		If Not xblnZaikoShimeCheck Then
			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If
		
		'-- トランザクション開始
		objConn.BeginTrans
		
		'----------------------------------------------
		' 前回生産入力時の自動生産入庫・出庫を消しこむ　※G_在庫以外
		'----------------------------------------------
		'-- G_生産入庫Fから前回生産入力時の自動生産入庫データを消し込む
		If Not(afUpdateSeisanNyukoF("-", vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), P_CON_COL_SEISAN_IN, xRecCnt)) Then 
			'-- ロールバックして次ループへ
			objConn.RollbackTrans
			
			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If

		'-- G_出庫Fから前回生産入力時の自動生産出庫データを消し込む
		If Not(afUpdateSyukkoF("-", vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), P_CON_COL_SEISAN_OUT, xRecCnt)) Then
			'-- ロールバックして次ループへ
			objConn.RollbackTrans

			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If


		'----------------------------------------------
		' G_在庫Fから前回生産入力時の全生産入庫・出庫を消しこむ
		'----------------------------------------------
		'-- 最終棚卸日を取得
		If Not (afGetTanaoroshiDay(vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), xTanaDay)) Then 
			'-- ロールバックして次ループへ
			objConn.RollbackTrans
			
			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End if
		
		'-- G_在庫Fから前回生産入力時の手動生産入庫・出庫データを削除
		If Not(afUpdateDelZaikoF(P_CON_SYORITYPE_KESHIKOMI, xTarget, vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), xTanaDay)) Then
			'-- ロールバックして次ループへ
			objConn.RollbackTrans

			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If


		'----------------------------------------------
		' 前回生産入力時の手動生産入庫・出庫を消しこむ
		'----------------------------------------------
		'-- 【G_自動生産F_生産】から前回生産入力時の自動生産入庫・出庫データを削除
		If Not(afDeleteManualSeisanInOutData("G_自動生産F_生産", vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx))) Then
			'-- ロールバックして次ループへ
			objConn.RollbackTrans
			
			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If

		'-- 【G_生産入庫F】から前回生産入力時の手動生産入庫データを削除
		If Not(afDeleteManualSeisanInOutData("G_生産入庫F", vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx))) Then
			'-- ロールバックして次ループへ
			objConn.RollbackTrans
			
			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If

		'-- 【G_出庫F】から前回生産入力時の手動生産出庫データを削除
		If Not(afDeleteManualSeisanInOutData("G_出庫F", vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx))) Then
			'-- ロールバックして次ループへ
			objConn.RollbackTrans
			
			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If
	
		
		'----------------------------------------------
		' ≪手動生産入庫食材≫生産数_在庫単位が 0 以外の場合のみ後続処理を実施
		'----------------------------------------------
		If vGetWKData(P_CON_COL_INPUT_ZAIKOTANI, xIdx) <> 0 Then
			
			'----------------------------------------------
			' レシピ展開処理を実行、データロック
			'----------------------------------------------
			'-- レシピ展開処理
			If Not (cfEsecExpandRecipe(G_CON_RECIPE_HANS, _
										apstrSysDate, _
										aplngLogonKigyoCd, _
										xintTenpo, _
										0, _
										vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx))) Then
				'-- ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If
			
			'-- レシピ展開データロック（取得データが存在しない場合（他ユーザにより削除）、ロールバックして次ループへ）
			'-- 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
			xRecCnt = 0
			If Not (cfLockRecipe(G_CON_RECIPE_HANS, _
							aplngLogonKigyoCd, _
							xintTenpo, _
							vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
							xstrProductionDate, _
							xRecCnt)) Then 
				'-- ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If
			
			If xRecCnt = 0 Then
			'-- レシピ展開取得データがない場合
				'-- ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If
				
				
			'----------------------------------------------
			' 今回の手動生産入庫・出庫データを登録する ※G_在庫F以外
			'	- ①今回手動生産入庫データを 【G_生産入庫F】 に登録
			'	- ②今回手動生産出庫データを 【G_出庫F】　　 に登録
			'----------------------------------------------
			'-- ①今回手動生産入庫データを 【G_生産入庫F】 に登録
			If Not (afUpdateTran_SeisanNyukoDataToG_SeisanNyukoF(xTenpoKbn, _
																	xTarget, _
																	vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
																	vGetWKData(P_CON_COL_INPUT_ZAIKOTANI, xIdx), _
																	vGetWKData(P_CON_COL_RECIPE_BASE, xIdx))) Then
				'-- エラー時、ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If

			'-- ②今回手動生産出庫データを 【G_出庫F】 に登録
			If Not(afUpdateTran_SeisanSyukkoDataToTran(P_CON_SEISAN_MANUAL, _
														G_CON_SYUKO, _
														xTenpoKbn, _
														xTarget, _
														vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
														vGetWKData(P_CON_COL_INPUT_ZAIKOTANI, xIdx), _
														vGetWKData(P_CON_COL_RECIPE_BASE, xIdx))) Then
				'-- エラー時、ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If


			'----------------------------------------------
			' 今回の手動生産に伴う自動生産入庫・出庫データを登録 ※G_在庫F以外
			'	- ①今回自動生産入庫データを 【G_自動生産F_生産】 に登録
			'	- ②今回自動生産出庫データを 【G_自動生産F_生産】 に登録
			'	- ③G_自動生産F_生産に登録された自動生産入庫データを元に 【G_生産入庫F】 を登録
			'	- ④G_自動生産F_生産に登録された自動生産出庫データを元に 【G_出庫F】	 を登録
			'----------------------------------------------
			'-- ①今回自動生産入庫データを 【G_自動生産F_生産】 に登録
			If Not(afUpdateTran_SeisanNyukoDataToG_JidoSeisanF_Seisan(xTenpoKbn, _
																		xTarget, _
																		vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
																		vGetWKData(P_CON_COL_INPUT_ZAIKOTANI, xIdx), _
																		vGetWKData(P_CON_COL_RECIPE_BASE, xIdx))) Then
				'-- エラー時、ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If

			'-- ②今回自動生産出庫データを 【G_自動生産F_生産】 に登録
			If Not(afUpdateTran_SeisanSyukkoDataToTran(P_CON_SEISAN_AUTO, _
														G_CON_INOUT_SYUK, _
														xTenpoKbn, _
														xTarget, _
														vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
														vGetWKData(P_CON_COL_INPUT_ZAIKOTANI, xIdx), _
														vGetWKData(P_CON_COL_RECIPE_BASE, xIdx))) Then
				'-- エラー時、ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If


			'-- ③G_自動生産F_生産に登録された自動生産入庫データを元に 【G_生産入庫F】 を登録
			If Not(afUpdateTran_AutoSeisanDataToTran(P_CON_COL_SEISAN_IN, _
														vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
														vGetWKData(P_CON_COL_INPUT_ZAIKOTANI, xIdx))) Then
				'-- エラー時、ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If

			'-- ④G_自動生産F_生産に登録された自動生産出庫データを元に 【G_出庫F】	 を登録
			If Not(afUpdateTran_AutoSeisanDataToTran(P_CON_COL_SEISAN_OUT, _
														vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
														vGetWKData(P_CON_COL_INPUT_ZAIKOTANI, xIdx))) Then
				'-- エラー時、ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If


			'----------------------------------------------
			' 今回の手動生産に伴う全入庫・出庫データをG_在庫Fに登録する
			'----------------------------------------------
			If Not(afUpdateTran_SeisanInOutDataToZaikoF_Pram(xTarget, _
																vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx), _
																xTanaDay)) Then
				'-- ロールバックして次ループへ
				objConn.RollbackTrans
				
				Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
				xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
				xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
				xstrUpdateErrCnt = xstrUpdateErrCnt + 1
				Exit Do
			End If
			
		End If
		
		'----------------------------------------------
		' 在庫締状況のチェック（コミット前） ※一度NGとなったら以降は全てNG
		'----------------------------------------------
		If xblnZaikoShimeCheck Then
			Dim xstrZaikoShimeJyokyoYM
			Dim xstrZaikoShimeJyokyoStatus
			If afGetZaikoShimeJyokyo(xstrZaikoShimeJyokyoYM, xstrZaikoShimeJyokyoStatus) Then
				If (apstrZaikoShimeJyokyoYM <> xstrZaikoShimeJyokyoYM) Or (apstrZaikoShimeJyokyoStatus <> xstrZaikoShimeJyokyoStatus) Then
					Call csOutputLogTxt(err.number, "afUpdateTran_Meisai_Update(meisai_ajax_update.asp):在庫締状況変動のため以降の処理を全てNGとする", "Error", "tgf410")
					xblnZaikoShimeCheck = False
				End If
			Else
				Call csOutputLogTxt(err.number, "afUpdateTran_Meisai_Update(meisai_ajax_update.asp):在庫締状況取得エラー", "Error", "tgf410")
				xblnZaikoShimeCheck = False
			End If
		End If
		If Not xblnZaikoShimeCheck Then
			'-- ロールバックして次ループへ
			objConn.RollbackTrans
			
			Redim Preserve xstrUpdateErrList(1, xstrUpdateErrCnt)
			xstrUpdateErrList(0, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_CD, xIdx)
			xstrUpdateErrList(1, xstrUpdateErrCnt) = vGetWKData(P_CON_COL_SHOKUZAI_NM, xIdx)
			xstrUpdateErrCnt = xstrUpdateErrCnt + 1
			Exit Do
		End If
		
		'-- コミット
		objConn.CommitTrans

		Loop Until 1
	Next

' Add -S- Rev 14.5.21
    Call csDisposeObjRecipeDll  'レシピ展開DLLオブジェクトの解放
' Add -E- Rev 14.5.21
	
	Set xParameterList = Nothing    
    
	afUpdateTran_Meisai_Update = true

End Function

Function afUpdateSeisanNyukoF(ByVal vPlusMinus, ByVal vSyokuzaiCd, ByVal vInOutKbn, ByRef rRecCnt)
'************************************************************************
'*	関数名		: Function afUpdateSeisanNyukoF
'*  機能概要    : 自動生産G_生産入庫Fの更新(Minus(-)指定時は消し込み)
'*  引数        : vPlusMinus		: Plus(+) / Minus(-)
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vInOutKbn			: 入出庫区分(1:入庫、2:出庫)
'*		        : rRecCnt(OUT)		: 処理件数
'*  戻り値		: True : 正常 False : 異常
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	afUpdateSeisanNyukoF = False

	Set xParameterList = New ParameterList

	' ■ G_生産入庫Fの更新
	xSql = ""	
	xSql = xSql & " UPDATE [G_生産入庫F] SET"
	xSql = xSql & "  [入庫数量] = G_SNF.[入庫数量] " & vPlusMinus & " G_ZSFS.[数量] "
	xSql = xSql & " ,[入庫金額] = G_SNF.[入庫金額] " & vPlusMinus & " G_ZSFS.[金額] "
	xSql = xSql & " ,[ﾕｰｻﾞID] = ?"
	xSql = xSql & " ,[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

	'＜FROM＞
	xSql = xSql & " FROM G_生産入庫F G_SNF WITH (NOLOCK) "
	'＜join＞
	xSql = xSql & " LEFT JOIN G_自動生産F_生産 G_ZSFS WITH (NOLOCK) "
	xSql = xSql & " ON	G_SNF.企業CD = G_ZSFS.企業CD"
	xSql = xSql & " AND	G_SNF.店舗CD = G_ZSFS.店舗CD"
	xSql = xSql & " AND	G_SNF.部門CD = G_ZSFS.部門CD"
	xSql = xSql & " AND	G_SNF.生産日 = G_ZSFS.生産日"
	xSql = xSql & " AND	G_SNF.企業食材CD = G_ZSFS.企業食材CD"

	'＜WHERE＞
	xSql = xSql & " WHERE G_SNF.[企業CD] = ?"
	xSql = xSql & " AND G_SNF.[店舗CD] = ?"
	xSql = xSql & " AND G_SNF.[部門CD] = ?"
	xSql = xSql & " AND G_SNF.[生産日] = ?"
	xSql = xSql & " AND G_ZSFS.[半製品企業食材CD] = ?"
	xSql = xSql & " AND G_ZSFS.[入出庫区分] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫半製品企業食材CD…Varchar(13)
	Call xParameterList.AddNumeric(vInOutKbn, 1, 0)					'-- 入出庫区分…Numeric(1, 0)

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, rRecCnt, "afUpdateSeisanNyukoF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If
	Set xParameterList = Nothing
	afUpdateSeisanNyukoF = True

End Function

Function afInsertSeisanNyukoF_Pram(ByVal vPlusMinus, ByVal vSyokuzaiCd, ByVal vInOutKbn)
'************************************************************************
'*	関数名		: Function afInsertSeisanNyukoF_Pram
'*  機能概要    : G_生産入庫Fの更新(Minus(-)指定時は消し込み)
'*  引数        : vPlusMinus		: Plus(+) / Minus(-)
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vInOutKbn			: 入出庫区分(1:入庫、2:出庫)
'*  戻り値		: True : 正常 False : 異常
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	afInsertSeisanNyukoF_Pram = False

	Set xParameterList = New ParameterList

	' ■ G_生産入庫Fの登録
	xSql = ""	
	xSql = xSql & " INSERT INTO [G_生産入庫F] "
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 生産日"
	xSql = xSql & "     , 生産区分"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 入庫数量"
	xSql = xSql & "     , 入庫金額"
	xSql = xSql & "     , 入庫単価"
	xSql = xSql & "     , 入庫本部単価"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & "     ) "

	'＜SELECT＞
	xSql = xSql & " SELECT "
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 生産日"
	xSql = xSql & "     , 2"					'-- 生産区分 2(自動)
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 単価"
	xSql = xSql & "     , 本部単価"
	xSql = xSql & "     , ? "					'-- ﾕｰｻﾞID
	xSql = xSql & "     , ? "					'-- 更新日付
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

	'＜FROM＞
	xSql = xSql & " FROM G_自動生産F_生産 WITH (NOLOCK) "

	'＜WHERE＞
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [部門CD] = ?"
	xSql = xSql & " AND [生産日] = ?"
	xSql = xSql & " AND [半製品企業食材CD] = ?"
	xSql = xSql & " AND [入出庫区分] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫半製品企業食材CD…Varchar(13)
	Call xParameterList.AddNumeric(vInOutKbn, 1, 0)					'-- 入出庫区分…Numeric(1, 0)

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertSeisanNyukoF_Pram(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	afInsertSeisanNyukoF_Pram = True

End Function

Function afUpdateSyukkoF(ByVal vPlusMinus, ByVal vSyokuzaiCd, ByVal vInOutKbn, ByRef rRecCnt)
'************************************************************************
'*	関数名		: Function afUpdateSyukkoF
'*  機能概要    : G_出庫Fの更新(Minus(-)指定時は消し込み)
'*  引数        : vPlusMinus		: Plus(+) / Minus(-)
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vInOutKbn			: 入出庫区分(1:入庫、2:出庫)
'*		        : rRecCnt(OUT)		: 処理件数
'*  戻り値		: True : 正常 False : 異常
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	afUpdateSyukkoF = False

	Set xParameterList = New ParameterList

	' ■ G_出庫Fの更新
	xSql = ""	
	xSql = xSql & " UPDATE [G_出庫F] SET"
	xSql = xSql & "  [出庫数量] = G_SF.[出庫数量] " & vPlusMinus & " G_ZSFS.[数量] "
	xSql = xSql & " ,[出庫金額] = G_SF.[出庫金額] " & vPlusMinus & " G_ZSFS.[金額] "
	xSql = xSql & " ,[ﾕｰｻﾞID] = ?"
	xSql = xSql & " ,[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

	'＜FROM＞
	xSql = xSql & " FROM [G_出庫F] G_SF WITH (NOLOCK) "
	'＜join＞
	xSql = xSql & " LEFT JOIN G_自動生産F_生産 G_ZSFS WITH (NOLOCK) "
	xSql = xSql & " ON	G_SF.企業CD = G_ZSFS.企業CD"
	xSql = xSql & " AND	G_SF.店舗CD = G_ZSFS.店舗CD"
	xSql = xSql & " AND	G_SF.部門CD = G_ZSFS.部門CD"
	xSql = xSql & " AND	G_SF.出庫日 = G_ZSFS.生産日"
	xSql = xSql & " AND	G_SF.企業食材CD = G_ZSFS.企業食材CD"

	'＜WHERE＞
	xSql = xSql & " WHERE G_SF.[企業CD] = ?"
	xSql = xSql & " AND G_SF.[店舗CD] = ?"
	xSql = xSql & " AND G_SF.[部門CD] = ?"
	xSql = xSql & " AND G_SF.[出庫日] = ?"
	xSql = xSql & " AND G_SF.[出庫区分] = ?"
''	If vPlusMinus = "+" Then
''	'-- 消し込みの場合は条件としない
		xSql = xSql & " AND G_SF.[ﾒﾆｭｰCD] = ''"
''	End If
	xSql = xSql & " AND G_ZSFS.[半製品企業食材CD] = ?"
	xSql = xSql & " AND G_ZSFS.[入出庫区分] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(xstrProductionDate, 10)			'-- 出庫日…Varchar(10)
	Call xParameterList.AddNumeric(vInOutKbn, 1, 0)					'-- 出庫区分…Numeric(1, 0)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫半製品企業食材CD…Varchar(13)
	Call xParameterList.AddNumeric(vInOutKbn, 1, 0)					'-- 入出庫区分…Numeric(1, 0)

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, rRecCnt, "afUpdateSyukkoF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If
	Set xParameterList = Nothing
	afUpdateSyukkoF = True

End Function

Function afInsertSyukkoF_Pram(ByVal vPlusMinus, ByVal vSyokuzaiCd, ByVal vInOutKbn)
'************************************************************************
'*	関数名		: Function afInsertSyukkoF_Pram
'*  機能概要    : G_出庫Fの更新(Minus(-)指定時は消し込み)
'*  引数        : vPlusMinus		: Plus(+) / Minus(-)
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vInOutKbn			: 入出庫区分(1:入庫、2:出庫)
'*  戻り値		: True : 正常 False : 異常
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	afInsertSyukkoF_Pram = False

	Set xParameterList = New ParameterList

	' ■ G_出庫Fの登録
	xSql = ""	
	xSql = xSql & " INSERT INTO [G_出庫F] "
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 出庫日"
	xSql = xSql & "     , 出庫区分"
	xSql = xSql & "     , ﾒﾆｭｰCD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 出庫数量"
	xSql = xSql & "     , 出庫金額"
	xSql = xSql & "     , 出庫単価"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & "     ) "

	'＜SELECT＞
	xSql = xSql & " SELECT "
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 生産日"
	xSql = xSql & "     , 2"					'-- 出庫区分 2(生産出庫)
	xSql = xSql & "     , ''"					'-- ﾒﾆｭｰCD(空文字)
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 金額"
	xSql = xSql & "     , 単価"
	xSql = xSql & "     , ? "					'-- ﾕｰｻﾞID
	xSql = xSql & "     , ? "					'-- 更新日付
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

	'＜FROM＞
	xSql = xSql & " FROM G_自動生産F_生産 G_ZSFS WITH (NOLOCK) "

	'＜WHERE＞
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [部門CD] = ?"
	xSql = xSql & " AND [生産日] = ?"
	xSql = xSql & " AND [半製品企業食材CD] = ?"
	xSql = xSql & " AND [入出庫区分] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫半製品企業食材CD…Varchar(13)
	Call xParameterList.AddNumeric(vInOutKbn, 1, 0)					'-- 入出庫区分…Numeric(1, 0)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "     (SELECT * FROM G_出庫F G_SF "
    xSql = xSql & "      WHERE  G_SF.企業CD = G_ZSFS.企業CD "
    xSql = xSql & "         AND G_SF.店舗CD = G_ZSFS.店舗CD "
    xSql = xSql & "         AND G_SF.部門CD = G_ZSFS.部門CD "
    xSql = xSql & "         AND G_SF.出庫日 = G_ZSFS.生産日 "
    xSql = xSql & "         AND G_SF.企業食材CD = G_ZSFS.企業食材CD "
    xSql = xSql & "         AND G_SF.[ﾒﾆｭｰCD] = '' "
    xSql = xSql & "      ) "


	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertSyukkoF_Pram(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If
	Set xParameterList = Nothing
	afInsertSyukkoF_Pram = True

End Function

Function afUpdateDelZaikoF(ByVal vSyoriType, ByVal vTarget, ByVal vSyokuzaiCd, ByVal vTanaDay)
'************************************************************************
'*	関数名		: Function afUpdateDelZaikoF
'*  機能概要    : G_在庫Fの更新処理
'*  引数        : vSyoriType		: 更新処理タイプ（0:消し込み、1:登録）
'*		        : vTarget			: 在庫更新対象判定結果（当月 or 翌月）
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vTanaDay			: 対象食材の最終棚卸日
'*  戻り値		: True : 正常 False : 異常
'*  備考        : ※登録処理を別で処理
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xPlusMinus
	Dim xPlusMinus2
	Dim xResultCode
	
	afUpdateDelZaikoF = False

	If vSyoriType = 1 Then
        xPlusMinus  = "+"
        xPlusMinus2 = "-"
    Else
        xPlusMinus  = "-"
        xPlusMinus2 = "+"
    End If
	
	Set xParameterList = New ParameterList

	' ■ G_在庫Fの更新
	xSql = ""	
	xSql = xSql & " UPDATE [G_在庫F] SET"
	If vTanaDay < xstrProductionDate Then
		xSql = xSql & "		 [現在庫数] = ISNULL([現在庫数],0) " & xPlusMinus & " [入庫数量] " & xPlusMinus2 & " [出庫数量] "
		xSql = xSql & "		,[現在庫金額] = ISNULL([現在庫金額],0) " & xPlusMinus & " [入庫金額] " & xPlusMinus2 & " [出庫金額] "
	Else
		xSql = xSql & "		 [" & vTarget & "棚卸出庫数] = ISNULL([" & vTarget & "棚卸出庫数],0) " & xPlusMinus & " [入庫数量] " & xPlusMinus2 & " [出庫数量] "
		xSql = xSql & "		,[" & vTarget & "棚卸出庫金額] = ISNULL([" & vTarget & "棚卸出庫金額],0) " & xPlusMinus & " [入庫金額] " & xPlusMinus2 & " [出庫金額] "
	End If	
	xSql = xSql & "		,[" & vTarget & "生産出庫数] = ISNULL([" & vTarget & "生産出庫数],0) " & xPlusMinus & " [出庫数量] "
	xSql = xSql & "		,[" & vTarget & "生産出庫金額] = ISNULL([" & vTarget & "生産出庫金額],0) " & xPlusMinus & " [出庫金額] "
	xSql = xSql & "		,[" & vTarget & "生産入庫数] = ISNULL([" & vTarget & "生産入庫数],0) " & xPlusMinus & " [入庫数量] "
	xSql = xSql & "		,[" & vTarget & "生産入庫金額] = ISNULL([" & vTarget & "生産入庫金額],0) " & xPlusMinus & " [入庫金額] "
''	If vSyoriType = 1 Then
''	'-- 登録時、最終仕入情報を更新（条件付）
''		
''		xSql = xSql & "		,[" & vTarget & "末最終仕入日] = CASE WHEN ([生産日] >= [" & vTarget & "末最終仕入日]) AND ([入庫数量] > 0) THEN [生産日] ELSE [" & vTarget & "末最終仕入日] END "
''	End If
	
	xSql = xSql & "		,[ﾕｰｻﾞID] = ?"
	xSql = xSql & "		,[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

	'＜FROM＞
	xSql = xSql & " FROM G_在庫F G_ZF WITH (NOLOCK) "
	'＜join 前回生産入力時の手動生産入庫・出庫データ＞
''	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & " 	SELECT "
	xSql = xSql & " 		  企業CD, 店舗CD, 部門CD, 生産日, 企業食材CD "
	xSql = xSql & " 		, SUM(ISNULL(手動生産_入庫数量, 0)) + SUM(ISNULL(自動生産_入庫数量, 0)) [入庫数量] "
	xSql = xSql & " 		, SUM(ISNULL(手動生産_入庫金額, 0)) + SUM(ISNULL(自動生産_入庫金額, 0)) [入庫金額] "
	xSql = xSql & " 		, SUM(ISNULL(手動生産_出庫数量, 0)) + SUM(ISNULL(自動生産_出庫数量, 0)) [出庫数量] "
	xSql = xSql & " 		, SUM(ISNULL(手動生産_出庫金額, 0)) + SUM(ISNULL(自動生産_出庫金額, 0)) [出庫金額] "
	xSql = xSql & " 	FROM ("
	xSql = xSql & " 		" & afGetSeisanInOutData(vSyokuzaiCd, xParameterList)
	xSql = xSql & " 		) 前回生産入庫出庫"
	xSql = xSql & " 	GROUP BY"
	xSql = xSql & " 		企業CD, 店舗CD, 部門CD, 生産日, 企業食材CD "
	xSql = xSql & "		) 前回生産入庫出庫"
	xSql = xSql & " ON	G_ZF.企業CD = 前回生産入庫出庫.企業CD"
	xSql = xSql & " AND	G_ZF.店舗CD = 前回生産入庫出庫.店舗CD"
	xSql = xSql & " AND	G_ZF.部門CD = 前回生産入庫出庫.部門CD"
	xSql = xSql & " AND	G_ZF.企業食材CD = 前回生産入庫出庫.企業食材CD"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateDelZaikoF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If
	Set xParameterList = Nothing
	afUpdateDelZaikoF = True

End Function

Function afUpdateZaikoF(ByVal vTarget, ByVal vTanaDay, ByVal vSyokuzaiCd, _
								ByVal vNyukoSu, ByVal vNyukoKin, ByVal vSyukkoSu, ByVal vSyukkoKin, ByVal vTanka, ByVal vHnbTanka)
'************************************************************************
'*	関数名		: Function afUpdateZaikoF	
'*  機能概要    : G_在庫Fの登録処理
'*  引数        : vTarget			: 在庫更新対象判定結果（当月 or 翌月）
'*		        : vTanaDay			: 対象食材の最終棚卸日
'*		        : vSyokuzaiCd		: ≪入出庫データ≫企業食材CD
'*		        : vNyukoSu			: 入出庫データ[入庫数量]
'*		        : vNyukoKin			: 入出庫データ[入庫金額]
'*		        : vSyukkoSu			: 入出庫データ[出庫数量]
'*		        : vSyukkoKin		: 入出庫データ[出庫金額]
'*		        : vTanka			: 入出庫データ[単価]
'*		        : vHnbTanka			: 入出庫データ[本部単価]
'*  戻り値		: True : 正常 False : 異常
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	afUpdateZaikoF = False
	
	Set xParameterList = New ParameterList

	' ■ G_在庫Fの更新
	xSql = ""	
	xSql = xSql & " UPDATE [G_在庫F] SET"
	If vTanaDay < xstrProductionDate Then
		xSql = xSql & "		 [現在庫数] = ISNULL([現在庫数],0) + " & vNyukoSu & " - " & vSyukkoSu
		xSql = xSql & "		,[現在庫金額] = ISNULL([現在庫金額],0) + " & vNyukoKin & " - " & vSyukkoKin
	Else
		xSql = xSql & "		 [" & vTarget & "棚卸出庫数] = ISNULL([" & vTarget & "棚卸出庫数],0) + " & vNyukoSu & " - " & vSyukkoSu & " "
		xSql = xSql & "		,[" & vTarget & "棚卸出庫金額] = ISNULL([" & vTarget & "棚卸出庫金額],0) + " & vNyukoKin & " - " & vSyukkoKin
	End If	
	xSql = xSql & "		,[" & vTarget & "生産出庫数] = ISNULL([" & vTarget & "生産出庫数],0) + " & vSyukkoSu & " "
	xSql = xSql & "		,[" & vTarget & "生産出庫金額] = ISNULL([" & vTarget & "生産出庫金額],0) + " & vSyukkoKin
	xSql = xSql & "		,[" & vTarget & "生産入庫数] = ISNULL([" & vTarget & "生産入庫数],0) + " & vNyukoSu & " "
	xSql = xSql & "		,[" & vTarget & "生産入庫金額] = ISNULL([" & vTarget & "生産入庫金額],0) + " & vNyukoKin & " "
	'＜更新判定＞仕入日、最終仕入単価
	If (xstrProductionDate > apstrNextZaikoShimeDay) AND (vNyukoSu > 0) Then
	'-- 入庫データで対象が翌月(M_在庫ｺﾝﾄﾛｰﾙ(締年月)が存在しない、または、M_在庫ｺﾝﾄﾛｰﾙが存在し生産日＞翌在庫締日の場合)の場合は、翌月のみ更新対象

		xSql = xSql & "		,[翌月末最終仕入日] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([翌月末最終仕入日],'0000/00/00')) THEN '" & xstrProductionDate & "' ELSE [翌月末最終仕入日] END "
		xSql = xSql & "		,[翌月末最終仕入単価] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([翌月末最終仕入日],'0000/00/00')) THEN " & vTanka & " ELSE [翌月末最終仕入単価] END "
		xSql = xSql & "		,[翌月末本部最終仕入単価] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([翌月末最終仕入日],'0000/00/00')) THEN " & vHnbTanka & " ELSE [翌月末本部最終仕入単価] END "

	Else
		If (vNyukoSu > 0) Then
		'-- 入庫データのみ
			xSql = xSql & "		,[当月末最終仕入日] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([当月末最終仕入日],'0000/00/00')) THEN '" & xstrProductionDate & "' ELSE [当月末最終仕入日] END "
			xSql = xSql & "		,[翌月末最終仕入日] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([翌月末最終仕入日],'0000/00/00')) THEN '" & xstrProductionDate & "' ELSE [翌月末最終仕入日] END "
			xSql = xSql & "		,[当月末最終仕入単価] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([当月末最終仕入日],'0000/00/00')) THEN " & vTanka & " ELSE [当月末最終仕入単価] END "
			xSql = xSql & "		,[翌月末最終仕入単価] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([翌月末最終仕入日],'0000/00/00')) THEN " & vTanka & " ELSE [翌月末最終仕入単価] END "
			xSql = xSql & "		,[当月末本部最終仕入単価] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([当月末最終仕入日],'0000/00/00')) THEN " & vHnbTanka & " ELSE [当月末本部最終仕入単価] END "
			xSql = xSql & "		,[翌月末本部最終仕入単価] = CASE WHEN ('" & xstrProductionDate & "' >= ISNULL([翌月末最終仕入日],'0000/00/00')) THEN " & vHnbTanka & " ELSE [翌月末本部最終仕入単価] END "
		End if

	End If
	xSql = xSql & "		,[ﾕｰｻﾞID] = ?"
	xSql = xSql & "		,[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

	'＜FROM＞
	xSql = xSql & " FROM G_在庫F WITH (NOLOCK) "

	'＜WHERE＞
	xSql = xSql & " WHERE G_在庫F.[企業CD] = ?"
	xSql = xSql & " AND G_在庫F.[店舗CD] = ?"
	xSql = xSql & " AND G_在庫F.[部門CD] = ?"
	xSql = xSql & " AND G_在庫F.[企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪入出庫データ≫企業食材CD…Varchar(13)

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateZaikoF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If
	Set xParameterList = Nothing
	afUpdateZaikoF = True

End Function
	
Function afInsertZaikoF_Pram(ByVal vGatsudo, ByVal vTarget, ByVal vSyokuzaiCd, _
								ByVal vNyukoSu, ByVal vNyukoKin, ByVal vSyukkoSu, ByVal vSyukkoKin, ByVal vTanka, ByVal vHnbTanka)
'************************************************************************
'*	関数名		: Function afInsertZaikoF_Pram	
'*  機能概要    : G_在庫Fの登録処理
'*  引数        : vGatsudo			: 登録用の[年月]
'*		        : vTarget			: 在庫更新対象判定結果（当月 or 翌月）
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vNyukoSu			: 入出庫データ[入庫数量]
'*		        : vNyukoKin			: 入出庫データ[入庫金額]
'*		        : vSyukkoSu			: 入出庫データ[出庫数量]
'*		        : vSyukkoKin		: 入出庫データ[出庫金額]
'*		        : vTanka			: 入出庫データ[単価]
'*		        : vHnbTanka			: 入出庫データ[本部単価]
'*  戻り値		: True : 正常 False : 異常
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	afInsertZaikoF_Pram = False
	
	Set xParameterList = New ParameterList

	' ■ G_在庫Fの登録
	xSql = ""	
	xSql = xSql & " INSERT INTO [G_在庫F] "
	xSql = xSql & "     (企業CD "
	xSql = xSql & "     ,店舗CD "
	xSql = xSql & "     ,部門CD "
	xSql = xSql & "     ,企業食材CD "
	xSql = xSql & "     ,年月 "
	xSql = xSql & "     ,現在庫数 "
	xSql = xSql & "     ,現在庫金額 "
	xSql = xSql & "     ,現移動平均単価 "
	xSql = xSql & "     ,前月末棚卸数 "
	xSql = xSql & "     ,前月末棚卸金額 "
	xSql = xSql & "     ,前月末最終仕入単価 "
	xSql = xSql & "     ,前月末最終仕入出庫単価 "
	xSql = xSql & "     ,前月末月別総平均単価 "
	xSql = xSql & "     ,前月末本部最終仕入単価 "
	xSql = xSql & "     ,前月末本部最終仕入出庫単価 "
	xSql = xSql & "     ,前月末本部月別総平均単価 "
	xSql = xSql & "     ,当月仕入入庫数 "
	xSql = xSql & "     ,当月仕入入庫金額 "
	xSql = xSql & "     ,当月本部仕入入庫金額 "
	xSql = xSql & "     ,当月本部移動入庫数 "
	xSql = xSql & "     ,当月本部移動入庫金額 "
	xSql = xSql & "     ,当月移動入庫数 "
	xSql = xSql & "     ,当月移動入庫金額 "
	xSql = xSql & "     ,当月移動出庫数 "
	xSql = xSql & "     ,当月移動出庫金額 "
	xSql = xSql & "     ,当月売上出庫数 "
	xSql = xSql & "     ,当月売上出庫金額 "
	xSql = xSql & "     ,当月入力出庫数 "
	xSql = xSql & "     ,当月入力出庫金額 "
	xSql = xSql & "     ,当月ﾒﾆｭｰ廃棄数 "
	xSql = xSql & "     ,当月ﾒﾆｭｰ廃棄金額 "
	xSql = xSql & "     ,当月食材廃棄数 "
	xSql = xSql & "     ,当月食材廃棄金額 "
	xSql = xSql & "     ,当月棚卸出庫数 "
	xSql = xSql & "     ,当月棚卸出庫金額 "
	xSql = xSql & "     ,当月末棚卸数 "
	xSql = xSql & "     ,当月末棚卸金額 "
	xSql = xSql & "     ,当月末最終仕入日 "
	xSql = xSql & "     ,当月末最終仕入単価 "
	xSql = xSql & "     ,当月末本部最終仕入単価 "
	xSql = xSql & "     ,翌月仕入入庫数 "
	xSql = xSql & "     ,翌月仕入入庫金額 "
	xSql = xSql & "     ,翌月本部仕入入庫金額 "
	xSql = xSql & "     ,翌月本部移動入庫数 "
	xSql = xSql & "     ,翌月本部移動入庫金額 "
	xSql = xSql & "     ,翌月移動入庫数 "
	xSql = xSql & "     ,翌月移動入庫金額 "
	xSql = xSql & "     ,翌月移動出庫数 "
	xSql = xSql & "     ,翌月移動出庫金額 "
	xSql = xSql & "     ,翌月売上出庫数 "
	xSql = xSql & "     ,翌月売上出庫金額 "
	xSql = xSql & "     ,翌月入力出庫数 "
	xSql = xSql & "     ,翌月入力出庫金額 "
	xSql = xSql & "     ,翌月ﾒﾆｭｰ廃棄数 "
	xSql = xSql & "     ,翌月ﾒﾆｭｰ廃棄金額 "
	xSql = xSql & "     ,翌月食材廃棄数 "
	xSql = xSql & "     ,翌月食材廃棄金額 "
	xSql = xSql & "     ,翌月棚卸出庫数 "
	xSql = xSql & "     ,翌月棚卸出庫金額 "
	xSql = xSql & "     ,翌月末棚卸数 "
	xSql = xSql & "     ,翌月末棚卸金額 "
	xSql = xSql & "     ,翌月末最終仕入日 "
	xSql = xSql & "     ,翌月末最終仕入単価 "
	xSql = xSql & "     ,翌月末本部最終仕入単価 "
	xSql = xSql & "     ,当月生産出庫数 "
	xSql = xSql & "     ,当月生産出庫金額 "
	xSql = xSql & "     ,当月生産入庫数 "
	xSql = xSql & "     ,当月生産入庫金額 "
	xSql = xSql & "     ,翌月生産出庫数 "
	xSql = xSql & "     ,翌月生産出庫金額 "
	xSql = xSql & "     ,翌月生産入庫数 "
	xSql = xSql & "     ,翌月生産入庫金額 "
	xSql = xSql & "     ,ﾕｰｻﾞID "
	xSql = xSql & "     ,更新日付 "
	xSql = xSql & "     ) "
	xSql = xSql & " VALUES "
	xSql = xSql & "     (? "	'-- 企業CD
	xSql = xSql & "     ,? "	'-- 店舗CD
	xSql = xSql & "     ,? "	'-- 部門CD
	xSql = xSql & "     ,? "	'-- 企業食材CD
	xSql = xSql & "     ,? "	'-- 年月
	xSql = xSql & "     ,? "	'-- 現在庫数
	xSql = xSql & "     ,? "	'-- 現在庫金額
	xSql = xSql & "     ,? "	'-- 現移動平均単価
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)
	Call xParameterList.AddVarchar(vGatsudo, 7)						'-- 年月…Varchar(7)
	Call xParameterList.AddMoney(vNyukoSu - vSyukkoSu)				'-- [入庫数量]-[出庫数量]…Money
	Call xParameterList.AddNumeric(vNyukoKin - vSyukkoKin, 9, 0)	'-- [入庫金額]-[出庫金額]…Numeric(9, 0)
	Call xParameterList.AddMoney(vTanka)							'-- [単価]…Money
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	'＜更新判定＞
	If (xstrProductionDate > apstrNextZaikoShimeDay) AND (vNyukoSu > 0) Then
	'-- 入庫データで対象が翌月(M_在庫ｺﾝﾄﾛｰﾙ(締年月)が存在しない、または、M_在庫ｺﾝﾄﾛｰﾙが存在し生産日＞翌在庫締日の場合)の場合は、
	'-- 翌月のみ更新対象（当月は更新対象外）⇒単価情報は当月にもセットするように変更

		xSql = xSql & "     ,Null "
''		xSql = xSql & "     ,0 "
''		xSql = xSql & "     ,0 "
		xSql = xSql & "     ,? "	    '-- 当月末最終仕入単価
		xSql = xSql & "     ,? "	    '-- 当月末本部最終仕入単価
		Call xParameterList.AddMoney(vTanka)			'-- [単価]…Money
		Call xParameterList.AddMoney(vHnbTanka)			'-- [本部単価]…Money

	Else
	    If (vNyukoSu > 0) Then
	    '-- かつ、入庫数量 > 0の場合
		    xSql = xSql & "     ,? "	'-- 当月末最終仕入日
		    Call xParameterList.AddVarchar(xstrProductionDate, 10)	'-- 生産日…Varchar(10)
		Else
		    xSql = xSql & "     ,Null "
		End If

		xSql = xSql & "     ,? "	    '-- 当月末最終仕入単価
		xSql = xSql & "     ,? "	    '-- 当月末本部最終仕入単価
		Call xParameterList.AddMoney(vTanka)			'-- [単価]…Money
		Call xParameterList.AddMoney(vHnbTanka)			'-- [本部単価]…Money

	End If
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	xSql = xSql & "     ,0 "
	'＜更新判定＞
''	If (xstrProductionDate > apstrNextZaikoShimeDay) Then
''	'-- (M_在庫ｺﾝﾄﾛｰﾙ(締年月)が存在しない、または、M_在庫ｺﾝﾄﾛｰﾙが存在し生産日＞翌在庫締日の場合)
''
	    If (vNyukoSu > 0) Then
	    '-- かつ、入庫数量 > 0の場合
		    xSql = xSql & "     ,? "	'-- 翌月末最終仕入日
		    Call xParameterList.AddVarchar(xstrProductionDate, 10)	'-- 生産日…Varchar(10)
	    Else
		    xSql = xSql & "     ,Null "
	    End If

		xSql = xSql & "     ,? "	    '-- 翌月末最終仕入単価
		xSql = xSql & "     ,? "	    '-- 翌月末本部最終仕入単価
		Call xParameterList.AddMoney(vTanka)					'-- [単価]…Money
		Call xParameterList.AddMoney(vHnbTanka)					'-- [本部単価]…Money

''	Else
''		xSql = xSql & "     ,Null "
''		xSql = xSql & "     ,0 "
''		xSql = xSql & "     ,0 "
''
''	End If
	'＜更新判定＞
	If (xstrProductionDate <= apstrNextZaikoShimeDay) Then
	'-- M_在庫ｺﾝﾄﾛｰﾙ(締年月)が存在し生産日≦翌在庫締日の場合

		xSql = xSql & "     ,? "	'-- 当月生産出庫数
		xSql = xSql & "     ,? "	'-- 当月生産出庫金額
		xSql = xSql & "     ,? "	'-- 当月生産入庫数
		xSql = xSql & "     ,? "	'-- 当月生産入庫金額
		Call xParameterList.AddMoney(vSyukkoSu)				'-- [出庫数量]…Money
		Call xParameterList.AddNumeric(vSyukkoKin, 9, 0)	'-- [出庫金額]…Numeric(9, 0)
		Call xParameterList.AddMoney(vNyukoSu)				'-- [入庫数量]…Money
		Call xParameterList.AddNumeric(vNyukoKin, 9, 0)		'-- [入庫金額]…Numeric(9, 0)

	Else
		xSql = xSql & "     ,0 "
		xSql = xSql & "     ,0 "
		xSql = xSql & "     ,0 "
		xSql = xSql & "     ,0 "

	End If
	'＜更新判定＞
	If (xstrProductionDate > apstrNextZaikoShimeDay) Then
	'-- (M_在庫ｺﾝﾄﾛｰﾙ(締年月)が存在しない、または、M_在庫ｺﾝﾄﾛｰﾙが存在し生産日＞翌在庫締日の場合)

		xSql = xSql & "     ,? "	'-- 翌月生産出庫数
		xSql = xSql & "     ,? "	'-- 翌月生産出庫金額
		xSql = xSql & "     ,? "	'-- 翌月生産入庫数
		xSql = xSql & "     ,? "	'-- 翌月生産入庫金額
		Call xParameterList.AddMoney(vSyukkoSu)				'-- [出庫数量]…Money
		Call xParameterList.AddNumeric(vSyukkoKin, 9, 0)	'-- [出庫金額]…Numeric(9, 0)
		Call xParameterList.AddMoney(vNyukoSu)				'-- [入庫数量]…Money
		Call xParameterList.AddNumeric(vNyukoKin, 9, 0)		'-- [入庫金額]…Numeric(9, 0)

	Else
		xSql = xSql & "     ,0 "
		xSql = xSql & "     ,0 "
		xSql = xSql & "     ,0 "
		xSql = xSql & "     ,0 "

	End If
	xSql = xSql & "     ,? "	'-- ﾕｰｻﾞID
	xSql = xSql & "     ,? "	'-- 更新日付
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)
	xSql = xSql & "     ) "
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertZaikoF_Pram(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If
	Set xParameterList = Nothing
	afInsertZaikoF_Pram = True

End Function	
	
Function afGetSeisanInOutData(ByVal vSyokuzaiCd, ByRef rParameterList)
'************************************************************************
'*	関数名		: Function afGetSeisanInOutData
'*  機能概要    : 生産入庫・出庫データ取得SQL
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*  戻り値		: SQL文
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
	Dim xSql				'SQL文字列

	xSql = ""
	'＜UNION 手動生産入庫データ＞
	xSql = xSql & " 		SELECT 企業CD, 店舗CD, 部門CD, 生産日, 企業食材CD "
	xSql = xSql & " 			 , 入庫数量 手動生産_入庫数量, 入庫金額 手動生産_入庫金額 "
	xSql = xSql & " 			 , 0 手動生産_出庫数量, 0 手動生産_出庫金額 "
	xSql = xSql & " 			 , 0 自動生産_入庫数量, 0 自動生産_入庫金額 "
	xSql = xSql & " 			 , 0 自動生産_出庫数量, 0 自動生産_出庫金額 "
	xSql = xSql & " 			 , 入庫単価 手動生産_入庫単価, 入庫本部単価 手動生産_入庫本部単価 "
	xSql = xSql & " 			 , 0 手動生産_出庫単価 "
	xSql = xSql & " 			 , 0 自動生産_入庫単価, 0 自動生産_入庫本部単価 "
	xSql = xSql & " 			 , 0 自動生産_出庫単価, 0 自動生産_出庫本部単価 "
	xSql = xSql & " 		FROM G_生産入庫F WITH (NOLOCK)"
	xSql = xSql & " 		WHERE 企業CD = ? "
	xSql = xSql & " 		AND 店舗CD = ? "
	xSql = xSql & " 		AND 部門CD = ? "
	xSql = xSql & " 		AND 生産日 = ? "
	xSql = xSql & " 		AND 企業食材CD = ? "
	Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call rParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call rParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call rParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call rParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)
	xSql = xSql & " 		UNION "
	'＜UNION 手動生産出庫データ＞
''	xSql = xSql & " 		SELECT 企業CD, 店舗CD, 部門CD, 出庫日, ﾒﾆｭｰCD "
	xSql = xSql & " 		SELECT 企業CD, 店舗CD, 部門CD, 出庫日, 企業食材CD "
	xSql = xSql & " 				, 0, 0, 出庫数量, 出庫金額, 0, 0, 0, 0 "
	xSql = xSql & " 				, 0, 0, 出庫単価, 0, 0, 0, 0 "
	xSql = xSql & " 		FROM G_出庫F WITH (NOLOCK)"
	xSql = xSql & " 		WHERE 企業CD = ? "
	xSql = xSql & " 		AND 店舗CD = ? "
	xSql = xSql & " 		AND 部門CD = ? "
	xSql = xSql & " 		AND 出庫日 = ? "
	xSql = xSql & " 		AND 出庫区分 = 2 "
	xSql = xSql & " 		AND ﾒﾆｭｰCD = ? "
	Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call rParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call rParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call rParameterList.AddVarchar(xstrProductionDate, 10)			'-- 出庫日…Varchar(10)
	Call rParameterList.AddVarchar(vSyokuzaiCd, 20)					'-- ≪手動生産入庫食材≫企業食材CD…Varchar(20)
	xSql = xSql & " 		UNION "
	'＜UNION 自動生産入庫データ＞
''	xSql = xSql & " 		SELECT 企業CD, 店舗CD, 部門CD, 生産日, 半製品企業食材CD "
	xSql = xSql & " 		SELECT 企業CD, 店舗CD, 部門CD, 生産日, 企業食材CD "
	xSql = xSql & " 				, 0, 0, 0, 0, 数量, 金額, 0, 0 "
	xSql = xSql & " 				, 0, 0, 0, 単価, 本部単価, 0, 0"
	xSql = xSql & " 		FROM G_自動生産F_生産 WITH (NOLOCK)"
	xSql = xSql & " 		WHERE 企業CD = ? "
	xSql = xSql & " 		AND 店舗CD = ? "
	xSql = xSql & " 		AND 部門CD = ? "
	xSql = xSql & " 		AND 生産日 = ? "
	xSql = xSql & " 		AND 入出庫区分 = 1 "
	xSql = xSql & " 		AND 半製品企業食材CD = ? "
	Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call rParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call rParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call rParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call rParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)
	xSql = xSql & " 		UNION "
	'＜UNION 自動生産出庫データ＞
''	xSql = xSql & " 		SELECT 企業CD, 店舗CD, 部門CD, 生産日, 半製品企業食材CD "
	xSql = xSql & " 		SELECT 企業CD, 店舗CD, 部門CD, 生産日, 企業食材CD "
	xSql = xSql & " 				, 0, 0, 0, 0, 0, 0, 数量, 金額 "
	xSql = xSql & " 				, 0, 0, 0, 0, 0, 単価, 本部単価"
	xSql = xSql & " 		FROM G_自動生産F_生産 WITH (NOLOCK)"
	xSql = xSql & " 		WHERE 企業CD = ? "
	xSql = xSql & " 		AND 店舗CD = ? "
	xSql = xSql & " 		AND 部門CD = ? "
	xSql = xSql & " 		AND 生産日 = ? "
	xSql = xSql & " 		AND 入出庫区分 = 2 "
	xSql = xSql & " 		AND 半製品企業食材CD = ? "
	Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call rParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call rParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call rParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call rParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)

	afGetSeisanInOutData = xSql
End Function

Function afDeleteManualSeisanInOutData(ByVal vTargetNm, ByVal vSyokuzaiCd)
'************************************************************************
'*	関数名		: Function afDeleteManualSeisanInOutData
'*  機能概要    : 前回生産入力時の手動生産入庫・出庫を消しこむ
'*  引数        : vTargetNm			: 削除対象名
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*  戻り値		: True : 正常 False : 異常
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode	
	Dim xColDate
	Dim xColSyokuzai
	

	afDeleteManualSeisanInOutData = False

	Select Case vTargetNm
	Case "G_自動生産F_生産"
		xColDate		= "生産日"
		xColSyokuzai	= "半製品企業食材CD"
	Case "G_生産入庫F"
		xColDate		= "生産日"
		xColSyokuzai	= "企業食材CD"
	Case "G_出庫F"
		xColDate		= "出庫日"
		xColSyokuzai	= "ﾒﾆｭｰCD"
	End Select


	Set xParameterList = New ParameterList


	xSql = ""	
	xSql = xSql & " DELETE FROM [" & vTargetNm & "] "

	'＜WHERE＞
	xSql = xSql & " WHERE " & vTargetNm & ".[企業CD] = ?"
	xSql = xSql & " AND " & vTargetNm & ".[店舗CD] = ?"
	xSql = xSql & " AND " & vTargetNm & ".[部門CD] = ?"
	xSql = xSql & " AND " & vTargetNm & ".[" & xColDate & "] = ?"
	xSql = xSql & " AND " & vTargetNm & ".[" & xColSyokuzai & "] = ?"
	If vTargetNm = "G_出庫F" Then
		xSql = xSql & " AND " & vTargetNm & ".[出庫区分] = 2"
	End If
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)					'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDeleteManualSeisanInOutData(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If
	Set xParameterList = Nothing
	afDeleteManualSeisanInOutData = True

End Function

Function afUpdateTran_SeisanNyukoDataToG_SeisanNyukoF(ByVal vTenpoKbn, ByVal vTargetNm, _
									ByVal vSyokuzaiCd, ByVal vSeisansuZaiko, ByVal vRecipTourokuRyo)
'************************************************************************
'*	関数名		: Function afUpdateTran_SeisanNyukoDataToG_SeisanNyukoF
'*  機能概要    : 今回手動生産入庫データをG_生産入庫Fに登録
'*  引数        : vTenpoKbn			: 選択店舗の店舗区分
'*		        : vTargetNm			: 在庫対象月（当月、翌月）
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vSeisansuZaiko	: ≪手動生産入庫食材≫生産数_在庫単位
'*		        : vRecipTourokuRyo	: ≪手動生産入庫食材≫レシピ登録量(食材使用量)
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRecCnt
	Dim xGetData
	Dim xJyoken
	Dim xJyoken2
	Dim xResultCode

	afUpdateTran_SeisanNyukoDataToG_SeisanNyukoF = false
	
	Set xParameterList = New ParameterList


	'-- G_生産入庫Fの存在チェック
	xGetData = ""
	If Not (cfChkSeisanNyuukoF(aplngLogonKigyoCd, _
							xintTenpo, _
							xintBumon, _
							xstrProductionDate, _
							vSyokuzaiCd, _
							xGetData)) Then Exit Function
		
	If xGetData <> "" Then
	'-- データあり（更新処理）
    '直前でDELETEしているため、この処理は基本的に使われていないはず
		xSql = ""	
		xSql = xSql & " UPDATE [G_生産入庫F] SET"
		xSql = xSql & "  [入庫数量] = ?"
		xSql = xSql & " ,[入庫金額] = ROUND([入庫単価] * ?, 0)"
		xSql = xSql & " ,[ﾕｰｻﾞID] = ?"
		xSql = xSql & " ,[更新日付] = ?"
		Call xParameterList.AddMoney(vSeisansuZaiko)			'-- ≪手動生産入庫食材≫生産数_在庫単位…Money
		Call xParameterList.AddMoney(vSeisansuZaiko)			'-- ≪手動生産入庫食材≫生産数_在庫単位…Money
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

		xSql = xSql & " WHERE [企業CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		xSql = xSql & " AND [部門CD] = ?"
		xSql = xSql & " AND [生産日] = ?"
		xSql = xSql & " AND [企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'-- 企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(xintTenpo, 4, 0)				'-- 店舗CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)				'-- 部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrProductionDate, 10)		'-- 生産日…Varchar(10)
		Call xParameterList.AddVarchar(vSyokuzaiCd, 13)				'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)

		'INSERT実行
		xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afUpdateTran_SeisanNyukoDataToG_SeisanNyukoF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
		If xResultCode <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Exit Function
		End If
		
	Else
	'-- データなし（登録処理）

		'-- 選択店舗が配送部門かの判定による単価取得条件
		If vTenpoKbn <> 2 Then
			xJyoken = "MAX(MAIN.ロス管理区分) <> 0 OR MAX(MAIN.配送部門設定区分) <> 0"
		Else
			xJyoken = "MAX(MAIN.ロス管理区分) <> 0"
		End If

''		If (xGetDataList(G_CON_RECDATA_HANKBN, xIdx) = "0") OR (xGetDataList(G_CON_RECDATA_KAISOU, xIdx) = "4") OR (xGetDataList(G_CON_RECDATA_HAISOU, xIdx) = "1") Then
''		'-- ≪手動生産出庫食材≫半製品区分="0" or 階層番号="4" or ※配送部門設定="1"(対象店舗CDが配送部門以外の場合のみ有効) の場合
			xJyoken2 = ""
''		Else
''			xJyoken2 = " / CAST(" & CDbl(xGetDataList(G_CON_RECDATA_SYKCNT, xIdx)) & " AS DECIMAL(19,9))"
''		End If
		
		xSql = ""	
		xSql = xSql & " INSERT INTO G_生産入庫F "
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 部門CD"
		xSql = xSql & "     , 生産日"
		xSql = xSql & "     , 生産区分"
		xSql = xSql & "     , 企業食材CD"
		xSql = xSql & "     , 入庫数量"
		xSql = xSql & "     , 入庫金額"
		xSql = xSql & "     , 入庫単価"
		xSql = xSql & "     , 入庫本部単価"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & "     ) "

		'＜SELECT＞
		xSql = xSql & " SELECT "
		xSql = xSql & " 	  ? "				'-- 企業CD
		xSql = xSql & " 	, ? "				'-- 店舗CD
		xSql = xSql & " 	, ? "				'-- 部門CD
		xSql = xSql & " 	, ? "				'-- 生産日
		xSql = xSql & " 	, 1 "				'-- 生産区分
		xSql = xSql & " 	, ? "				'-- 企業食材CD
		xSql = xSql & " 	, ? "				'-- 入庫数量
		xSql = xSql & " 	, ROUND(? * "		'-- 入庫金額（≪手動生産入庫食材≫生産数_在庫単位 * 取得単価）
		'-- 取得単価
		'-- （G_在庫Fが存在する、かつ、食材または在庫管理対象半製品の場合⇒在庫から取得
		'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
		xSql = xSql & " 	  CASE WHEN (MAX(WK.店舗単価) Is Not Null) AND ((MAX(SYOKUZAI.半製品区分) = 0) OR (" & xJyoken & ")) THEN "
		xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
		xSql = xSql & " 		ELSE"
		xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
		xSql = xSql & " 		END , 0)"
		'-- 入庫単価
		'-- （G_在庫Fが存在する、かつ、食材または在庫管理対象半製品の場合⇒在庫から取得
		'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
		xSql = xSql & " 	, CASE WHEN (MAX(WK.店舗単価) Is Not Null) AND ((MAX(SYOKUZAI.半製品区分) = 0) OR (" & xJyoken & ")) THEN "
		xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
		xSql = xSql & " 		ELSE"
		xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
		xSql = xSql & " 		END"
		'-- 本部入庫単価
		'-- （G_在庫Fが存在する場合⇒在庫から取得
		'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
		xSql = xSql & " 	, CASE WHEN MAX(WK.本部単価) Is Not Null THEN"
		xSql = xSql & " 			ROUND(SUM(CAST(WK.本部単価 AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
		xSql = xSql & " 		ELSE"
		xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_HONBU_TANKA)	& " AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
		xSql = xSql & " 		END"
		xSql = xSql & "     , ? "				'-- ﾕｰｻﾞID
		xSql = xSql & "     , ? "				'-- 更新日付
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'-- 企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(xintTenpo, 4, 0)				'-- 店舗CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)				'-- 部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrProductionDate, 10)		'-- 生産日…Varchar(10)
		Call xParameterList.AddVarchar(vSyokuzaiCd, 13)				'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)
		Call xParameterList.AddMoney(vSeisansuZaiko)				'-- ≪手動生産入庫食材≫生産数_在庫単位…Money
		Call xParameterList.AddMoney(vSeisansuZaiko)				'-- ≪手動生産入庫食材≫生産数_在庫単位…Money
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'-- ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(apstrSysDate, 19)			'-- 更新日付…Varchar(19)

		'＜FROM＞
		xSql = xSql & afGetRecipTenkaiHanseihin_SubQuery(0, 0, vTargetNm, vSyokuzaiCd, vSyokuzaiCd, 0, 0, 0, 0, xParameterList)
		
		'SQL実行		 
		xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afUpdateTran_SeisanNyukoDataToG_SeisanNyukoF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
		If xResultCode <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Exit Function
		End If
			
	End If

	Set xParameterList = Nothing  

	afUpdateTran_SeisanNyukoDataToG_SeisanNyukoF = True

End Function

Function afUpdateTran_SeisanNyukoDataToG_JidoSeisanF_Seisan(ByVal vTenpoKbn, ByVal vTargetNm, _
									ByVal vSyokuzaiCd, ByVal vSeisansuZaiko, ByVal vRecipTourokuRyo)
'************************************************************************
'*	関数名		: Function afUpdateTran_SeisanNyukoDataToG_JidoSeisanF_Seisan
'*  機能概要    : 今回自動生産入庫データをG_自動生産F_生産に登録
'*  引数        : vTenpoKbn			: 選択店舗の店舗区分
'*		        : vTargetNm			: 在庫対象月（当月、翌月）
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vSeisansuZaiko	: ≪手動生産入庫食材≫生産数_在庫単位
'*		        : vRecipTourokuRyo	: ≪手動生産入庫食材≫レシピ登録量(食材使用量)
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRecCnt
	Dim xIdx
	Dim xResultCode
	Dim xGetDataList()
	Dim xGetDataListCnt
	Dim xValue
	Dim xJyoken
	Dim xJyoken2


	afUpdateTran_SeisanNyukoDataToG_JidoSeisanF_Seisan = false
	
	Set xParameterList = New ParameterList
			
	'-- ≪自動生産入庫食材≫の一覧を取得する
	If Not (cfGetTmpRecipe(G_CON_RECIPE_HANS, _
							G_CON_INOUT_NYUK, _
							aplngLogonKigyoCd, _
							xintTenpo, _
							xstrProductionDate, _
							vSyokuzaiCd, _
							xGetDataListCnt, _
							xGetDataList)) Then	Exit Function
	
	If xGetDataListCnt = 0 Then 
	'-- 取得データなし
		afUpdateTran_SeisanNyukoDataToG_JidoSeisanF_Seisan = True
		Exit Function
	End If
	
	'▽▽▽ 取得した≪自動生産入庫食材≫毎にループ ここから ▽▽▽
	For xIdx = 0 To Ubound(xGetDataList, 2)

		'-- 自動出庫数量を算出（≪手動生産入庫食材≫.生産数_在庫単位 × TMP_レシピ展開_半製品.食材利用量）
		xValue = Round(vSeisansuZaiko * CDbl(xGetDataList(G_CON_RECDATA_SYKCNT, xIdx)), 3)

		'-- G_自動生産F_生産の存在チェック
		xRecCnt = 0
		If Not (cfChkJidoSeisanF_Seisan_Param(aplngLogonKigyoCd, _
												xintTenpo, _
												xintBumon, _
												xstrProductionDate, _
												vSyokuzaiCd, _
												G_CON_INOUT_NYUK, _
												xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), _
												xRecCnt, _
												apblnConst_DebugMode)) Then Exit Function

		If xRecCnt > 0 Then
		'-- データあり（更新処理）
			xSql = ""	
			xSql = xSql & " UPDATE [G_自動生産F_生産] SET"
			xSql = xSql & "  [数量] = [数量] + ?"
			xSql = xSql & " ,[金額] = [金額] + ROUND([単価] * ?, 0)"
			xSql = xSql & " ,[ﾕｰｻﾞID] = ?"
			xSql = xSql & " ,[更新日付] = ?"
			Call xParameterList.AddMoney(xValue)					'-- 数量…Money
			Call xParameterList.AddMoney(xValue)					'-- 数量…Money * 単価 + 金額 ⇒ 金額
			Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
			Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

			xSql = xSql & " WHERE [企業CD] = ?"
			xSql = xSql & " AND [店舗CD] = ?"
			xSql = xSql & " AND [部門CD] = ?"
			xSql = xSql & " AND [生産日] = ?"
			xSql = xSql & " AND [半製品企業食材CD] = ?"
			xSql = xSql & " AND [入出庫区分] = 1"
			xSql = xSql & " AND [企業食材CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'-- 企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(xintTenpo, 4, 0)									'-- 店舗CD…Numeric(4, 0)
			Call xParameterList.AddNumeric(xintBumon, 4, 0)									'-- 部門CD…Numeric(4, 0)
			Call xParameterList.AddVarchar(xstrProductionDate, 10)							'-- 出庫日…Varchar(10)
			Call xParameterList.AddVarchar(vSyokuzaiCd, 20)									'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)
			Call xParameterList.AddVarchar(xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), 13)	'-- ≪自動生産入庫食材≫企業食材CD…Varchar(13)
			
		Else
		'-- データなし（登録処理）

			'-- 選択店舗が配送部門かの判定による単価取得条件
			If vTenpoKbn <> 2 Then
				xJyoken = "MAX(MAIN.ロス管理区分) <> 0 OR MAX(MAIN.配送部門設定区分) <> 0"
			Else
				xJyoken = "MAX(MAIN.ロス管理区分) <> 0"
			End If

			If (xGetDataList(G_CON_RECDATA_HANKBN, xIdx) = "0") OR (xGetDataList(G_CON_RECDATA_KAISOU, xIdx) = "4") OR (xGetDataList(G_CON_RECDATA_HAISOU, xIdx) = "1") Then
			'-- ≪手動生産出庫食材≫半製品区分="0" or 階層番号="4" or ※配送部門設定="1"(対象店舗CDが配送部門以外の場合のみ有効) の場合
				xJyoken2 = ""
			Else
				xJyoken2 = " * MAIN.食材利用量)/ CAST(" & CDbl(xGetDataList(G_CON_RECDATA_SYKCNT, xIdx)) & " AS DECIMAL(19,9)"
			End If
		
			xSql = ""	
			xSql = xSql & " INSERT INTO G_自動生産F_生産 "
			xSql = xSql & "     ( 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 部門CD"
			xSql = xSql & "     , 生産日"
			xSql = xSql & "     , 半製品企業食材CD"
			xSql = xSql & "     , 入出庫区分"
			xSql = xSql & "     , 企業食材CD"
			xSql = xSql & "     , 数量"
			xSql = xSql & "     , 金額"
			xSql = xSql & "     , 単価"
			xSql = xSql & "     , 本部単価"
			xSql = xSql & "     , ﾕｰｻﾞID"
			xSql = xSql & "     , 更新日付"
			xSql = xSql & "     ) "

			'＜SELECT＞
			xSql = xSql & " SELECT "
			xSql = xSql & " 	  ? "				'-- 企業CD
			xSql = xSql & " 	, ? "				'-- 店舗CD
			xSql = xSql & " 	, ? "				'-- 部門CD
			xSql = xSql & " 	, ? "				'-- 生産日
			xSql = xSql & " 	, ? "				'-- 半製品企業食材CD
			xSql = xSql & " 	, 1 "				'-- 入出庫区分
			xSql = xSql & " 	, ? "				'-- 企業食材CD
			xSql = xSql & " 	, ? "				'-- 数量
			xSql = xSql & " 	, ROUND(? * "		'-- 金額（数量 * 取得単価）
			'-- 取得単価
			xSql = xSql & " 	  CASE WHEN (MAX(WK.店舗単価) Is Not Null) AND ((MAX(SYOKUZAI.半製品区分) = 0) OR (" & xJyoken & ")) THEN "
			xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
			xSql = xSql & " 		ELSE"
			xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
			xSql = xSql & " 		END , 0)"
			'-- 単価
			'-- （G_在庫Fが存在する、かつ、食材または在庫管理対象半製品の場合⇒在庫から取得
			'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
			xSql = xSql & " 	, CASE WHEN (MAX(WK.店舗単価) Is Not Null) AND ((MAX(SYOKUZAI.半製品区分) = 0) OR (" & xJyoken & ")) THEN "
			xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
			xSql = xSql & " 		ELSE"
			xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
			xSql = xSql & " 		END"
			'-- 本部単価
			'-- （G_在庫Fが存在する場合⇒在庫から取得
			'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
			xSql = xSql & " 	, CASE WHEN MAX(WK.本部単価) Is Null THEN"
			xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_HONBU_TANKA) & " AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
			xSql = xSql & " 		ELSE"
			xSql = xSql & " 			ROUND(SUM(CAST(WK.本部単価 AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
			xSql = xSql & " 		END"
			xSql = xSql & "     , ? "				'-- ﾕｰｻﾞID
			xSql = xSql & "     , ? "				'-- 更新日付
				
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'-- 企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(xintTenpo, 4, 0)									'-- 店舗CD…Numeric(4, 0)
			Call xParameterList.AddNumeric(xintBumon, 4, 0)									'-- 部門CD…Numeric(4, 0)
			Call xParameterList.AddVarchar(xstrProductionDate, 10)							'-- 生産日…Varchar(10)
			Call xParameterList.AddVarchar(vSyokuzaiCd, 13)									'-- ≪手動生産入庫食材≫企業食材CD…Varchar(13)
			Call xParameterList.AddVarchar(xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), 13)	'-- ≪自動生産入庫食材≫企業食材CD…Varchar(13)
			Call xParameterList.AddMoney(xValue)											'-- 数量…Money
			Call xParameterList.AddMoney(xValue)											'-- 数量…Money	* 単価 ⇒ 金額
			Call xParameterList.AddVarchar(apstrLogonUserId, 8)								'-- ﾕｰｻﾞID…Varchar(8)
			Call xParameterList.AddVarchar(apstrSysDate, 19)								'-- 更新日付…Varchar(19)

			'＜FROM＞
			xSql = xSql & afGetRecipTenkaiHanseihin_SubQuery(3, 3, vTargetNm, _
																vSyokuzaiCd, _
																xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), _
																xGetDataList(G_CON_RECDATA_KAISOU, xIdx), _
																xGetDataList(G_CON_RECDATA_JOUI_1, xIdx), _
																xGetDataList(G_CON_RECDATA_JOUI_2, xIdx), _
																xGetDataList(G_CON_RECDATA_JOUI_3, xIdx), _
																xParameterList)
		End If

		'SQL実行	
		xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afUpdateTran_SeisanNyukoDataToG_JidoSeisanF_Seisan(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
		If xResultCode <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Exit Function
		End If	 

		xParameterList.Clear()
	Next
	'△△△ 取得した≪自動生産入庫食材≫毎にループ ここまで △△△


	Set xParameterList = Nothing  

	afUpdateTran_SeisanNyukoDataToG_JidoSeisanF_Seisan = True

End Function

Function afUpdateTran_SeisanSyukkoDataToTran(ByVal vAutoFlg, ByVal vInOutKbn, ByVal vTenpoKbn, ByVal vTargetNm, _
													ByVal vSyokuzaiCd, ByVal vSeisansuZaiko, ByVal vRecipTourokuRyo)
'************************************************************************
'*	関数名		: Function afUpdateTran_SeisanSyukkoDataToTran
'*  機能概要    : 今回生産出庫データを{G_出庫F/G_自動生産F_生産}に登録
'*  引数        : vAutoFlg			: 自動ﾌﾗｸﾞ(0:手動生産出庫、1:自動生産出庫)
'*		        : vInOutKbn			: 対象フラグ（レシピ展開データ取得用）
'*		        : vTenpoKbn			: 選択店舗の店舗区分
'*		        : vTargetNm			: 在庫対象月（当月、翌月）
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vSeisansuZaiko	: ≪手動生産入庫食材≫生産数_在庫単位
'*		        : vRecipTourokuRyo	: ≪手動生産入庫食材≫レシピ登録量(食材使用量)
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRecCnt
	Dim xIdx
	Dim xResultCode
	Dim xGetData
	Dim xGetDataList()
	Dim xGetDataListCnt
	Dim xValue

	Dim xColSuryo
	Dim xColKingaku
	Dim xColTanka
	Dim xDigit			'-- 桁数
	Dim xJyoken
	Dim xJyoken2
	Dim xWhereFlg
	
	Dim xGetTargetFlg	'-- データ取得対象表フラグ（0:レシピ展開半製品、1:在庫F、左記以外:レシピ展開半製品(＋取得条件あり)）


	afUpdateTran_SeisanSyukkoDataToTran = false
	
	Set xParameterList = New ParameterList
	
	'-- テーブル名、項目名の制御
	If vAutoFlg = 0 Then
	'＜手動生産出庫＞
		xColSuryo	= "[出庫数量]"
		xColKingaku = "[出庫金額]"
		xColTanka   = "[出庫単価]"
		xDigit		= "20"
		xWhereFlg   = 1
	Else
	'＜自動生産出庫＞
		xColSuryo	= "[数量]"
		xColKingaku = "[金額]"
		xColTanka   = "[単価]"
		xDigit		= "13"
		xWhereFlg   = 2
	End If
	

	'-- ≪{手動/自動}生産出庫食材≫の一覧を取得する
	If Not (cfGetTmpRecipe(G_CON_RECIPE_HANS, _
						vInOutKbn, _
						aplngLogonKigyoCd, _
						xintTenpo, _
						xstrProductionDate, _
						vSyokuzaiCd, _
						xGetDataListCnt, _
						xGetDataList)) Then Exit Function

		
	If xGetDataListCnt = 0 Then 
	'-- 取得データなし
		afUpdateTran_SeisanSyukkoDataToTran = True
		Exit Function
	End If
	
	'▽▽▽ 取得した≪{手動/自動}生産出庫食材≫毎にループ ここから ▽▽▽
	For xIdx = 0 To Ubound(xGetDataList, 2)

		'-- {手動/自動}出庫数量を算出（≪{手動/自動}生産入庫食材≫.生産数_在庫単位 × TMP_レシピ展開_半製品.食材利用量）
		xValue = Round(vSeisansuZaiko * CDbl(xGetDataList(G_CON_RECDATA_SYKCNT, xIdx)), 3)

		xRecCnt = 0
		If vAutoFlg = 0 Then
		'＜手動生産出庫＞

			'-- G_出庫Fの存在チェック
			If Not (cfChkSyukkooF_Param(aplngLogonKigyoCd, _
									xintTenpo, _
									xintBumon, _
									xstrProductionDate, _
									P_CON_COL_SEISAN_OUT, _
									vSyokuzaiCd, _
									xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), _
									xRecCnt, _
									apblnConst_DebugMode)) Then Exit Function
		Else
		'＜自動生産出庫＞

			'-- G_自動生産F_生産の存在チェック
			xRecCnt = 0
			If Not (cfChkJidoSeisanF_Seisan_Param(aplngLogonKigyoCd, _
													xintTenpo, _
													xintBumon, _
													xstrProductionDate, _
													vSyokuzaiCd, _
													P_CON_COL_SEISAN_OUT, _
													xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), _
													xRecCnt, _
													apblnConst_DebugMode)) Then Exit Function
		End If
			
		If xRecCnt > 0 Then
		'-- データあり（更新処理）
			xSql = ""	
			If vAutoFlg = 0 Then
				xSql = xSql & " UPDATE [G_出庫F] SET"
			Else
				xSql = xSql & " UPDATE [G_自動生産F_生産] SET"
			End If
			xSql = xSql & " " & xColSuryo & " = " & xColSuryo & " + ?"						        '-- (出庫)数量 = (出庫)数量 + ?"
			xSql = xSql & " ," & xColKingaku & " = " & xColKingaku & " + ROUND(" & xColTanka & " * ?, 0)"	'-- (出庫)金額 = (出庫)金額 + (出庫)単価 * ?"
			xSql = xSql & " ,[ﾕｰｻﾞID] = ?"
			xSql = xSql & " ,[更新日付] = ?"
			Call xParameterList.AddMoney(xValue)					'-- 出庫数量…Money
			Call xParameterList.AddMoney(xValue)					'-- 出庫数量…Money * 出庫単価 + 出庫数量 ⇒ 出庫金額
			Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'-- ﾕｰｻﾞID…Varchar(8)
			Call xParameterList.AddVarchar(apstrSysDate, 19)		'-- 更新日付…Varchar(19)

			xSql = xSql & " WHERE [企業CD] = ?"
			xSql = xSql & " AND [店舗CD] = ?"
			xSql = xSql & " AND [部門CD] = ?"
			If vAutoFlg = 0 Then
			'＜手動生産出庫＞
				xSql = xSql & " AND [出庫日] = ?"
				xSql = xSql & " AND [出庫区分] = 2"
				xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
			Else
			'＜自動生産出庫＞
				xSql = xSql & " AND [生産日] = ?"
				xSql = xSql & " AND [入出庫区分] = 2"
				xSql = xSql & " AND [半製品企業食材CD] = ?"
			End If
			xSql = xSql & " AND [企業食材CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'-- 企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(xintTenpo, 4, 0)									'-- 店舗CD…Numeric(4, 0)
			Call xParameterList.AddNumeric(xintBumon, 4, 0)									'-- 部門CD…Numeric(4, 0)
			Call xParameterList.AddVarchar(xstrProductionDate, 10)							'-- {出庫日/生産日}…Varchar(10)
			Call xParameterList.AddVarchar(vSyokuzaiCd, 20)									'-- ≪{手動/自動}生産入庫食材≫{ﾒﾆｭｰCD/半製品企業食材CD}…Varchar(20)
			Call xParameterList.AddVarchar(xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), 13)	'-- ≪{手動/自動}生産出庫食材≫企業食材CD…Varchar(13)
			
		Else
		'-- データなし（登録処理）
			
			'＜データ取得対象表の判定＞
''			If (xGetDataList(G_CON_RECDATA_HANKBN, xIdx) = "0") OR (xGetDataList(G_CON_RECDATA_KAISOU, xIdx) = "4") OR (vTenpoKbn <> 2) Then
			If (xGetDataList(G_CON_RECDATA_HANKBN, xIdx) = "0") OR (xGetDataList(G_CON_RECDATA_KAISOU, xIdx) = "4") OR (xGetDataList(G_CON_RECDATA_HAISOU, xIdx) = "1") Then
				'-- ≪手動生産出庫食材≫半製品区分="0" or 階層番号="4" or ※配送部門設定="1"(対象店舗CDが配送部門以外の場合のみ有効) の場合
				xGetTargetFlg = 0
			Else
				'-- G_在庫Fの有無による取得表の制御
				xRecCnt = 0
				If Not (cfChkZaikoF_Param(aplngLogonKigyoCd, _
										xintTenpo, _
										xintBumon, _
										xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), _
										xRecCnt, _
										apblnConst_DebugMode)) Then Exit Function

				If xGetDataList(G_CON_RECDATA_LOSKBN, xIdx) = "1" And xRecCnt > 0 Then
					'-- ≪手動生産出庫食材≫ロス管理区分 = "1" かつ G_在庫Fが存在する場合
					xGetTargetFlg = 1
				Else
					'-- 上記以外
					xGetTargetFlg = 2
				End If
			End If

			'-- 選択店舗が配送部門かの判定による単価取得条件
			If vTenpoKbn <> 2 Then
				xJyoken = "MAX(MAIN.ロス管理区分) <> 0 OR MAX(MAIN.配送部門設定区分) <> 0"
			Else
				xJyoken = "MAX(MAIN.ロス管理区分) <> 0"
			End If
			
			'-- ≪手動生産出庫食材≫半製品区分="0" or 階層番号="4" or ※配送部門設定="1"(対象店舗CDが配送部門以外の場合のみ有効) 
			'--     の場合でなければレシピ食材の食材使用量を積算し、対象食材の食材使用量で除算
			xJyoken2 = ""
			If xGetTargetFlg > 0 Then
				xJyoken2 = " * MAIN.食材利用量)/ CAST(" & CDbl(xGetDataList(G_CON_RECDATA_SYKCNT, xIdx)) & " AS DECIMAL(19,9)"
			End If
				
			xSql = ""	
			If vAutoFlg = 0 Then
				xSql = xSql & " INSERT INTO [G_出庫F]"
			Else
				xSql = xSql & " INSERT INTO [G_自動生産F_生産]"
			End If
			xSql = xSql & "     ( 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 部門CD"
			If vAutoFlg = 0 Then
			'＜手動生産出庫＞
				xSql = xSql & "     , 出庫日"
				xSql = xSql & "     , 出庫区分"
				xSql = xSql & "     , ﾒﾆｭｰCD"
				xSql = xSql & "     , 出庫単価"
			Else
			'＜自動生産出庫＞
				xSql = xSql & "     , 生産日"
				xSql = xSql & "     , 入出庫区分"
				xSql = xSql & "     , 半製品企業食材CD"
				xSql = xSql & "     , 単価"
				xSql = xSql & "     , 本部単価"
			End If
			xSql = xSql & "     , 企業食材CD"
			xSql = xSql & "     , " & xColSuryo
			xSql = xSql & "     , " & xColKingaku
			xSql = xSql & "     , ﾕｰｻﾞID"
			xSql = xSql & "     , 更新日付"
			xSql = xSql & "     ) "

			'＜SELECT＞
			xSql = xSql & " SELECT "
			xSql = xSql & " 	  ? "				'-- 企業CD
			xSql = xSql & " 	, ? "				'-- 店舗CD
			xSql = xSql & " 	, ? "				'-- 部門CD
			xSql = xSql & " 	, ? "				'-- {出庫日/生産日}
			xSql = xSql & " 	, 2 "				'-- {出庫区分/入出庫区分}
			xSql = xSql & " 	, ? "				'-- {ﾒﾆｭｰCD/半製品企業食材CD}
			If vAutoFlg = 0 Then
			'＜手動生産出庫＞
				'-- 出庫単価
				If xGetTargetFlg = 1 Then
					'-- G_在庫Fから取得
					xSql = xSql & "		, G_在庫F.店舗単価 "
				Else
					'-- （G_在庫Fが存在する、かつ、食材または在庫管理対象半製品の場合⇒在庫から取得
					'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
					xSql = xSql & " 	, CASE WHEN (MAX(WK.店舗単価) Is Not Null) AND ((MAX(SYOKUZAI.半製品区分) = 0) OR (" & xJyoken & ")) THEN "
''					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 1, P_CON_TENPO_TANKA) & " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(" & vRecipTourokuRyo & " AS DECIMAL(19,9)), 3)"
''					xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
					xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
					xSql = xSql & " 		ELSE"
''					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
					xSql = xSql & " 		END"
				End If
			Else
			'＜自動生産出庫＞
				'-- 単価
				If xGetTargetFlg = 1 Then
					'-- G_在庫Fから取得
					xSql = xSql & "		, G_在庫F.店舗単価 "
					xSql = xSql & "		, G_在庫F.本部単価 "
				Else
					'-- 単価
					'-- （G_在庫Fが存在する、かつ、食材または在庫管理対象半製品の場合⇒在庫から取得
					'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
					xSql = xSql & " 	, CASE WHEN (MAX(WK.店舗単価) Is Not Null) AND ((MAX(SYOKUZAI.半製品区分) = 0) OR (" & xJyoken & ")) THEN "
''					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 1, P_CON_TENPO_TANKA) & " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(" & vRecipTourokuRyo & " AS DECIMAL(19,9)), 3)"
''					xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
					xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
					xSql = xSql & " 		ELSE"
''					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
					xSql = xSql & " 		END"
					'-- 本部単価
					'-- （G_在庫Fが存在する場合⇒在庫から取得
					'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
''					xSql = xSql & " 	, CASE WHEN MAX(WK.店舗単価) Is Null THEN ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_HONBU_TANKA) & " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(" & vRecipTourokuRyo & " AS DECIMAL(19,9)), 3)"
					xSql = xSql & " 	, CASE WHEN MAX(WK.本部単価) Is Null THEN "
''					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_HONBU_TANKA)	& " AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
					xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_HONBU_TANKA)	& " AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
					xSql = xSql & " 		ELSE"
''					xSql = xSql & " 			ROUND(SUM(CAST(WK.本部単価 AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
					xSql = xSql & " 			ROUND(SUM(CAST(WK.本部単価 AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
					xSql = xSql & " 		END"
				End If
			End If
			xSql = xSql & " 	, ? "			'-- 企業食材CD
			xSql = xSql & " 	, ? "			'-- (出庫)数量
			xSql = xSql & " 	, ROUND(? * "	'-- (出庫)金額（(出庫)数量*(出庫)単価）
			'-- 取得単価
			If xGetTargetFlg = 1 Then
				'-- G_在庫Fから取得
				xSql = xSql & "		  G_在庫F.店舗単価, 0) "
			Else
				'-- （G_在庫Fが存在する、かつ、食材または在庫管理対象半製品の場合⇒在庫から取得
				'--	  上記でない場合⇒マスタから(cfGetSqlJidousesanMasterTanka)）
				xSql = xSql & " 	  CASE WHEN (MAX(WK.店舗単価) Is Not Null) AND ((MAX(SYOKUZAI.半製品区分) = 0) OR (" & xJyoken & ")) THEN "
''				xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
				xSql = xSql & " 			ROUND(SUM(CAST(WK.店舗単価 AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
				xSql = xSql & " 		ELSE"
''				xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9)) * MAIN.食材利用量)" & xJyoken2 & ", 3)"
				xSql = xSql & " 			ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(xstrProductionDate, 0, P_CON_TENPO_TANKA)	& " AS DECIMAL(19,9))" & xJyoken2 & "), 3)"
				xSql = xSql & " 		END , 0)"
			End If
			xSql = xSql & "     , ? "				'-- ﾕｰｻﾞID
			xSql = xSql & "     , ? "				'-- 更新日付
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'-- 企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(xintTenpo, 4, 0)									'-- 店舗CD…Numeric(4, 0)
			Call xParameterList.AddNumeric(xintBumon, 4, 0)									'-- 部門CD…Numeric(4, 0)
			Call xParameterList.AddVarchar(xstrProductionDate, 10)							'-- 生産日…Varchar(10)
			Call xParameterList.AddVarchar(vSyokuzaiCd, 20)									'-- {ﾒﾆｭｰCD/半製品企業食材CD}…Varchar(20)
			Call xParameterList.AddVarchar(xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), 13)	'-- ≪{手動/自動}生産出庫食材≫企業食材CD…Varchar(13)
			Call xParameterList.AddMoney(xValue)											'-- (出庫)数量…Money
			Call xParameterList.AddMoney(xValue)											'-- (出庫)数量…Money	* (出庫)単価 ⇒ (出庫)金額
			Call xParameterList.AddVarchar(apstrLogonUserId, 8)								'-- ﾕｰｻﾞID…Varchar(8)
			Call xParameterList.AddVarchar(apstrSysDate, 19)								'-- 更新日付…Varchar(19)
				
			If xGetTargetFlg = 0 Then
			'-- ≪手動生産出庫食材≫半製品区分="0" or 階層番号="4" or ※配送部門設定="1"(対象店舗CDが配送部門以外の場合のみ有効) の場合

				'＜FROM＞
				xSql = xSql & afGetRecipTenkaiHanseihin_SubQuery(1, xWhereFlg, vTargetNm, _
																	vSyokuzaiCd, _
																	xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), _
																	xGetDataList(G_CON_RECDATA_KAISOU, xIdx), _
																	xGetDataList(G_CON_RECDATA_JOUI_1, xIdx), _
																	xGetDataList(G_CON_RECDATA_JOUI_2, xIdx), _
																    xGetDataList(G_CON_RECDATA_JOUI_3, xIdx), _
																	xParameterList)
			Else
				If xGetTargetFlg = 1 Then
					'-- ≪手動生産出庫食材≫ロス管理区分 = "1" かつ G_在庫Fが存在する場合

					'＜FROM＞
					xSql = xSql & " FROM ("
					xSql = xSql & "		SELECT "
					xSql = xSql & "			  企業CD, 店舗CD, 部門CD, 企業食材CD "
''					xSql = xSql & "			, CASE WHEN ISNULL(" & vTargetNm & "末最終仕入日, '') <> '' THEN " & vTargetNm & "末最終仕入単価 ELSE 0 END 店舗単価 "
''					xSql = xSql & "			, CASE WHEN ISNULL(" & vTargetNm & "末最終仕入日, '') <> '' THEN " & vTargetNm & "末本部最終仕入単価 ELSE 0 END 本部単価 "
					xSql = xSql & "			, " & vTargetNm & "末最終仕入単価  店舗単価 "
					xSql = xSql & "			, " & vTargetNm & "末本部最終仕入単価 本部単価 "
					xSql = xSql & "		FROM G_在庫F WITH (NOLOCK) "
					xSql = xSql & "		WHERE G_在庫F.企業CD = ?"
					xSql = xSql & "		AND	G_在庫F.店舗CD = ?"
					xSql = xSql & "		AND	G_在庫F.部門CD = ?"
					xSql = xSql & "		AND	G_在庫F.企業食材CD = ?"
					Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'-- 企業CD…Numeric(8, 0)
					Call xParameterList.AddNumeric(xintTenpo, 4, 0)									'-- 店舗CD…Numeric(4, 0)
					Call xParameterList.AddNumeric(xintBumon, 4, 0)									'-- 部門CD…Numeric(4, 0)
					Call xParameterList.AddVarchar(xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), 13)	'-- ≪{手動/自動}生産出庫食材≫企業食材CD…Varchar(13)
					xSql = xSql & "		) G_在庫F "

				Else
					'-- 上記以外

					'＜FROM＞
					xSql = xSql & afGetRecipTenkaiHanseihin_SubQuery(2, xWhereFlg, vTargetNm, _
																		vSyokuzaiCd, _
																		xGetDataList(G_CON_RECDATA_SYKZCD, xIdx), _
																		xGetDataList(G_CON_RECDATA_KAISOU, xIdx), _
																		xGetDataList(G_CON_RECDATA_JOUI_1, xIdx), _
																		xGetDataList(G_CON_RECDATA_JOUI_2, xIdx), _
																        xGetDataList(G_CON_RECDATA_JOUI_3, xIdx), _
																		xParameterList)
				End If
			End If
		End If

		'SQL実行
		xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afUpdateTran_SeisanSyukkoDataToTran(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
		If xResultCode <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Exit Function
		End If

		xParameterList.Clear()
		
	Next
	'△△△ 取得した≪{手動/自動}生産出庫食材≫毎にループ ここまで △△△

	Set xParameterList = Nothing  

	afUpdateTran_SeisanSyukkoDataToTran = True

End Function

Function afUpdateTran_AutoSeisanDataToTran(ByVal vDataFlg, ByVal vSyokuzaiCd, ByVal vSeisansuZaiko)
'************************************************************************
'*	関数名		: Function afUpdateTran_AutoSeisanDataToTran
'*  機能概要    : G_自動生産F_生産に登録された自動生産{入庫/出庫}データを元に{G_生産入庫F/G_出庫F}を登録
'*  引数        : vDataFlg			: 生産データのフラグ(0:入庫、1:出庫)
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vSeisansuZaiko	: ≪手動生産入庫食材≫生産数_在庫単位
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
Dim xRecCnt


	afUpdateTran_AutoSeisanDataToTran = false
	
	xRecCnt = 0

	If vDataFlg = P_CON_COL_SEISAN_IN Then
	'＜入庫＞
		'◆更新◆
		If Not(afUpdateSeisanNyukoF("+", vSyokuzaiCd, P_CON_COL_SEISAN_IN, xRecCnt)) Then Exit Function

		If xRecCnt = 0 Then
		'◆登録◆
			If Not(afInsertSeisanNyukoF_Pram("+", vSyokuzaiCd, P_CON_COL_SEISAN_IN)) Then Exit Function
		End If

	Else
	'＜出庫＞
		'◆更新◆
		If Not(afUpdateSyukkoF("+", vSyokuzaiCd, P_CON_COL_SEISAN_OUT, xRecCnt)) Then Exit Function

''		If xRecCnt = 0 Then
		'◆登録◆
			If Not(afInsertSyukkoF_Pram("+", vSyokuzaiCd, P_CON_COL_SEISAN_OUT)) Then Exit Function
''		End If

	End If

	afUpdateTran_AutoSeisanDataToTran = True

End Function

Function afUpdateTran_SeisanInOutDataToZaikoF_Pram(ByVal rTarget, ByVal vSyokuzaiCd, ByVal vTanaDay)
'************************************************************************
'*	関数名		: Function afUpdateTran_SeisanInOutDataToZaikoF_Pram
'*  機能概要    : 今回の手動生産に伴う全入庫・出庫データをG_在庫Fに登録する
'*  引数        : rTarget			: 在庫更新対象判定結果（当月 or 翌月）
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vTanaDay			: 対象食材の最終棚卸日
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRecCnt
	Dim xResultCode
	Dim xIdx
	Dim xGetInOutData()
	Dim xGetInOutDataCnt
	Dim xstrGatsudo

	afUpdateTran_SeisanInOutDataToZaikoF_Pram = false
	
	Set xParameterList = New ParameterList
	
	'-- ≪入出庫データ≫の一覧を取得
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "		  生産入庫出庫.企業食材CD "
	xSql = xSql & " 	, SUM(ISNULL(手動生産_入庫数量, 0)) + SUM(ISNULL(自動生産_入庫数量, 0)) [入庫数量] "
	xSql = xSql & " 	, SUM(ISNULL(手動生産_入庫金額, 0)) + SUM(ISNULL(自動生産_入庫金額, 0)) [入庫金額] "
	xSql = xSql & " 	, SUM(ISNULL(手動生産_出庫数量, 0)) + SUM(ISNULL(自動生産_出庫数量, 0)) [出庫数量] "
	xSql = xSql & " 	, SUM(ISNULL(手動生産_出庫金額, 0)) + SUM(ISNULL(自動生産_出庫金額, 0)) [出庫金額] "
	xSql = xSql & " 	, CASE WHEN MAX(ISNULL(手動生産_入庫単価, 0)) > 0 THEN MAX(ISNULL(手動生産_入庫単価, 0)) "
	xSql = xSql & " 		ELSE CASE WHEN MAX(ISNULL(手動生産_出庫単価, 0)) > 0 THEN MAX(ISNULL(手動生産_出庫単価, 0)) "
	xSql = xSql & " 			ELSE CASE WHEN MAX(ISNULL(自動生産_入庫単価, 0)) > 0 THEN MAX(ISNULL(自動生産_入庫単価, 0)) "
	xSql = xSql & " 				ELSE MAX(ISNULL(自動生産_出庫単価, 0)) END END END [単価]"
	xSql = xSql & " 	, CASE WHEN MAX(ISNULL(手動生産_入庫本部単価, 0)) > 0 THEN MAX(ISNULL(手動生産_入庫本部単価, 0)) "
	xSql = xSql & " 		ELSE CASE WHEN MAX(ISNULL(自動生産_入庫本部単価, 0)) > 0 THEN MAX(ISNULL(自動生産_入庫本部単価, 0)) "
	xSql = xSql & " 		    ELSE CASE WHEN MAX(ISNULL(自動生産_出庫本部単価, 0)) > 0 THEN MAX(ISNULL(自動生産_出庫本部単価, 0)) "
	xSql = xSql & " 			    ELSE MAX(ISNULL(CASE WHEN 半製品区分=0 THEN (CASE WHEN 新単価開始日>'" & xstrProductionDate & "' THEN MST_TANKA.本部旧売価 ELSE MST_TANKA.本部新売価 END) "
	xSql = xSql & " 			            ELSE (CASE WHEN 新半製品開始日>'" & xstrProductionDate & "' THEN MST_TANKA.半製品原価 ELSE MST_TANKA.新半製品原価 END) END, 0)) END END END [本部単価]"
	xSql = xSql & " FROM ("
	xSql = xSql & " 	" & afGetSeisanInOutData(vSyokuzaiCd, xParameterList)
	xSql = xSql & " 	) 生産入庫出庫"
	'＜join 店舗使用食材一覧(食材のみ)＋M_企業食材＞
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "		" & afGetSyokuzaiSqlSubQuery(aplngLogonKigyoCd, xintTenpo, xstrProductionDate) & "	MST_TANKA"
	xSql = xSql & "  ON  生産入庫出庫.企業CD     = MST_TANKA.企業CD "  
	xSql = xSql & "  AND 生産入庫出庫.店舗CD     = MST_TANKA.店舗CD "  
	xSql = xSql & "  AND 生産入庫出庫.企業食材CD = MST_TANKA.企業食材CD "  

	xSql = xSql & " GROUP BY"
	xSql = xSql & " 	生産入庫出庫.企業CD, 生産入庫出庫.店舗CD, 生産入庫出庫.部門CD, 生産入庫出庫.企業食材CD "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xGetInOutDataCnt, xGetInOutData, "afUpdateTran_SeisanInOutDataToZaikoF_Pram(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afUpdateTran_SeisanInOutDataToZaikoF_Pram(meisai_ajax_update.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing 
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing 
		Exit Function
    End Select

	Set xParameterList = Nothing  

	
	'＜[年月]判定＞
	If apstrNextZaikoShimeDay = "0000/00/00" Then
	'-- M_在庫ｺﾝﾄﾛｰﾙ：締年月が存在しない場合
	
		'-- システム日付より算出した年月度 － １ヶ月度
		Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, xstrGatsudo)
		xstrGatsudo = Left(Format(DateAdd("m", -1, xstrGatsudo & "/01"), "yyyy/mm/dd"), 7)
		
	Else
		xstrGatsudo = apstrZaikoShimeYM
		
	End If

	'▽▽▽ 取得した≪入出庫データ≫毎にループ ここから ▽▽▽
	For xIdx = 0 To Ubound(xGetInOutData, 2)

		'-- G_在庫Fの存在チェック
		xRecCnt = 0
		If Not (cfChkZaikoF_Param(aplngLogonKigyoCd, _
								xintTenpo, _
								xintBumon, _
								xGetInOutData(P_CON_COL_INOUT_SYOKUZAI_CD, xIdx), _
								xRecCnt, _
								apblnConst_DebugMode)) Then Exit Function

		If xRecCnt > 0 Then
		'◆更新◆
''			If Not(afUpdateZaikoF(P_CON_SYORITYPE_TOUROKU, rTarget, xGetInOutData(P_CON_COL_INOUT_SYOKUZAI_CD, xIdx), vTanaDay)) Then Exit Function
			If Not(afUpdateZaikoF(rTarget, _
									vTanaDay, _
									xGetInOutData(P_CON_COL_INOUT_SYOKUZAI_CD, xIdx), _
									xGetInOutData(P_CON_COL_INOUT_NYUKO_SU, xIdx), _
									CDbl(xGetInOutData(P_CON_COL_INOUT_NYUKO_KIN, xIdx)), _
									xGetInOutData(P_CON_COL_INOUT_SYUKKO_SU, xIdx), _
									CDbl(xGetInOutData(P_CON_COL_INOUT_SYUKKO_KIN, xIdx)), _
									xGetInOutData(P_CON_COL_INOUT_TANKA, xIdx), _
									xGetInOutData(P_CON_COL_INOUT_HONB_TANKA, xIdx))) Then Exit Function
		Else
		'◆登録◆
			If Not(afInsertZaikoF_Pram(xstrGatsudo, _
										rTarget, _
										xGetInOutData(P_CON_COL_INOUT_SYOKUZAI_CD, xIdx), _
										xGetInOutData(P_CON_COL_INOUT_NYUKO_SU, xIdx), _
										CDbl(xGetInOutData(P_CON_COL_INOUT_NYUKO_KIN, xIdx)), _
										xGetInOutData(P_CON_COL_INOUT_SYUKKO_SU, xIdx), _
										CDbl(xGetInOutData(P_CON_COL_INOUT_SYUKKO_KIN, xIdx)), _
										xGetInOutData(P_CON_COL_INOUT_TANKA, xIdx), _
										xGetInOutData(P_CON_COL_INOUT_HONB_TANKA, xIdx))) Then Exit Function

		End If

	Next
	'△△△ 取得した≪入出庫データ≫毎にループ ここまで △△△

	afUpdateTran_SeisanInOutDataToZaikoF_Pram = True
	
End Function

Function afGetRecipTenkaiHanseihin_SubQuery(ByVal vWhereFlg, _
											ByVal vType, _
											ByVal vTargetNm, _
											ByVal vSyokuzaiCd, _
											ByVal vGetSyokuzaiCd, _
											ByVal vLevelNo, _
											ByVal vTop1HanseihinCd, _
											ByVal vTop2HanseihinCd, _
											ByVal vTop3HanseihinCd, _
											ByRef rParameterList)
'************************************************************************
'*	関数名		: Function afGetRecipTenkaiHanseihin_SubQuery
'*  機能概要    : 生産データ取得表生成SQL
'*  引数        : vWhereFlg			: 取得条件追加フラグ（0:手動入力の食材CD(追加条件なし)、1:食材(半製品区分=0)、2:左記以外）
'*		        : vType			    : 更新タイプ（0:手動入庫、1:手動出庫、2:自動出庫、3:自動入庫）
'*		        : vTargetNm			: 在庫更新対象判定結果（当月 or 翌月）
'*		        : vSyokuzaiCd		: ≪手動生産入庫食材≫企業食材CD
'*		        : vGetSyokuzaiCd	: ≪{手動/自動}生産{入庫/出庫}食材≫企業食材CD
'*		        : vLevelNo			: ≪{手動/自動}生産{入庫/出庫}食材≫階層番号
'*		        : vTop1HanseihinCd	: ≪{手動/自動}生産{入庫/出庫}食材≫上位半製品CD1
'*		        : vTop2HanseihinCd	: ≪{手動/自動}生産{入庫/出庫}食材≫上位半製品CD2
'*		        : vTop3HanseihinCd	: ≪{手動/自動}生産{入庫/出庫}食材≫上位半製品CD3
'*		        : rParameterList	: パラメータリスト(OUT)
'*  戻り値      : SQL文字列
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xWhere

    xWhere = ""
    Select Case vType
    Case 1 
    '-- 手動出庫（G_出庫F）
        xWhere = " AND MAIN.出庫対象ﾌﾗｸﾞ = 1"
    Case 2
    '-- 自動出庫（G_自動生産F_生産）
        xWhere = " AND MAIN.自動生産出庫対象ﾌﾗｸﾞ = 1"
    Case 3
    '-- 自動入庫（G_自動生産F_生産）
        xWhere = " AND MAIN.自動生産入庫対象ﾌﾗｸﾞ = 1"
    End Select


	xSql = ""
	
	'＜FROM＞
	xSql = xSql & " FROM [TMP_レシピ展開_半製品] MAIN"
	'＜join G_在庫F＞
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "		SELECT "
''	xSql = xSql & "			  CASE WHEN ISNULL(" & vTargetNm & "末最終仕入日, '') <> '' THEN " & vTargetNm & "末最終仕入単価 ELSE 0 END 店舗単価 "
''	xSql = xSql & "			, CASE WHEN ISNULL(" & vTargetNm & "末最終仕入日, '') <> '' THEN " & vTargetNm & "末本部最終仕入単価 ELSE 0 END 本部単価 "
	xSql = xSql & "			  " & vTargetNm & "末最終仕入単価 店舗単価 "
	xSql = xSql & "			, " & vTargetNm & "末本部最終仕入単価 本部単価 "
	xSql = xSql & "			, 企業CD, 店舗CD, 企業食材CD "
	xSql = xSql & "		FROM G_在庫F WITH (NOLOCK) "
	xSql = xSql & "		WHERE 企業CD = ?"
	xSql = xSql & "		AND 店舗CD = ?"
	xSql = xSql & "		AND	部門CD = ?"
	xSql = xSql & "		AND	企業食材CD = ?"
	Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'-- 企業CD…Numeric(8, 0)
	Call rParameterList.AddNumeric(xintTenpo, 4, 0)				'-- 店舗CD…Numeric(4, 0)
	Call rParameterList.AddNumeric(xintBumon, 4, 0)				'-- 部門CD…Numeric(4, 0)
	Call rParameterList.AddVarchar(vGetSyokuzaiCd, 13)			'-- 企業食材CD…Varchar(13)
	xSql = xSql & "		) WK"
	xSql = xSql & " ON	MAIN.企業CD = WK.企業CD "
	xSql = xSql & " AND	MAIN.店舗CD = WK.店舗CD "
	xSql = xSql & " AND	MAIN.企業食材CD = WK.企業食材CD"
	
	'＜join 店舗使用食材一覧(食材のみ)＋M_企業食材＞
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "		" & afGetSyokuzaiSqlSubQuery(aplngLogonKigyoCd, xintTenpo, xstrProductionDate) & "	SYOKUZAI"
	xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "  
		
	'＜WHERE＞
	xSql = xSql & " WHERE MAIN.企業CD = ?"
	xSql = xSql & " AND MAIN.店舗CD = ?"
	xSql = xSql & " AND	MAIN.半製品企業食材CD = ?"
	xSql = xSql & " AND	MAIN.開始日 <= ?"
	xSql = xSql & " AND	MAIN.終了日 > ?"
	xSql = xSql & " AND	MAIN.上位配送部門設定区分 = 0"	'-- 上位に配送設定半製品なし
	xSql = xSql & " AND	(MAIN.上位配送部門設定区分 = 1"	'-- 上位に配送設定半製品あり、または、食材、または、最下層の食材(半製品)
	xSql = xSql & "		OR (MAIN.半製品区分 = 0)"
	xSql = xSql & "		OR MAIN.階層番号 = 4)"
	Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call rParameterList.AddNumeric(xintTenpo, 4, 0)					'-- 店舗CD…Numeric(4, 0)
	Call rParameterList.AddVarchar(vSyokuzaiCd, 13)					'-- 企業食材CD…Varchar(13)
	Call rParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)
	Call rParameterList.AddVarchar(xstrProductionDate, 10)			'-- 生産日…Varchar(10)

	Select Case vWhereFlg
	Case 1
	'-- ≪手動生産出庫食材≫半製品区分="0" or 階層番号="4" or ※配送部門設定="1"(対象店舗CDが配送部門以外の場合のみ有効) の場合
		
		xSql = xSql & " AND	MAIN.企業食材CD = ?"
        xSql = xSql & xWhere
		Call rParameterList.AddVarchar(vGetSyokuzaiCd, 13)		        '-- 企業食材CD…Varchar(13)

		'-- 階層番号による制御
		Select Case vLevelNo
		Case "1"
			xSql = xSql & "	AND MAIN.階層番号 = 1"

		Case "2"
			xSql = xSql & " AND	MAIN.上位半製品CD1 = ?"
			xSql = xSql & "	AND	MAIN.階層番号 = 2"	
			Call rParameterList.AddVarchar(vTop1HanseihinCd, 13)	'-- 上位半製品CD1…Varchar(13)

		Case "3"
			xSql = xSql & " AND	MAIN.上位半製品CD1 = ?"
			xSql = xSql & " AND	MAIN.上位半製品CD2 = ?"
			xSql = xSql & "	AND	MAIN.階層番号 = 3"	
			Call rParameterList.AddVarchar(vTop1HanseihinCd, 13)	'-- 上位半製品CD1…Varchar(13)
			Call rParameterList.AddVarchar(vTop2HanseihinCd, 13)	'-- 上位半製品CD2…Varchar(13)
				
		Case "4"
			xSql = xSql & " AND	MAIN.上位半製品CD1 = ?"
			xSql = xSql & " AND	MAIN.上位半製品CD2 = ?"
			xSql = xSql & " AND	MAIN.上位半製品CD3 = ?"
			xSql = xSql & "	AND MAIN.階層番号 = 4"
			Call rParameterList.AddVarchar(vTop1HanseihinCd, 13)	'-- 上位半製品CD1…Varchar(13)
			Call rParameterList.AddVarchar(vTop2HanseihinCd, 13)	'-- 上位半製品CD2…Varchar(13)
			Call rParameterList.AddVarchar(vTop3HanseihinCd, 13)	'-- 上位半製品CD3…Varchar(13)

		End Select

    Case 2, 3
	'-- ≪手動生産出庫食材≫半製品区分="0" or 階層番号="4" or ※配送部門設定="1"(対象店舗CDが配送部門以外の場合のみ有効) の場合以外

		'-- 階層番号による制御
		Select Case vLevelNo
		Case "1"
			xSql = xSql & " AND	MAIN.上位半製品CD1 = ?"
			xSql = xSql & "	AND	MAIN.階層番号 >= 2"	
			Call rParameterList.AddVarchar(vGetSyokuzaiCd, 13)			'-- 企業食材CD…Varchar(13)

		Case "2"
			xSql = xSql & " AND	MAIN.上位半製品CD1 = ?"
			xSql = xSql & " AND	MAIN.上位半製品CD2 = ?"
			xSql = xSql & "	AND	MAIN.階層番号 >= 3"	
			Call rParameterList.AddVarchar(vTop1HanseihinCd, 13)	    '-- 上位半製品CD1…Varchar(13)
			Call rParameterList.AddVarchar(vGetSyokuzaiCd, 13)			'-- 企業食材CD…Varchar(13)

		Case "3"
			xSql = xSql & " AND	MAIN.上位半製品CD1 = ?"
			xSql = xSql & " AND	MAIN.上位半製品CD2 = ?"
			xSql = xSql & " AND	MAIN.上位半製品CD3 = ?"
			xSql = xSql & "	AND MAIN.階層番号 = 4"
			Call rParameterList.AddVarchar(vTop1HanseihinCd, 13)	'-- 上位半製品CD1…Varchar(13)
			Call rParameterList.AddVarchar(vTop2HanseihinCd, 13)	'-- 上位半製品CD2…Varchar(13)
			Call rParameterList.AddVarchar(vGetSyokuzaiCd, 13)			'-- 企業食材CD…Varchar(13)
				
		End Select
	End Select

	'＜GROUP BY＞
	xSql = xSql & " GROUP BY  MAIN.企業CD"
	xSql = xSql & "			, MAIN.店舗CD"
	xSql = xSql & "			, MAIN.半製品企業食材CD"

	afGetRecipTenkaiHanseihin_SubQuery = xSql

End Function

Function asMakeHtml_UpdateErrorList()
'************************************************************************
'*	関数名		: Function asMakeHtml_UpdateErrorList
'*	機能概要	: 更新エラーデータ表示用html作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
	Dim xIdx
	Dim xHtml
	
	xHtml = ""
	
	xHtml = xHtml & "<table class='forMessage'>"
	xHtml = xHtml & "<tr><td colspan='2'>以下に表示の食材は更新処理にてエラーが発生したため、データは更新できていません。<br><br></td></tr>"
	For xIdx = 0 To xstrUpdateErrCnt - 1
		xHtml = xHtml & "<tr><td>" & xstrUpdateErrList(0, xIdx) & "</td><td>： " & xstrUpdateErrList(1, xIdx) & "</td></tr>"
	Next
	xHtml = xHtml & "</table>"

	asMakeHtml_UpdateErrorList = xHtml

End Function

%>
