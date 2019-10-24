<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/format.asp"-->					<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_travel_cost_save.asp
'*	機能概要		: 交通費上限店舗個別設定保存処理
'*	備考			:
'*	更新履歴		: 2011/05/20 Rev 11.4.28  新規作成 by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	
	Call asSubTravelCost_MessageHtml(afUpdate_TravelCost())
	
Function afUpdate_TravelCost()
'************************************************************************
'*	関数名			: Function afUpdate_TravelCost
'*	機能概要		: M_勤怠基本交通費の更新（登録 or 更新 or 削除）
'*	引数			: なし
'*	戻り値			: 結果メッセージ
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xDataSetList
Dim xTempSet
Dim xTenpoCd
Dim xValue
Dim xTemp
Dim xIdx
Dim xRecCnt
Dim xResultCode
	
    Call csCollectOperationLog("勤怠基本交通費更新")

	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_TravelCost = "ダミー時は処理なし"
		Exit Function
	End If
	
	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Exit Function
	End If
	
	agstrKigyoCd = CStr(Session("wk_ComCD"))
	agstrUserId = CStr(Session("LogonID"))
	
	xDataSetList = Split(Trim(CStr(Request("DataSetList"))), ",")
	If UBound(xDataSetList) < 0 Then
		'ユーザによりデータが削除されています<br>検索をやり直してください
		afUpdate_TravelCost = MSG_ERR002
		Exit Function
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		afUpdate_TravelCost = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "afUpdate_TravelCost(sub_travel_cost_save.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Exit Function
	End If

    '再計算対象ワーク登録処理
    If Not(afMakeWk_Saikeisan(xDataSetList)) Then
		afUpdate_TravelCost = agstrMessage
		Call cfCloseDatabase
		Exit Function
	End If
	
	objConn.BeginTrans
	
	For xIdx = LBound(xDataSetList) To UBound(xDataSetList)
		xTempSet = Split(xDataSetList(xIdx), ":")
		xTenpoCd = xTempSet(0)
		xValue = cfNullToZero(xTempSet(1))
		
		'SQL文
		If CLng(xValue) = 0 Then
			'削除
			xStr = "DELETE FROM [M_勤怠基本交通費]"
			xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
			xStr = xStr & "   AND 店舗CD = " & xTenpoCd
		Else
			xStr = "SELECT"
			xStr = xStr & "  企業CD"
			xStr = xStr & " FROM M_勤怠基本交通費"
			xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
			xStr = xStr & "   AND 店舗CD = " & xTenpoCd
			Call asOutputDebugModeSqlLogTxt("afUpdate_TravelCost(sub_travel_cost_save.asp)")

            xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xTemp, "afUpdate_TravelCost(sub_travel_cost_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				'更新
				xStr = "UPDATE [M_勤怠基本交通費]"
				xStr = xStr & " SET"
				xStr = xStr & "  [交通費] = " & xValue
				xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
				xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
				xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
				xStr = xStr & "   AND 店舗CD = " & xTenpoCd
            Case SQL_DATA_NONE
				'登録
				xStr = "INSERT INTO [M_勤怠基本交通費]"
				xStr = xStr & "([企業CD]"
				xStr = xStr & ",[店舗CD]"
				xStr = xStr & ",[交通費]"
				xStr = xStr & ",[ﾕｰｻﾞID]"
				xStr = xStr & ",[更新日付])"
				xStr = xStr & "VALUES"
				xStr = xStr & "(" & agstrKigyoCd			'<企業CD, numeric,>
				xStr = xStr & "," & xTenpoCd				'<店舗CD, numeric,>
				xStr = xStr & "," & xValue					'<交通費, money,>
				xStr = xStr & ",'" & agstrUserId & "'"		'<ﾕｰｻﾞID, varchar(8),>
				xStr = xStr & ",'" & agstrCreateDate & "')"	'<更新日付, varchar(19),>
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
	    			afUpdate_TravelCost = MSG_ERR001
                Else
	    			afUpdate_TravelCost = MSG_ERR057
                End If
				Exit Function
            End Select
			
		End If
		Call asOutputDebugModeSqlLogTxt("afUpdate_TravelCost(sub_travel_cost_save.asp)")
		
		'SQL実行
        xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_TravelCost(sub_travel_cost_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
			objConn.RollbackTrans
            If cfSystemRetryPossible(xResultCode) Then
    			afUpdate_TravelCost = MSG_ERR001
            Else
    			afUpdate_TravelCost = MSG_ERR057
            End If
			Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
			Call cfCloseDatabase
			Exit Function
        End Select

		Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	Next

    '再計算対象を実テーブルに登録
    '----交通費
    If Not afInsert_KintaiSaikeisanKotsuhi Then
        objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Function
	End If
	
	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
	// 更新が終了しました
	afUpdate_TravelCost = MSG_INF003
	
End Function

Function afMakeWk_Saikeisan(ByVal vKotsuhiAfter())
'************************************************************************
'*	関数名			: Function afMakeWk_Saikeisan
'*	版数			: 001
'*	機能概要		: 再計算対象のワーク登録
'*	引数			: vKotsuhiAfter：変更後交通費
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
Dim xKotsuhiBefore()
Dim xTenpoCd()
Dim xKotsuhi()
Dim xCnt

	afMakeWk_Saikeisan = False

    '勤怠基本交通費マスタの取得
    If Not afGet_KintaiKotsuhiM(xKotsuhiBefore) Then Exit Function

    '変更有無のチェック
    If Not afIs_Change(xKotsuhiBefore, vKotsuhiAfter, xTenpoCd, xKotsuhi) Then
        afMakeWk_Saikeisan = True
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

        '交通費再計算対象をワークテーブルに登録
        '----社員
        If Not afInsert_KintaiSaikeisanKotsuhi_Work(xGetsudo, xGetsudoFrom, xGetsudoTo, True, xTenpoCd, xKotsuhi) Then Exit Function
        '---- PA
        If Not afInsert_KintaiSaikeisanKotsuhi_Work(xGetsudoPa, xGetsudoFromPa, xGetsudoToPa, False, xTenpoCd, xKotsuhi) Then Exit Function

	Next

	afMakeWk_Saikeisan = True
	
End Function

Function afGet_KintaiKotsuhiM(rKotsuhi())
'************************************************************************
'*	関数名			: Function afGet_KintaiM
'*	版数			: 001
'*	機能概要		: 勤怠基本交通費マスタ情報の取得
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
Dim xStartDay
	
	afGet_KintaiKotsuhiM = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afGet_KintaiKotsuhiM = True
		Exit Function
	End If

	apintFcKbn		= CLng(Right(Session("PROCID"),1))
	apintTenpoKbn	= 9

	If (afGetHiduke=False) Then Exit Function
	
	'SQL文(M_勤怠基本交通費からデータ取得)
	xStr = "SELECT"
	xStr = xStr & " CONVERT(VARCHAR,[M_店舗].[店舗CD]) + ':' + CASE WHEN [M_勤怠基本交通費].[交通費] IS NULL THEN '' ELSE CONVERT(VARCHAR,CONVERT(NUMERIC,[M_勤怠基本交通費].[交通費], 0)) END"
	xStr = xStr & " FROM M_店舗 WITH(NOLOCK)"
	xStr = xStr & " LEFT JOIN M_勤怠基本交通費 WITH(NOLOCK)"
	xStr = xStr & "  ON M_店舗.企業CD = M_勤怠基本交通費.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD = M_勤怠基本交通費.店舗CD"
	'--- 閉店店舗対応
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, apstrKitenbi, agstrKigyoCd, 0)
	xStr = xStr & "       ) WK_企業"
	xStr = xStr & "    ON M_店舗.企業CD = WK_企業.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = WK_企業.店舗CD"

	Call asOutputDebugModeSqlLogTxt("afGet_KintaiM(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGet_KintaiKotsuhiM(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        For xIdx = 0 To UBound(xListTbl, 2)
            Redim Preserve rKotsuhi(xIdx)
            rKotsuhi(xIdx) = CStr(xListTbl(0, xIdx))
        Next
    Case SQL_DATA_NONE
		Redim rKotsuhi(0)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGet_KintaiKotsuhiM = True
	
End Function

Function afIs_Change(ByVal vKotsuhiBefore, ByVal vKotsuhiAfter, ByRef rTenpoCd(), ByRef rKotsuhi())
'************************************************************************
'*	関数名			: Function afIs_Change
'*	版数			: 001
'*	機能概要		: 変更有無のチェック
'*	引数			: vKotsuhiBefore：変更前の店舗CD：交通費
'*	     			: vKotsuhiAfter ：変更後の店舗CD：交通費
'*	     			: rTenpoCd      ：変更のあった店舗CD
'*	     			: rKotsuhi      ：変更のあった交通費
'*	戻り値			: 処理対象対象交通費
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xIdx
'Dim xArr
Dim xTmpBefore
Dim xTmpAfter

Dim xArrIdx

   	afIs_Change = False

	If agblnDummyMode Then
		'ダミー時は処理なし
		Exit Function
	End If

    xArrIdx = 0

    Redim rTenpoCd(0)
    Redim rKotsuhi(0)

	For xIdx = 0 To Ubound(vKotsuhiAfter)
        xTmpAfter = Split(vKotsuhiAfter(xIdx), ":")
        xTmpBefore = Split(vKotsuhiBefore(xIdx), ":")
        If xTmpBefore(1) <> xTmpAfter(1) Then
            Redim Preserve rTenpoCd(xArrIdx)
            Redim Preserve rKotsuhi(xArrIdx)
            rTenpoCd(xArrIdx) = xTmpAfter(0)
            If xTmpAfter(1) <> "" Then
                rKotsuhi(xArrIdx) = xTmpAfter(1)
            Else
                rKotsuhi(xArrIdx) = "0"
            End If
            xArrIdx = xArrIdx + 1
       End If
    Next

    '変更対象となった店舗が存在する場合、変更有
    If Not IsEmpty(rTenpoCd(0)) Then
        afIs_Change = True
    End If

End Function

Function afInsert_KintaiSaikeisanKotsuhi_Work(ByVal vGetsudo, ByVal vGetsudoFrom, ByVal vGetsudoTo, ByVal vIsShain, ByVal vTenpoCd(), ByVal vKotsuhi())
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanKotsuhi_Work
'*	機能概要		: WM_再計算対象社員の登録(交通費)
'*	引数			: vGetsudo     ：月度
'*	    			: vGetsudoFrom ：月度開始日
'*	    			: vGetsudoTo   ：月度終了日
'*	    			: vIsShain     ：社員=True, 社員以外=False
'*	    			: vTenpoCd()   ：店舗CD
'*	    			: vKotsuhi()   ：交通費
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xIdx
Dim xRecCnt
Dim xResultCode
Dim xStrOptSelect
Dim xStrOptWhere
	
	afInsert_KintaiSaikeisanKotsuhi_Work = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_KintaiSaikeisanKotsuhi_Work = True
		Exit Function
	End If
	
    xStr = "INSERT INTO [WM_再計算対象社員] ("
	xStr = xStr & afGet_WkInsertColumnSql
	xStr = xStr & ")"
	xStr = xStr & " SELECT"
	xStr = xStr & afGet_WkSelectValueSql(vGetsudo, vGetsudoFrom, vGetsudoTo, P_CON_SAIKEISANKBN_KOTSUHI)

    xStrOptSelect = ""
   	xStrOptSelect = xStrOptSelect & "  , CASE"
	xStrOptSelect = xStrOptSelect & "      CASE WHEN [M_社員].[新店舗開始日] <= '" & vGetsudoFrom & "'"
	xStrOptSelect = xStrOptSelect & "        THEN [M_社員].[新店舗CD]"
	xStrOptSelect = xStrOptSelect & "        ELSE [M_社員].[店舗CD]"
	xStrOptSelect = xStrOptSelect & "      END"
    For xIdx = 0 To UBound(vTenpoCd)
   	    xStrOptSelect = xStrOptSelect & "    WHEN " & vTenpoCd(xIdx) & " THEN " & vKotsuhi(xIdx)
    Next
   	xStrOptSelect = xStrOptSelect & "    END AS 変更後交通費"

    xStrOptWhere = ""
    xStrOptWhere = xStrOptWhere & "  WHERE"
    xStrOptWhere = xStrOptWhere & "    [M_社員].[企業CD]  = " & agstrKigyoCd
    xStrOptWhere = xStrOptWhere & "  AND"
	xStrOptWhere = xStrOptWhere & "    CASE WHEN [M_社員].[新店舗開始日] <= '" & vGetsudoFrom & "'"
	xStrOptWhere = xStrOptWhere & "      THEN [M_社員].[新店舗CD]"
	xStrOptWhere = xStrOptWhere & "      ELSE [M_社員].[店舗CD]"
	xStrOptWhere = xStrOptWhere & "    END IN (" & Join(vTenpoCd, ",") & ")"

	xStr = xStr & " FROM ("
   	xStr = xStr & " " & afGet_ShinkyuShaniSelectSql(vGetsudoFrom, False, False, xStrOptSelect, xStrOptWhere) & ") TMP_社員"
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_勤怠基本交通費].[企業CD]"
   	xStr = xStr & "  , [M_勤怠基本交通費].[交通費]"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_勤怠基本交通費] WITH(NOLOCK)"
    xStr = xStr & "    WHERE"
    xStr = xStr & "      [M_勤怠基本交通費].[店舗CD]  = 0 "
   	xStr = xStr & " ) TMP_交通費企業"
   	xStr = xStr & " ON "
    xStr = xStr & "  [TMP_社員].[企業CD] = [TMP_交通費企業].[企業CD]"
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_勤怠基本交通費].[企業CD]"
   	xStr = xStr & "  , [M_勤怠基本交通費].[店舗CD]"
   	xStr = xStr & "  , [M_勤怠基本交通費].[交通費]"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_勤怠基本交通費] WITH(NOLOCK)"
   	xStr = xStr & " ) TMP_交通費店舗"
   	xStr = xStr & " ON "
    xStr = xStr & "  [TMP_社員].[企業CD] = [TMP_交通費店舗].[企業CD]"
    xStr = xStr & " AND"
    xStr = xStr & "  [TMP_社員].[現店舗CD] = [TMP_交通費店舗].[店舗CD]"

	xStr = xStr & " WHERE"
	xStr = xStr & "  [TMP_社員].[企業CD] = " & agstrKigyoCd

	xStr = xStr & " AND"
    If vIsShain Then
	    xStr = xStr & "  [TMP_社員].[社員区分] = " & P_CON_SHAINKBN_SHAIN
    Else
	    xStr = xStr & "  [TMP_社員].[社員区分] <> " & P_CON_SHAINKBN_SHAIN
    End If

    'B_勤怠締集計Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_ShimeShukeiFSelectSql(vGetsudo)
	xStr = xStr & "  )"
    'B_勤怠再計算対象Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_SaikeisanTaishoSelectSql(vGetsudo, P_CON_SAIKEISANKBN_KOTSUHI)
	xStr = xStr & "  )"

	xStr = xStr & " AND"
	xStr = xStr & "  [TMP_社員].[交通費区分] = " & P_CON_KOTSUHIKBN_HIARI
	xStr = xStr & " AND"
	xStr = xStr & "  [TMP_社員].[交通費上限] = 0"
	xStr = xStr & " AND ("
	xStr = xStr & "  [TMP_社員].[交通費] > 0"
	xStr = xStr & " OR"
	xStr = xStr & "  [TMP_社員].[新交通費] > 0"
	xStr = xStr & " )"
	xStr = xStr & " AND"
	xStr = xStr & "  ISNULL([TMP_交通費店舗].[交通費], ISNULL([TMP_交通費企業].[交通費], 0)) <> [TMP_社員].[変更後交通費]" 

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanKotsuhi_Work(sub_travel_cost_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afInsert_KintaiSaikeisanKotsuhi_Work = True
	
End Function

Sub asSubTravelCost_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSubTravelCost_MessageHtml
'*	機能概要		: 承認処理結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
%>
<script type="text/javascript" language="JavaScript">
<!--
/**
 *機能概要：コマンドボタン定義
 */
$(function () {
    $("#btnMoveKintaiSaikeisan").click(function () {
        window.location.href = "<%=P_CON_URL_SAIKEISAN%>";
    });
})
//-->
</script>
<div id="divSubTravelCost">
	<table width="100%">
	<tr height="200px">
		<td width="100%" align="center" valign="bottom">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
<%
    If agblnSaikeisanFlg = True Then
%>
	<tr>
		<td width="90%" height="100px" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = P_CON_MESSAGE_SAIKEISAN %></span><br/><br/>
            <img src="<% = G_CON_IMG_BTN_MOVE_KINTAI_RECALCULATION %>" id="btnMoveKintaiSaikeisan" alt="違算人件費チェック／再計算へ" class="img_button">
		</td>
	</tr>
<%
    End If
%>
	</table>
</div>
<%
End Sub
%>
