<%@ Language=VBScript %>
<% Option Explicit %>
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
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_count_tanka_save.asp
'*	機能概要		: カウント単価設定保存処理
'*	備考			:
'*	更新履歴		: 2011/05/20 Rev 11.4.28  新規作成 by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************ 
Dim apstrCountM     'カウント単価情報(マスタ値)
Dim apstrCountNone  'カウント単価情報なし文字列

'カウントなし    [ｶｳﾝﾄ1～3単価                ] + [ｶｳﾝﾄ1～3計上 ]
apstrCountNone = "000000" & "000000" & "000000" & "0" & "0" & "0"

	Call asSubCountTanka_MessageHtml(afUpdate_CountTanka())
	
Function afUpdate_CountTanka()
'************************************************************************
'*	関数名			: Function afUpdate_CountTanka
'*	機能概要		: M_勤怠基本ｶｳﾝﾄ単価設定の更新（登録 or 更新 or 削除）
'*	引数			: なし
'*	戻り値			: 結果メッセージ
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTenpoCd
Dim xCountTanka1
Dim xCountTanka2
Dim xCountTanka3
Dim xCountKbn1
Dim xCountKbn2
Dim xCountKbn3
Dim xTemp
Dim xRecCnt
Dim xResultCode
Dim xCountAll

    Call csCollectOperationLog("勤怠基本ｶｳﾝﾄ単価設定更新")
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_CountTanka = "ダミー時は処理なし"
		Exit Function
	End If
	
	'セッションチェック
 	If Not cfValidateSessionConnection() Then
	  Exit Function
	End If
	
	agstrKigyoCd = CStr(Session("wk_ComCD"))
	agstrUserId = CStr(Session("LogonID"))
	
	xTenpoCd	 = CLng(Trim(CStr(Request("TenpoCd"))))
	xCountTanka1 = CLng(cfNullToZero(Trim(CStr(Request("CountTanka1")))))
	xCountTanka2 = CLng(cfNullToZero(Trim(CStr(Request("CountTanka2")))))
	xCountTanka3 = CLng(cfNullToZero(Trim(CStr(Request("CountTanka3")))))
	xCountKbn1	 = CLng(Trim(CStr(Request("CountKbn1"))))
	xCountKbn2	 = CLng(Trim(CStr(Request("CountKbn2"))))
	xCountKbn3	 = CLng(Trim(CStr(Request("CountKbn3"))))
	
	'DB接続
	If Not(cfConnectDatabase) Then
		afUpdate_CountTanka = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "afUpdate_CountTanka(sub_count_tanka_save.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Exit Function
	End If

    'カウント情報を連結
    xCountAll = afFormat(xCountTanka1, "000000") & afFormat(xCountTanka2, "000000") & afFormat(xCountTanka3, "000000") & xCountKbn1 & xCountKbn2 & xCountKbn3

    '再計算対象ワーク登録処理
    If Not(afMakeWk_Saikeisan(xTenpoCd, xCountAll)) Then
        afUpdate_CountTanka = agstrMessage
		Call cfCloseDatabase
		Exit Function
	End If
	
	objConn.BeginTrans
	
	'SQL文
	If (xCountTanka1 = 0 And xCountTanka2 = 0 And xCountTanka3 = 0) Then
		'削除
		xStr = "DELETE FROM [M_勤怠基本ｶｳﾝﾄ単価設定]"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
		xStr = xStr & "   AND 店舗CD = " & xTenpoCd
	Else
		'計上区分=1なら単価はマイナス
		If xCountKbn1 = 1 Then
			xCountTanka1 = xCountTanka1 * -1
		End If
		If xCountKbn2 = 1 Then
			xCountTanka2 = xCountTanka2 * -1
		End If
		If xCountKbn3 = 1 Then
			xCountTanka3 = xCountTanka3 * -1
		End If
		
		xStr = "SELECT"
		xStr = xStr & "  企業CD"
		xStr = xStr & " FROM M_勤怠基本ｶｳﾝﾄ単価設定"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
		xStr = xStr & "   AND 店舗CD = " & xTenpoCd
		Call asOutputDebugModeSqlLogTxt("afUpdate_CountTanka(sub_count_tanka_save.asp)")

        xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xTemp, "afUpdate_CountTanka(sub_count_tanka_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
 			'更新
			xStr = "UPDATE [M_勤怠基本ｶｳﾝﾄ単価設定]"
			xStr = xStr & " SET"
			xStr = xStr & "  [ｶｳﾝﾄ1単価] = " & xCountTanka1
			xStr = xStr & ", [ｶｳﾝﾄ2単価] = " & xCountTanka2
			xStr = xStr & ", [ｶｳﾝﾄ3単価] = " & xCountTanka3
			xStr = xStr & ", [ｶｳﾝﾄ1計上区分] = " & xCountKbn1
			xStr = xStr & ", [ｶｳﾝﾄ2計上区分] = " & xCountKbn2
			xStr = xStr & ", [ｶｳﾝﾄ3計上区分] = " & xCountKbn3
			xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
			xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
			xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
			xStr = xStr & "   AND 店舗CD = " & xTenpoCd
       Case SQL_DATA_NONE
			'登録
			xStr = "INSERT INTO [M_勤怠基本ｶｳﾝﾄ単価設定]"
			xStr = xStr & "([企業CD]"
			xStr = xStr & ",[店舗CD]"
			xStr = xStr & ",[ｶｳﾝﾄ1単価]"
			xStr = xStr & ",[ｶｳﾝﾄ2単価]"
			xStr = xStr & ",[ｶｳﾝﾄ3単価]"
			xStr = xStr & ",[ｶｳﾝﾄ1計上区分]"
			xStr = xStr & ",[ｶｳﾝﾄ2計上区分]"
			xStr = xStr & ",[ｶｳﾝﾄ3計上区分]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & "VALUES"
			xStr = xStr & "(" & agstrKigyoCd				'<企業CD, numeric,>
			xStr = xStr & "," & xTenpoCd					'<店舗CD, numeric,>
			xStr = xStr & "," & xCountTanka1				'<ｶｳﾝﾄ1単価, money,>
			xStr = xStr & "," & xCountTanka2				'<ｶｳﾝﾄ2単価, money,>
			xStr = xStr & "," & xCountTanka3				'<ｶｳﾝﾄ3単価, money,>
			xStr = xStr & "," & xCountKbn1					'<ｶｳﾝﾄ1計上区分, numeric,>
			xStr = xStr & "," & xCountKbn2					'<ｶｳﾝﾄ2計上区分, numeric,>
			xStr = xStr & "," & xCountKbn3					'<ｶｳﾝﾄ3計上区分, numeric,>
			xStr = xStr & ",'" & agstrUserId & "'"			'<ﾕｰｻﾞID, varchar(8),>
			xStr = xStr & ",'" & agstrCreateDate & "')"		'<更新日付, varchar(19),>
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
    			afUpdate_CountTanka = MSG_ERR001
            Else
    			afUpdate_CountTanka = MSG_ERR057
            End If
			Exit Function
        End Select
		
	End If
	Call asOutputDebugModeSqlLogTxt("afUpdate_CountTanka(sub_count_tanka_save.asp)")

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_CountTanka(sub_count_tanka_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		objConn.RollbackTrans
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		afUpdate_CountTanka = MSG_ERR001
        Else
    		afUpdate_CountTanka = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Call cfCloseDatabase
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)

    '再計算対象を実テーブルに登録
    '----人件費
    If Not afInsert_KintaiSaikeisanJinkenhi Then
   		afUpdate_CountTanka = agstrMessage
        objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Function
	End If
	
	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
	afUpdate_CountTanka = MSG_INF003
	
End Function

Function afMakeWk_Saikeisan(ByVal vTenpoCd, ByVal vCountAll)
'************************************************************************
'*	関数名			: Function afMakeWk_Saikeisan
'*	版数			: 001
'*	機能概要		: 再計算対象のワーク登録
'*	引数			: vTenpoCd ：店舗CD
'*	引数			: vCountAll：カウント情報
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
Dim xCnt

	afMakeWk_Saikeisan = False

    '勤怠基本ｶｳﾝﾄ単価設定マスタの取得
    If Not afGet_KintaiCountM(vTenpoCd) Then Exit Function

    '変更有無のチェック
    If Not afIs_Change(vCountAll) Then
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

        '人件費再計算対象をワークテーブルに登録
        '----社員
        If Not afInsert_KintaiSaikeisanJinkenhi_Work(xGetsudo, xGetsudoFrom, xGetsudoTo, True, vTenpoCd, vCountAll) Then Exit Function
        '---- PA
        If Not afInsert_KintaiSaikeisanJinkenhi_Work(xGetsudoPa, xGetsudoFromPa, xGetsudoToPa, False, vTenpoCd, vCountAll) Then Exit Function

	Next

	afMakeWk_Saikeisan = True
	
End Function

Function afGet_KintaiCountM(ByVal vTenpoCd)
'************************************************************************
'*	関数名			: Function afGet_KintaiM
'*	版数			: 001
'*	機能概要		: 勤怠基本ｶｳﾝﾄ単価設定マスタ情報の取得
'*	引数			: vTenpoCd    ：店舗CD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
	
	afGet_KintaiCountM = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afGet_KintaiCountM = True
		Exit Function
	End If
	
	'SQL文(M_勤怠基本ｶｳﾝﾄ単価設定からデータ取得)
	xStr = "SELECT " & afGet_CountTankaAllColumnSql
	xStr = xStr & " FROM [M_勤怠基本ｶｳﾝﾄ単価設定] WITH(NOLOCK)"
	xStr = xStr & " WHERE [M_勤怠基本ｶｳﾝﾄ単価設定].[企業CD] = " & agstrKigyoCd
	xStr = xStr & "   AND [M_勤怠基本ｶｳﾝﾄ単価設定].[店舗CD] = " & vTenpoCd

	Call asOutputDebugModeSqlLogTxt("afGet_KintaiCountM(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGet_KintaiCountM(sub_count_tanka_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrCountM = CStr(xListTbl(0, 0))
    Case SQL_DATA_NONE
        apstrCountM = apstrCountNone
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGet_KintaiCountM = True
	
End Function

Function afIs_Change(ByVal vCountAll)
'************************************************************************
'*	関数名			: Function afIs_Change
'*	版数			: 001
'*	機能概要		: 変更有無のチェック
'*	引数			: vCountAll：カウント情報
'*	戻り値			: True:変更有時、False:変更無時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	
	If agblnDummyMode Then
		'ダミー時は処理なし
    	afIs_Change = False
		Exit Function
	End If
	
    If apstrCountM  = vCountAll Then
        afIs_Change = False '変更無
    Else
        afIs_Change = True  '変更有
    End If
	
End Function

Function afInsert_KintaiSaikeisanJinkenhi_Work(ByVal vGetsudo, ByVal vGetsudoFrom, ByVal vGetsudoTo, ByVal vIsShain, ByVal vTenpoCd, ByVal vCountAll)
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanJinkenhi_Work
'*	機能概要		: WM_再計算対象社員の登録(人件費)
'*	引数			: vGetsudo     ：月度
'*	    			: vGetsudoFrom ：月度開始日
'*	    			: vGetsudoTo   ：月度終了日
'*	    			: vIsShain     ：社員=True, 社員以外=False
'*	    			: vTenpoCd     ：店舗CD
'*	    			: vCountAll    ：カウント情報
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xIdx
Dim xRecCnt
Dim xResultCode
	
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
   	xStr = xStr & " " & afGet_ShinkyuShaniSelectSql(vGetsudoFrom, True, False, "", "") & ") TMP_社員"
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_勤怠基本ｶｳﾝﾄ単価設定].[企業CD]"
   	xStr = xStr & "  , " & afGet_CountTankaAllColumnSql & " AS ｶｳﾝﾄ全部"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_勤怠基本ｶｳﾝﾄ単価設定] WITH(NOLOCK)"
    xStr = xStr & "    WHERE"
    xStr = xStr & "      [M_勤怠基本ｶｳﾝﾄ単価設定].[店舗CD]  = 0 "
   	xStr = xStr & " ) TMP_ｶｳﾝﾄ単価企業"
   	xStr = xStr & " ON "
    xStr = xStr & "  [TMP_社員].[参照企業CD] = [TMP_ｶｳﾝﾄ単価企業].[企業CD]"
   	xStr = xStr & " LEFT JOIN ("
   	xStr = xStr & "  SELECT"
   	xStr = xStr & "    [M_勤怠基本ｶｳﾝﾄ単価設定].[企業CD]"
   	xStr = xStr & "  , [M_勤怠基本ｶｳﾝﾄ単価設定].[店舗CD]"
   	xStr = xStr & "  , " & afGet_CountTankaAllColumnSql & " AS ｶｳﾝﾄ全部"
   	xStr = xStr & "  FROM"
   	xStr = xStr & "    [M_勤怠基本ｶｳﾝﾄ単価設定] WITH(NOLOCK)"
   	xStr = xStr & " ) TMP_ｶｳﾝﾄ単価店舗"
   	xStr = xStr & " ON "
    xStr = xStr & "  [TMP_社員].[企業CD] = [TMP_ｶｳﾝﾄ単価店舗].[企業CD]"
    xStr = xStr & " AND"
    xStr = xStr & "  [TMP_社員].[現店舗CD] = [TMP_ｶｳﾝﾄ単価店舗].[店舗CD]"

	xStr = xStr & " WHERE"
    If vTenpoCd = 0 Then
       	xStr = xStr & "  [TMP_社員].[参照企業CD] = " & agstrKigyoCd
    Else
       	xStr = xStr & "  [TMP_社員].[企業CD]     = " & agstrKigyoCd
        xStr = xStr & " AND"
	    xStr = xStr & "  [TMP_社員].[現店舗CD]   = "& vTenpoCd
    End If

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
	xStr = xStr & afGet_SaikeisanTaishoSelectSql(vGetsudo, P_CON_SAIKEISANKBN_JINKENHI)
	xStr = xStr & "  )"

    If vTenpoCd = 0 Then
	    xStr = xStr & " AND"
        xStr = xStr & "  [TMP_ｶｳﾝﾄ単価店舗].[企業CD] IS NULL"
	    xStr = xStr & " AND"
        xStr = xStr & "  ISNULL([TMP_ｶｳﾝﾄ単価企業].[ｶｳﾝﾄ全部], '" & apstrCountNone & "') <> '" & vCountAll & "'"
    Else
	    xStr = xStr & " AND"
        xStr = xStr & "  ISNULL([TMP_ｶｳﾝﾄ単価店舗].[ｶｳﾝﾄ全部], ISNULL([TMP_ｶｳﾝﾄ単価企業].[ｶｳﾝﾄ全部], '" & apstrCountNone & "')) <>"
        If vCountAll = apstrCountNone Then
            xStr = xStr & "  ISNULL([TMP_ｶｳﾝﾄ単価企業].[ｶｳﾝﾄ全部], '" & apstrCountNone & "')"
        Else
            xStr = xStr & "'" & vCountAll & "'"
        End If
    End If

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
	xStr = xStr & "    AND ("
	xStr = xStr & "        [B_勤怠F].[ｶｳﾝﾄ1] > 0 "
	xStr = xStr & "      OR"
	xStr = xStr & "        [B_勤怠F].[ｶｳﾝﾄ2] > 0 "
	xStr = xStr & "      OR"
	xStr = xStr & "        [B_勤怠F].[ｶｳﾝﾄ3] > 0 "
	xStr = xStr & "    )"
	xStr = xStr & "  )"

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanJinkenhi(sub_count_tanka_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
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

Function afGet_CountTankaAllColumnSql()
'************************************************************************
'*	関数名			: Function afGet_CountTankaAllColumnSql
'*	機能概要		: M_勤怠基本ｶｳﾝﾄ単価設定項目(連結)取得SQL
'*	引数			: なし
'*	戻り値			: SQL(SELECT)
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr

    xStr = ""
   	xStr = xStr & "    RIGHT('000000' + CONVERT(VARCHAR, ABS(CONVERT(NUMERIC, [M_勤怠基本ｶｳﾝﾄ単価設定].[ｶｳﾝﾄ1単価]))), 6)"
   	xStr = xStr & "  + RIGHT('000000' + CONVERT(VARCHAR, ABS(CONVERT(NUMERIC, [M_勤怠基本ｶｳﾝﾄ単価設定].[ｶｳﾝﾄ2単価]))), 6)"
   	xStr = xStr & "  + RIGHT('000000' + CONVERT(VARCHAR, ABS(CONVERT(NUMERIC, [M_勤怠基本ｶｳﾝﾄ単価設定].[ｶｳﾝﾄ3単価]))), 6)"
   	xStr = xStr & "  + CONVERT(VARCHAR, [M_勤怠基本ｶｳﾝﾄ単価設定].[ｶｳﾝﾄ1計上区分])"
   	xStr = xStr & "  + CONVERT(VARCHAR, [M_勤怠基本ｶｳﾝﾄ単価設定].[ｶｳﾝﾄ2計上区分])"
   	xStr = xStr & "  + CONVERT(VARCHAR, [M_勤怠基本ｶｳﾝﾄ単価設定].[ｶｳﾝﾄ3計上区分])"

    afGet_CountTankaAllColumnSql = xStr
End Function

Sub asSubCountTanka_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSubCountTanka_MessageHtml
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
<div id="divSubCountTanka">
	<table width="100%" height="120px">
	<tr height="60px">
		<td width="100%" align="center" valign="bottom">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
<%
    If agblnSaikeisanFlg = True Then
%>
	<tr>
		<td width="90%" height="60px" align="center" valign="middle">
			<br/><span style="color: red; font-weight: bold;"><% = P_CON_MESSAGE_SAIKEISAN %></span><br/><br/>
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
