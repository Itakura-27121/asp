<!-- download_Control_jyoken.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_Control_jyoken.asp
'*	機能概要		: 勤怠データダウンロード：ダウンロード検索条件画面のコントロール
'*	備考			: 
'*  更新履歴		: Rev 11.5.11 新規作成 by 鈴木
'*					: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
'■変数宣言
'企業設定値

'DLパターン配列(従業員+勤怠)
'	列0 : ﾊﾟﾀｰﾝCD
'	列1 : ﾊﾟﾀｰﾝ名称
'	列2 : DLﾌｧｲﾙ名
Dim agarrJyoken_DlPatternTbl_J()
Dim agintJyoken_DlPatternCnt_J
Dim agarrJyoken_DlPatternTbl_K()
Dim agintJyoken_DlPatternCnt_K


Function afGetDlPatternList()
'************************************************************************
'*	関数名			: Function afGetDlPatternList
'*	機能概要		: ダウンロードパターンのリストを取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.5.11 新規作成 by 鈴木
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xTempCnt
    Dim xResultCode
	
	afGetDlPatternList = False
	
	'従業員情報のDLパターンを取得
	xSql = ""
	xSql = xSql & "SELECT MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xSql = xSql & "     , MT_給与連携DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
	xSql = xSql & "     , MT_給与連携DLﾊﾟﾀｰﾝ.勤怠ﾊﾟﾀｰﾝ"
	xSql = xSql & "  FROM MT_給与連携DLﾊﾟﾀｰﾝ"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , ﾊﾟﾀｰﾝCD"
	xSql = xSql & "          FROM MT_給与連携DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & "         WHERE 企業CD IN (0, " & Session("wk_ComCd") & ")"
	xSql = xSql & "       ) WK_詳細"
	xSql = xSql & "    ON MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = WK_詳細.企業CD"
	xSql = xSql & "   AND MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = WK_詳細.ﾊﾟﾀｰﾝCD"
	xSql = xSql & " WHERE MT_給与連携DLﾊﾟﾀｰﾝ.区分 = 1"
	xSql = xSql &  " AND (MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = 0"
	xSql = xSql &   " OR (MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = " & Session("wk_ComCd")
	If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
		xSql = xSql & "   AND (    MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 0"
		xSql = xSql & "        OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 1 AND MT_給与連携DLﾊﾟﾀｰﾝ.店舗CD =  " & Session("WK_BrcCd") & ")"
		xSql = xSql & "        OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 2 AND MT_給与連携DLﾊﾟﾀｰﾝ.ﾕｰｻﾞID = '" & Session("LogonId") & "')"
		xSql = xSql & "       )"
	End If
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " MT_給与連携DLﾊﾟﾀｰﾝ.企業CD DESC"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 DESC"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.表示順"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, agintJyoken_DlPatternCnt_J, agarrJyoken_DlPatternTbl_J, "afGetDlPatternList(default_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	'勤怠実績のDLパターンを取得
	xSql = ""
	xSql = xSql & "SELECT MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xSql = xSql & "     , MT_給与連携DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
	xSql = xSql & "     , MT_給与連携DLﾊﾟﾀｰﾝ.勤怠ﾊﾟﾀｰﾝ"
	xSql = xSql & "  FROM MT_給与連携DLﾊﾟﾀｰﾝ"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , ﾊﾟﾀｰﾝCD"
	xSql = xSql & "          FROM MT_給与連携DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & "         WHERE 企業CD IN (0, " & Session("wk_ComCd") & ")"
	xSql = xSql & "       ) WK_詳細"
	xSql = xSql & "    ON MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = WK_詳細.企業CD"
	xSql = xSql & "   AND MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = WK_詳細.ﾊﾟﾀｰﾝCD"
	xSql = xSql & " WHERE MT_給与連携DLﾊﾟﾀｰﾝ.区分 = 2"
	xSql = xSql &  " AND (MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = 0"
	xSql = xSql &   " OR (MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = " & Session("wk_ComCd")
	If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
		xSql = xSql & "   AND (    MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 0"
		xSql = xSql & "        OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 1 AND MT_給与連携DLﾊﾟﾀｰﾝ.店舗CD =  " & Session("WK_BrcCd") & ")"
		xSql = xSql & "        OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 2 AND MT_給与連携DLﾊﾟﾀｰﾝ.ﾕｰｻﾞID = '" & Session("LogonId") & "')"
		xSql = xSql & "       )"
	End If
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " MT_給与連携DLﾊﾟﾀｰﾝ.企業CD DESC"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 DESC"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.表示順"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, agintJyoken_DlPatternCnt_K, agarrJyoken_DlPatternTbl_K, "afGetDlPatternList(default_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR01
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	'パターンの存在チェック
	If (agintJyoken_DlPatternCnt_J + agintJyoken_DlPatternCnt_K) = 0 Then
		apstrMessage = Replace(MSG_INF005, "{0}", "勤怠データパターン")
		Exit Function
	End If
	
	'正常終了
	afGetDlPatternList = True
	
End Function

Function afGetRequireKigyoFlg(ByRef rValue)
'************************************************************************
'*	関数名			: Function apintRequireKigyoFlg
'*	機能概要		: 月度時企業選択必須フラグの取得処理
'*	引数			: ByRef rValue     :月度時企業選択必須フラグ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xTempValue
Dim xResultCode
	
	afGetRequireKigyoFlg = False
	
	If aplngFcMode <> G_CON_FC_MODE_SEE Then
		'FCｼﾞｰ以外ではFalse
		rValue = False
		afGetRequireKigyoFlg = True
		Exit Function
	End If
	
	rValue = True
	
	xStr = "SELECT"
	xStr = xStr & " ＦＣ店舗設定"
	xStr = xStr & " FROM M_企業修正"
	xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCd")
	
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xTempValue, "apintRequireKigyoFlg(download_Control_jyoken.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		If CLng(xTempValue) = "1" Then
			rValue = False
		End If
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetRequireKigyoFlg = True
	
End Function
%>
