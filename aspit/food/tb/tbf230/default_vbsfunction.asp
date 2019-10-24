<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************
        
Function afExistsKintaiMasterDataConvert(vKigyoCode)
'************************************************************************
'*  関数名　　: Function afExistsKintaiMasterDataConvert()
'*  機能概要　: 勤怠データ移行中確認用処理(移行中の場合、処理中止)
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 移行中か移行後の場合、移行中のエラーコードを出力
'*  更新履歴　: Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************
	afExistsKintaiMasterDataConvert = False

    Const X_CON_COL_DATA_CONVERT_FLAG = 0
    Const X_CON_COL_KINTAI_USE_KUBUN = 1
    
    Dim xSql
    Dim xParameterList
    Set xParameterList = New ParameterList
	xSql = ""
	xSql = "SELECT データ移行中ﾌﾗｸﾞ, 勤怠使用区分 "
	xSql = xSql & "FROM M_勤怠基本 "
	xSql = xSql & "WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)     '企業CD, numeric(8, 0)
    
    Dim xDataListTbl()
    Dim xDataListCnt
    Dim xResultCode
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "afExistsKintaiMasterDataConvert(timeRecorder.asp):", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		If xDataListTbl(X_CON_COL_DATA_CONVERT_FLAG, 0) = "1" then
			aplngErrorCd = P_CON_ERR_KINTAI_DATA_CONVERT
        ElseIf xDataListTbl(X_CON_COL_KINTAI_USE_KUBUN, 0) <> "1" then
			aplngErrorCd = P_CON_ERR_KINTAI_DATA_CONVERTED
        Else
		    afExistsKintaiMasterDataConvert = True
		End If
    Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_KINTAI_MASTER_NON
			Exit Function
    Case Else
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
    End Select
End Function

%>
