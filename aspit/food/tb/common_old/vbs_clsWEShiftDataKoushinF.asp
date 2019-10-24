<!-- vbs_clsWEShiftDataKoushinF.asp Rev 11.12.12 -->
<%

Class clsWEShiftDataKoushinF
'************************************************************************
'*  クラス名	: clsWEShiftDataKoushinF
'*  機能概要	: WE_ｼﾌﾄﾃﾞｰﾀ更新Fの操作クラス
'*  備考		: 
'*  更新履歴	: Rev 2011/12/12 新規作成 by 鈴木
'************************************************************************	
	
	'------------------------------------------------------------
	' メンバ変数
	'------------------------------------------------------------
	Public SessionId	'セッションID
	Public CreateDate	'作成日時
	Public KigyoCd		'企業CD
	Public ShainCd		'社員CD
	Public YMD			'年月日

    
	'------------------------------------------------------------
	' メソッド
	'------------------------------------------------------------
	Sub SetTargetInfo(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD)
	'************************************************************************
	'*  関数名		: Function SetTargetInfo() 
	'*  機能概要	: 処理対象抽出用の情報をセット
	'*  引数		: xSessionId  : セッションID
	'*				: xCreateDate : 作成日時
	'*				: xKigyoCd    : 企業CD
	'*				: xShainCd    : 社員CD
	'*				: xYMD        : 年月日
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
	On Error Resume Next
		SessionId  = Trim(CStr(xSessionId))
		CreateDate = Trim(CStr(xCreateDate))
		KigyoCd    = Trim(CStr(xKigyoCd))
		ShainCd    = Trim(CStr(xShainCd))
		YMD        = Trim(CStr(xYMD))
	End Sub
	
	
	Function IsExistsTargetData()
	'************************************************************************
	'*  関数名		: Function IsExistsTargetData() 
	'*  機能概要	: 処理対処データが存在するかどうかチェック
	'*  引数		: 無し
	'*  戻り値		: True:対象データが存在する、False:対象データが存在しない
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		IsExistsTargetData = False
		xSql = ""
		xSql = xSql & "SELECT TOP 1 企業CD"
		xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "IsExistsTargetData(vbs_clsWEShiftDataKoushinF.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
				Exit Function
		End Select
		'処理対処データが存在する
		IsExistsTargetData = True
	End Function
	
	
	Function IsNotOverlapShift()
	'************************************************************************
	'*  関数名		: Function IsNotOverlapShift() 
	'*  機能概要	: シフトが重複していないかどうかチェック
	'*  引数		: 無し
	'*  戻り値		: True:シフトは重複していない、False:シフトが重複している
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		IsNotOverlapShift = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT 企業CD, 社員CD, 年月日, 出勤時間, 退勤時間"
		xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       企業CD, 社員CD, 年月日, 出勤時間"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG, SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "IsNotOverlapShift(vbs_clsWEShiftDataKoushinF.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				For xIdx = 0 To UBound(xTempTbl, 2)
					If xIdx > 0 Then
						'直前データと企業CD・社員CD・年月日が同じ場合、直前の退勤時間と今回の出勤時間がかぶっていないかチェック
						If (CStr(xTempTbl(0, xIdx-1)) = CStr(xTempTbl(0, xIdx))) And (CStr(xTempTbl(1, xIdx-1)) = CStr(xTempTbl(1, xIdx))) And (CStr(xTempTbl(2, xIdx-1)) = CStr(xTempTbl(2, xIdx))) Then
							If CStr(xTempTbl(4, xIdx-1)) > CStr(xTempTbl(3, xIdx)) Then
								'シフト重複エラー
								Exit Function
							End If
						End If
					End If
				Next
		End Select
		'シフトは重複していない
		IsNotOverlapShift = True
	End Function
	
	
	Function GetKigyoList(ByRef rKigyoList)
	'************************************************************************
	'*  関数名		: Function GetKigyoList() 
	'*  機能概要	: 処理対象企業のリストを取得
	'*  引数		: rKigyoList : (OUT)企業CD配列
	'*  戻り値		: True:処理成功、False:処理失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		GetKigyoList = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       企業CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG, SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "GetKigyoList(vbs_clsWEShiftDataKoushinF.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				Redim rKigyoList(xTempCnt-1)
				For xIdx = 0 To xTempCnt-1
					rKigyoList(xIdx) = cfKintaiCommon_CStr(xTempTbl(0, xIdx))
				Next
		End Select
		'正常終了
		GetKigyoList = True
	End Function
	
	
	Function GetShainList(xKigyoCd, ByRef rShainList)
	'************************************************************************
	'*  関数名		: Function GetShainList() 
	'*  機能概要	: 処理対象社員のリストを取得
	'*  引数		: xKigyoCd   : 企業CD
	'*				: rShainList : (OUT)社員CD配列
	'*  戻り値		: True:処理成功、False:処理失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		GetShainList = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & xKigyoCd
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG, SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "GetShainList(vbs_clsWEShiftDataKoushinF.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				Redim rShainList(xTempCnt-1)
				For xIdx = 0 To xTempCnt-1
					rShainList(xIdx) = cfKintaiCommon_CStr(xTempTbl(0, xIdx))
				Next
		End Select
		'正常終了
		GetShainList = True
	End Function
	
	
	Function GetYMDList(xKigyoCd, xShainCd, ByRef rYMDList)
	'************************************************************************
	'*  関数名		: Function GetYMDList() 
	'*  機能概要	: 処理対象年月日のリストを取得
	'*  引数		: xKigyoCd : 企業CD
	'*				: xShainCd : 社員CD
	'*				: rYMDList : (OUT)年月日配列
	'*  戻り値		: True:処理成功、False:処理失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		GetYMDList = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日"
		'xSql = xSql & "     , CASE WHEN M_祝祭日.年月日 Is Null THEN 0 ELSE 1 END"
		xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_祝祭日"
		xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = M_祝祭日.年月日"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & xKigyoCd
		xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & xShainCd
		xSql = xSql & " ORDER BY"
		xSql = xSql & "        WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG, SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "GetYMDList(vbs_clsWEShiftDataKoushinF.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				Redim rYMDList(xTempCnt-1)
				For xIdx = 0 To xTempCnt-1
					rYMDList(xIdx) = cfKintaiCommon_CStr(xTempTbl(0, xIdx))
				Next
		End Select
		'正常終了
		GetYMDList = True
	End Function
	
	
	
	
	
	Function GetCommonWhereSql()
	'************************************************************************
	'*  関数名		: Function GetCommonWhereSql() 
	'*  機能概要	: 共通のWHERE句を生成
	'*  引数		: 無し
	'*  戻り値		: WHERE句
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
	On Error Resume Next
		xSql = ""
		xSql = xSql & " WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & SessionId & "'"
		xSql = xSql & " AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & CreateDate & "'"
		If KigyoCd <> "" Then
			xSql = xSql & " AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = " & KigyoCd
		End If
		If ShainCd <> "" Then
			xSql = xSql & " AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = " & ShainCd
		End If
		If YMD <> "" Then
			xSql = xSql & " AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = '" & YMD & "'"
		End If
		xSql = xSql & " AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
		GetCommonWhereSql = xSql
	End Function
	
End Class


%>
