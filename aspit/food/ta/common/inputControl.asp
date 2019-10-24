<!-- inputControl.asp Rev 11.7.5 -->
<%
Function cfIsInputControl(xKigyoCd,xStrDate,xDBFlg)
'************************************************************************
'*  関数名　　: Function cfIsInputControl() 
'*  機能概要　: 入力制御の有無取得
'*  引数　　　: xKigyoCd : 企業CD
'*  　　　　　: xStrDate : 売上日
'*  　　　　　: xDBFlg   : DB接続ﾌﾗｸﾞ  True=データベース接続解除あり, False=なし
'*  戻り値　　: True:制御あり,False:制御なし
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSql
  Dim xArrData()
  Dim xIntCnt
  Dim xStrTempTime
  
  cfIsInputControl = False
  	
	xStrSql = ""
	xStrSql = xStrSql & "SELECT 入力制御区分"
	xStrSql = xStrSql & "     , 入力制御日数"
	xStrSql = xStrSql & "     , IsNull(入力可能時刻, '00:00')"
	xStrSql = xStrSql & "  FROM M_企業修正"
	xStrSql = xStrSql & " WHERE 企業CD = " & xKigyoCd
	
	Select Case cfMkArraySearchData(xStrSql, xIntCnt, xArrData, xDBFlg)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "cfIsInputControl(inputControl.asp):" & Err.Description & "【SQL】" & xStrSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し時、処理無し
		Case SQL_SUCCESS
  		'入力制御設定があり、制御されるべき場合は入力可能としない
			If (CInt(xArrData(0, 0)) = 1) Then
				xStrTempTime = Format(DateAdd("d", CInt(xArrData(1,0)), xStrDate),"YYYY/MM/DD") & " " & xArrData(2,0)
				If xStrTempTime  < Left(cfSetdatetime(),16) Then
					cfIsInputControl = True
					Exit Function
				End If
			End If
	End Select
	
End Function
%>