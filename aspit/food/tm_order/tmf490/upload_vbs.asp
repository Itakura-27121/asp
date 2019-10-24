<!-- upload_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
Sub asInitialize_Upload()
'************************************************************************
'*  関数名      : Function asInitialize_Upload()
'*  機能概要    : アップロード画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------	
		
	'--------------------------------------------------
	' ダウンロードファイル表示設定データの取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_ｺﾝﾄﾛｰﾙ].[ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ]"
	xSql = xSql & " FROM  [M_ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " WHERE [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Upload(upload_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG	
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
		If apblnConst_DebugMode Then
			'[L_ﾛｸﾞ]にログデータを登録してみる（パラメータ化クエリ対応版）
			Call csInsLog_Param(0, xSql, xParameterList, xTempCnt)
		End If
		
		'セッション変数にデータセット
		Session("UploadFileSavePath")   = xTempTbl(0,0)
		Session("UploadFileName")       = "M_Ksyokuzai"
	End Select
	Set xParameterList = Nothing
	
End Sub
%>