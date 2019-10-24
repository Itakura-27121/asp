<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	
	Dim apintMaxCount		'データ表示件数
	Dim aplngRcdNumber		'データレコード位置
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'【tmf080】前画面からの引継値を取得
	'--------------------------------------------------
	'表示件数
	apintMaxCount	= cfRequestToCInt("sel_MaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngRcdNumber	= 0
		
End Sub
%>

