<!-- default_vbs.asp -->

<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'処理モード
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
	
	'【クッキー保存値】
	Dim apintMaxCount       '--表示件数
	Dim apintOrder          '--表示順
	Dim apintUnit           '--発注分類設定単位
	Dim apintFood           '--取扱食材
	Dim apintRange          '--食材コード検索方法指定
	Dim apintStatus         '--登録状況
	Dim apintUnapproved     '--企業未承認
	
	'■変数宣言(セレクト・レイヤ向け
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日	
	Dim apstrStartUpDateTime		'画面起動時の現在日時	
	Dim apblnGyomuShowFlg           '登録状況表示ﾌﾗｸﾞ(T/F)
	
	'--色設定画面表示用
	Dim ColorCnt
	Dim ColorTbl()
	
	'--OBメンテ区分
	Dim apOBMente
	apOBMente = 1	

Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	'-- 画面起動時の現在日時をセット
	apstrStartUpDateTime = cfSetDatetime()
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
	    '表示タイトル設定
		'Select Case apintDefault_ShoriMode
            'Case P_CON_SHORI_MODE_MEISAI
		        apstrTitle = "オーダーブックマスタ"
	        'Case P_CON_SHORI_MODE_COPY
		    '    apstrTitle = "オーダーブックマスタ（複写登録）"
        'End Select
        apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO,apstrLogName, apblnConst_DebugMode)

		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If

	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function


'************************************************************************
'*  関数名      : Function asGetColor
'*  機能概要    : 色項目を取得
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
function asGetColor(ByRef rColorCnt, ByRef rColorTbl)

    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "   色ID "
    xSql = xSql & " , 色コード"
    xSql = xSql & " FROM MNT_OB色設定"
	
    Call cfMkArraySearchData_Param(xSql, xParameterList, rColorCnt, rColorTbl, "asGetColor(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	
    Set xParameterList = Nothing
	
End Function
%>

<%
Function afOrderBookCheck3(vKigyo)
'************************************************************************
'*  関数名      : Sub afOrderBookCheck3(vKigyo)
'*  機能概要    : ｵｰﾀﾞｰﾌﾞｯｸ制御
'*  引数        : vKigyo:企業CD
'*  戻り値      : true:成功 false:失敗
'*  備考        : ﾛｸﾞｲﾝﾕｰｻﾞが仕入先の場合
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTable()       
    
    Set xParameterList = New ParameterList
   
	xSql = ""	
	xSql = xSql & " SELECT OBﾒﾝﾃ区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND 仕入先CD = ?"
	Call xParameterList.AddNumeric(vKigyo, 8, 0)		        '企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'仕入先CD…Numeric(4, 0)		
	
	'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afOrderBookCheck2(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
	Case SQL_DATA_NONE	    
        apOBMente = 0	
	Case Else
		'SQL_SUCCESS
		apOBMente = CInt(xTable(0,0))
	End Select
	
	Set xParameterList = Nothing
End Function
%>


