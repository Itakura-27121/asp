<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrTenpoInit				'店舗選択値(検索レイヤー用)
	
	'セレクトボックス要素用配列
	Dim aparrMeisai_TenpoList()			'店舗リスト配列
	Dim apintMeisai_TenpoListCnt		'店舗リスト配列件数

	Dim aparrMeisai_BumonList()			'部門リスト配列
	Dim apintMeisai_BumonListCnt		'部門リスト配列件数

	Dim aparrMeisai_DaibunruiList()		'大分類リスト配列
	Dim apintMeisai_DaibunruiListCnt	'大分類リスト配列件数
	
	Dim aparrMeisai_ChubunruiList()		'中分類リスト配列
	Dim apintMeisai_ChubunruiListCnt	'中分類リスト配列件数
	
%>

<%
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai() 
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
On Error Resume Next
	
	'--------------------------------------------------
	' 前画面からの引継値を取得
	'--------------------------------------------------
	aplngLogonKigyoCd = CStr(Session("Wk_ComCd"))
	apstrLogonUserId	 = Session("LogonId")	
	
	'--------------------------------------------------
	' 初期表示画面初期処理
	'--------------------------------------------------
	Call asInitialize_Process
	
	If Cint(apintDefault_ErrCd) <> 0 Then Exit Sub

	'--------------------------------------------------
	' セレクトボックス用データの取得
	'--------------------------------------------------
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		apintDefault_ErrCd = SQL_NG
		Exit sub
	End If

	Call asCreate_SelectBox
	
	If Cint(apintDefault_ErrCd) <> 0 Then Exit Sub
	
	'-----------------------------------------------------------
	' 各リスト(共通部品)の存在チェック ⇒ レイヤーで使用
	'-----------------------------------------------------------
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPOKBN, apstrKitenDay, False) Then
		'店舗リストが存在しません
		apintDefault_ErrCd = P_CON_NO_EXIST_TENPO
		Exit Sub
	End If
	
	'部門リストの存在チェック
	If Not cfIsExsistBumonList(P_CON_FCKBN, aplngLogonKigyoCd, 0, apstrLogonUserId, P_CON_TENPOKBN, apstrKitenDay, False) Then
		'部門リストが存在しません
		apintDefault_ErrCd = P_CON_NO_EXIST_BUMON
		Exit Sub
	End If

	'大分類リストの存在チェック
	If Not cfIsExsistDaiBunruiList(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPOKBN, apstrKitenDay, False) Then
		'大分類リストが存在しません
		apintDefault_ErrCd = P_CON_NO_EXIST_DAIBUNRUI
		Exit Sub
	End If

	'中分類リストの存在チェック
	If Not cfIsExsistChuBunruiList(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPOKBN, apstrKitenDay, False) Then
		'中分類リストが存在しません
		apintDefault_ErrCd = P_CON_NO_EXIST_CHUBUNRUI
		Exit Sub
	End If

	'科目リストの存在チェック
	If Not afIsExistKamokuList() Then
		'科目リストが存在しません
		apintDefault_ErrCd = P_CON_NO_EXIST_KAMOKU
		Exit Sub
	End If
	
End Sub
%>

<%
Sub asInitialize_Process()
'************************************************************************
'*  関数名      : Sub asInitialize_Process() 
'*  機能概要    : 初期表示画面初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xDate
	Dim xShime
	Dim xFlg
	Dim xMonth
	Dim xEndDay
	Dim xParameterList

    'システム日付取得(yyyy/mm/dd)
	xDate = left(cfSetDatetime(),10)
	
	'--------------------------------------------------
	'　M_企業情報を取得する
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl,"asInitialize_Process(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			apintDefault_ErrCd = P_CON_NO_EXIST_KIGYO
			Exit Sub
	End Select

	'決算日を求める
	xShime = right("00" & xTempTbl(0,0),2)		'決算日
	xFlg = cint(xTempTbl(1,0))					'月度ﾌﾗｸﾞ
	
	'月度を取得
	Call csGetGetudo(xDate, xShime, xFlg, xMonth)

	'--------------------------------------------------
	'　基点日を取得する
	'--------------------------------------------------
	Call csGetGetudoDate(xDate ,xShime ,xFlg ,apstrKitenDay ,xEndDay)
	
	'--------------------------------------------------
	'　店舗一覧をワークに登録
	'--------------------------------------------------
	If Not cfCheckSelectBoxMaster_Param(0, aplngLogonKigyoCd, apstrLogonUserId) Then
		apintDefault_ErrCd = P_CON_NO_EXIST_TENPO
		Exit Sub	
	End If

End Sub
%>

<%
Sub asCreate_SelectBox()
'************************************************************************
'*  関数名      : Sub asCreate_SelectBox() 
'*  機能概要    : セレクトボックス用データの取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xParameterList
	
	Set xParameterList = New ParameterList

	'--------------------------------------------------
	'　店舗セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = "SELECT "
	xSql = xSql & "  表示店舗CD"
	xSql = xSql & " ,表示名称"
	xSql = xSql & " FROM MT_店舗選択表示"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "   AND 表示切替日 >= ?"
	Call xParameterList.AddVarchar(apstrKitenDay, 10)
	xSql = xSql & " ORDER BY 表示順"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_TenpoListCnt, xTempTbl,"asCreate_SelectBox(meisai_vbs.asp)",apstrLogName ,apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			apintDefault_ErrCd = P_CON_NO_EXIST_TENPO
			Exit Sub
	End Select
	
	'セレクトボックス用の配列に「全店舗」を追加
	Call asAddAllSelect("全店舗" ,xTempTbl ,aparrMeisai_TenpoList)
	apintMeisai_TenpoListCnt = CLng(apintMeisai_TenpoListCnt) + 1
	
	'パラメータのクリア
	xParameterList.Clear

	'--------------------------------------------------
	'　部門セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = "SELECT DISTINCT "
	xSql = xSql & "  M_部門.部門CD "
	xSql = xSql & " ,'(' + CAST(M_部門.部門CD AS VARCHAR)  + ') ' + M_部門.部門名称 AS 部門名称"
	xSql = xSql & " FROM M_部門 "

	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "              SELECT "
	xSql = xSql & "                     表示企業CD "
	xSql = xSql & "                    ,表示店舗CD "
	xSql = xSql & "                FROM MT_店舗選択表示 "
	xSql = xSql & "               WHERE ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "                 AND 表示切替日 >= ?"
	Call xParameterList.AddVarchar(apstrKitenDay, 10)
	xSql = xSql & "            GROUP BY "
	xSql = xSql & "                     表示企業CD"
	xSql = xSql & "                    ,表示店舗CD"
	xSql = xSql & "            ) WK_表示店舗 "

	xSql = xSql & " ON     M_部門.企業CD = WK_表示店舗.表示企業CD "
	xSql = xSql & "    AND M_部門.店舗CD = WK_表示店舗.表示店舗CD "

	xSql = xSql & " WHERE M_部門.終了日付 >= ?"
	Call xParameterList.AddVarchar(apstrKitenDay, 10)
	xSql = xSql & " ORDER BY M_部門.部門CD "
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_BumonListCnt, aparrMeisai_BumonList,"asCreate_SelectBox(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			apintDefault_ErrCd = P_CON_NO_EXIST_BUMON
			Exit Sub
	End Select
	
	'パラメータのクリア
	xParameterList.Clear

	'--------------------------------------------------
	'　食材大分類セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = "SELECT "
	xSql = xSql & "  M_大分類.大分類CD "
	xSql = xSql & " ,M_大分類.大分類名称 "
	xSql = xSql & "  FROM M_大分類 "
	xSql = xSql & " WHERE M_大分類.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " ORDER BY M_大分類.大分類CD "
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_DaibunruiListCnt, aparrMeisai_DaibunruiList,"asCreate_SelectBox(meisai_vbs.asp)",SESSION("PROCID"),apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			apintDefault_ErrCd = P_CON_NO_EXIST_DAIBUNRUI
			Exit Sub
	End Select
	
	'パラメータのクリア
	xParameterList.Clear

	'--------------------------------------------------
	'　食材中分類セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = "SELECT "
	xSql = xSql & "  M_中分類.中分類CD "
	xSql = xSql & " ,M_中分類.中分類名称 "
	xSql = xSql & "  FROM M_中分類 "
	xSql = xSql & " WHERE M_中分類.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " ORDER BY M_中分類.中分類CD "
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_ChubunruiListCnt, xTempTbl,"（asCreate_SelectBox(meisai_vbs.asp)）",apstrLogName,apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			apintDefault_ErrCd = P_CON_NO_EXIST_CHUBUNRUI
			Exit Sub
	End Select
	
	'セレクトボックス用の配列に「全中分類」を追加
	Call asAddAllSelect("全中分類" ,xTempTbl ,aparrMeisai_ChubunruiList)
	apintMeisai_ChubunruiListCnt = CLng(apintMeisai_ChubunruiListCnt) + 1
	
	'パラメータのクリア
	xParameterList.Clear

	'--------------------------------------------------
	'　科目セレクトデータの取得
	'--------------------------------------------------
	xSql = ""
	xSql = "SELECT "
	xSql = xSql & "  M_科目.科目CD "
	xSql = xSql & " ,M_科目.科目名称 "
	xSql = xSql & "  FROM M_科目 "
	xSql = xSql & " WHERE M_科目.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "   AND M_科目.集計区分 = 0 "
	xSql = xSql & " ORDER BY M_科目.科目CD"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_KamokuListCnt, aparrMeisai_KamokuList,"asCreate_SelectBox(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			apintDefault_ErrCd = P_CON_NO_EXIST_KAMOKU
			Exit Sub
	End Select

End Sub
%>

<%
Sub asAddAllSelect(vAddData, vInData(), ByRef vOutData())
'************************************************************************
'*  関数名      : Sub asAddAllSelect() 
'*  機能概要    : セレクトボックス用の配列に「全○○」を追加
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xIdx
	
	Erase vOutData
	
	Redim vOutData(1, CLng(Ubound(vInData, 2)) + 1)
	vOutData(0 ,0) = 0
	vOutData(1 ,0) = vAddData
	
	
	'配列のコピー
	For xIdx = 0 To Ubound(vInData, 2)
		vOutData(0 ,xIdx + 1) = vInData(0 ,xIdx)
		vOutData(1 ,xIdx + 1) = vInData(1 ,xIdx)
	Next

End Sub
%>

<%
Function afIsExistKamokuList()
'************************************************************************
'*  関数名		: Function afIsExistKamokuList()
'*  機能概要	: 科目リストデータの存在チェック
'*  引数		: 
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList

	afIsExistKamokuList = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_科目.*"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & " WHERE M_科目.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "   AND M_科目.集計区分 = 0"
	
	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistKamokuList(meisai_vbs.asp)" ,apstrLogName ,apblnConst_DebugMode)
		Case SQL_DATA_NONE ,SQL_NG
			Exit Function
		Case SQL_SUCCESS
			afIsExistKamokuList = True
	End Select
	
End Function
%>
