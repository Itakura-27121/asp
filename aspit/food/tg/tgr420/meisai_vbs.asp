<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'■変数宣言

'セレクトボックス要素用配列
Dim aparrMeisai_KigyoList()		'企業リスト配列
Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apintTenpoKbn				'店舗区分(0:店舗ログイン,1:本部ログイン)

Dim apblnBumonFlg				'部門存在フラグ
Dim apblnChubunruiFlg			'中分類存在フラグ
Dim apblnHaikiLossMngFlg		'廃棄ロス管理フラグ

Dim apintTenpoIndex				'店舗CDの表示順(店舗ログイン時のみ使用)

Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrKitenDay				'基点日
Dim apstrGetudo					'月度
Dim apstrEndDay					'月度終了日

Dim apstrKessanD		        '決算日
Dim apintGetudoFlg		        '月度フラグ

Dim apstrZaikoShimeYM		    '在庫締め年月
Dim apstrZaikoShimeYM_third		'在庫締め年月の三か月後
Dim apstrZaikoShimeYM_third_F	'在庫締め年月の三か月後の月度開始日


Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai() 
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'************************************************************************
	
	'--------------------------------------------------
	'初期処理
	'--------------------------------------------------	
	aplngTenpoCd = Session("wk_BrcCD")
	
	If Trim(Session("Wk_ComType")) = CON_TENPO Then
		'店舗
		apintTenpoKbn = 0
		'店舗CDの表示順を取得
		apintTenpoIndex = cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, False)
	Else
		'本部
		apintTenpoKbn = 1
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if Not (afGetHiduke) then
		'「企業マスタより決算月・決算日を取得できませんでした」
		apintDefault_ErrCd = 5
		Exit Sub
	end if
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'--------------------------------------------------
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	'--------------------------------------------------
	'企業
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, False) Then
		'企業リストが存在しません"
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'店舗
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, False) Then
		'店舗リストが存在しません
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	
	'仕入先
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		'仕入先リストが存在しません
		apintDefault_ErrCd = 3
		Exit Sub
	End If

	
	'大分類
	If Not cfIsExsistDaiBunruiList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, False) Then
		'大分類リストが存在しません
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'部門
	If Not cfIsExsistBumonList(apintFcMode, aplngLogonKigyoCd, 0, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, False) Then
		'データなし
		apblnBumonFlg = False
	Else
		'データあり
		apblnBumonFlg = True
	End if
	
	'中分類
	If Not cfIsExsistChuBunruiList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, False) Then
		'データなし
		apblnChubunruiFlg = False
	Else
		'データあり
		apblnChubunruiFlg = True
	End if
	
	'--------------------------------------------------
	'廃棄ロス管理フラグ取得
	'--------------------------------------------------
	Call afGetShowHaikiJyokenFlg(apblnHaikiLossMngFlg)
	
	
End Sub


function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 佐藤
'************************************************************************
Dim xSql		'SQL文字列

Dim xParameterList
Dim xTempCnt
Dim xTempTbl()
	
	
	afGetHiduke = false
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(), 10)
	
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHiduke(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		
		'当月度を検索
		call csGetGetudo(apstrSysDate, xTempTbl(0,0), xTempTbl(1,0), apstrGetudo)	'月度取得
		apstrGetudo = left(dateadd("m", -1, apstrGetudo & "/01"), 7)
		call csGetGetudoDate(apstrGetudo, xTempTbl(0,0), xTempTbl(1,0), apstrKitenDay, apstrEndDay) '月度開始日・月度終了日取得
		
		apstrKessanD = xTempTbl(0,0)
		apintGetudoFlg = xTempTbl(1,0)
		afGetHiduke = True
	End Select
	
	
	Set xParameterList = Nothing
	
End function


Function afGetShowHaikiJyokenFlg(ByRef rblnHaikiLossMngFlg)
'************************************************************************
'*  関数名      : Function afGetShowHaikiJyokenFlg
'*  機能概要    : 廃棄ロス管理フラグを取得
'*  引数        : ByRef rblnHaikiLossMngFlg : 廃棄ロス管理フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応 新規作成  by 吉村
'*  更新履歴    : Rev 14.11.7  入力チェック用に締年月の取得を追加  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xCnt
	Dim xTempDate
	
	afGetShowHaikiJyokenFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & "  [廃棄ロス管理フラグ]"
	xSql = xSql & " ,[締年月]"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt,xTemp, "afGetShowHaikiJyokenFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rblnHaikiLossMngFlg = False
		afGetShowHaikiJyokenFlg = True
	Case Else
		'SQL_SUCCESS
		rblnHaikiLossMngFlg = (cfTryCInt(xTemp(0,0), 0) = 1)
		apstrZaikoShimeYM = left(xTemp(1,0),4) & "年" & cint(right(xTemp(1,0),2)) & "月"
		apstrZaikoShimeYM_third = Left(cfFormatDateYMD(DateAdd("m", 3, xTemp(1,0) & "/01")), 7)
		call csGetGetudoDate(apstrZaikoShimeYM_third, apstrKessanD, apintGetudoFlg, apstrZaikoShimeYM_third_F, xTempDate) '月度開始日・月度終了日取得

		afGetShowHaikiJyokenFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function
%>
