<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列		
	Dim apstrGyotaiInit                 '業態名称選択値
	Dim apstrTenpoInit                  '店舗名選択値
%>

<%
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai() 
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************


On Error Resume Next
	
		'決算日＆月度ﾌﾗｸﾞを取得
		If Not(afGetKessanDayGatsudoFlg(apstrKessanD, apintGetudoFlg)) Then
			apintDefault_ErrCd = 1
			Exit Sub
		End If
	
		'閉店の基点日を取得
		Call csGetGetudo(cfSetDatetime, apstrKessanD, apintGetudoFlg, apstrDefMonth)
		Call csGetGetudoDate(apstrDefMonth,apstrKessanD,apintGetudoFlg,apstrKiten,apstrDateGetsudoTo)
	
		'店舗一覧をワークに登録
		If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
			apintDefault_ErrCd = SQL_NG
			Exit Sub	
		End If

		'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
		If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
			'店舗リストが存在しません
			apintDefault_ErrCd = 2
			Exit Sub
		End If
	
		If Not cfIsExsistGyotaiList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
			'業態リストが存在しません
			apintDefault_ErrCd = 3
			Exit Sub
		End If
		
		if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then
			'半製品レシピ管理区分取得
			if afGetHanseihinKanriKbn() = false then
				Exit Sub
			end if
		end if

End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function

function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xSql					'SQL文字列
	Dim xKensu	    			'件数
	Dim xData()					'決算ﾃﾞｰﾀ
	Dim xParameterList
    Dim xTemp
    Dim xCol
    Dim xNendoFlg               '年度ﾌﾗｸﾞ
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	Set xParameterList = New ParameterList
	
	'決算月・決算日を抽出
	xSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
		   " From M_企業 WITH(NOLOCK) LEFT JOIN M_企業修正 WITH(NOLOCK) " & _
	       " ON M_企業.企業CD=M_企業修正.企業CD " & _
	       " Where M_企業.企業CD=?" 
	       Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xKensu, xData, "afGetHiduke(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)	
	case SQL_NG
	'ｴﾗｰ
		apintDefault_ErrCd = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintDefault_ErrCd = 1
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	apstrKessanD = right("00" & xData(1,0),2) '決算日
	apstrKessanM = right("00" & xData(0,0),2) '決算月
	xNendoFlg    = xData(2,0)	'年度ﾌﾗｸﾞ
	apintGetudoFlg = xData(3,0)	'月度ﾌﾗｸﾞ

	'月度を検索
	call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,apstrGetudo)
	'年度を検索
	apstrNendo = cfGetTaisyoNendo(apstrGetudo,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)
	
	'初期表示日付を算出
'	if apintKbn = "1" then
'		xCol = 4
'	else
		xCol = 5
'	end if
	
	if xData(xCol,0)="" or isNull(xData(xCol,0)) then
		xTemp = 0
	else
		xTemp = xData(xCol,0)
	end if
	apstrDefDay = Format(DateAdd("d",-1*cint(xTemp),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,apintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,xNendoFlg,apintGetudoFlg)

	afGetHiduke = true

End function
%>

<%
Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	
	'フェーズフラグ取得
	apintPhase = cfRequestToCInt("hidPhase",0)

end sub

function afGetHanseihinKanriKbn()
'************************************************************************
'*  関数名      : function afGetHanseihinKanriKbn() 
'*  機能概要    : 半製品レシピ管理区分取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
	
	afGetHanseihinKanriKbn = False

	on error resume next

	Set xParameterList = New ParameterList

	xSql = " SELECT isnull(半製品レシピ管理区分,0) "
	xSql = xSql & " FROM M_企業修正 "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
	
	'SQL実行
	select case cfGetSearchData_Param(xSql, xParameterList, apintHanseihinKanriKbn,"afGetHanseihinKanriKbn(meisai_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	case SQL_NG
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_SUCCESS
	
	end select
	
	afGetHanseihinKanriKbn = true

End function
%>