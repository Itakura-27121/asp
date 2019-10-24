<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

	
	'■変数宣言
	Dim apstrZenGatsudo				'月度-1ヶ月　基点日取得時に使用
	Dim apintBunseki				'分析金額
	
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.8.5  新規作成 by 森川
'*              : Rev 14.2.24 総売/純売空入力可能対応 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------
	aplngSelTenpo = 0 '検索条件部・店舗Index初期値
	
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg, apintKessanMonth, apstrWStartDate, apintWStartDay, apintNendoFlg)) Then
		Exit Sub
	End If
	
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	
	apstrZenGatsudo = Datepart("yyyy",Dateadd("m",-1,apstrGatsudo)) & "/" & right("0" & Datepart("m",Dateadd("m",-1,apstrGatsudo)),2)
	Call csGetGetudoDate(apstrZenGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_TENPO_NONE
		Exit Sub
	End If

	
	'売上基本マスタの存在チェック
	If afChkUriagekihon(apintBunseki) = False then
		Exit sub
	End If
	
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_TENPO_NONE
		Exit Sub
	End If

End Sub

function afChkUriagekihon(ByRef apintBunseki)
'************************************************************************
'*  関数名　　: function afChkUriagekihon() 
'*  機能概要　: 売上基本マスタの分析金額を取得(存在チェックを兼ねる）
'*  引数　　　: apintBunseki:(0:総売上（税込） 1:総売上（税抜） 2:純売上（税込） 3:純売上（税抜）)
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : Rev 13.8.5 新規作成 by 森川
'************************************************************************
    Dim xSql				'SQL文

	afChkUriagekihon = false
	
	'売上基本マスタからデータ取得
	xSql = "SELECT M.分析金額"
	xSql = xSql & " FROM M_売上基本 AS M WITH (NOLOCK)"
	xSql = xSql & " WHERE M.企業CD = " & Session("wk_ComCD")
			 
	select case cfGetSearchData(xSql,apintBunseki,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afChkUriagekihon(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrLogName)
		apintDefault_ErrCd = P_CON_ERR_CODE_URIAGE_FAILED
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		apintDefault_ErrCd = P_CON_ERR_CODE_URIAGE_NONE
		exit function
	end select
	
	afChkUriagekihon = true
	
End function

Sub asInitialize_Koushin()
'************************************************************************
'*  関数名      : Sub asInitialize_Koushin()
'*  機能概要    : 更新後画面の初期処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	Dim xInt '配列インデックス用
	
	
	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------
	apstrStartMode = Trim(CStr(Request("hidStartMode_2")))
	aplngTenpoCd = Trim(CStr(Request("hidTenpoCD")))
	aplngSelTenpo = Trim(CStr(Request("hidTenpoIdx")))
	aplngEndofMonth = Trim(Request("hidEndofMonth"))
	apintBunseki = Cint(Request("hidBunseki"))
	apstrGatsudo = Trim(Request("hidTaisyoYM"))		'検索条件部・対象年月
	apstrKitenDay = Trim(Request("hidKitenDay"))		'検索条件部・基点日
	
	xInt = 0
	ReDim apintChgFlg(aplngEndofMonth-1)
	For xIdx = 0 to aplngEndofMonth-1
		if Trim(Request("ChgFlg"&xIdx)) = 1 then
			apintChgFlg(xInt) = xIdx
			xInt = xInt+1
		End if
	Next
	ReDim Preserve apintChgFlg(xInt-1)
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg, apintKessanMonth, apstrWStartDate, apintWStartDay, apintNendoFlg)) Then
		Exit Sub
	End If
	
End Sub


Function afTourokuMain()
'************************************************************************
'*  関数名　　　: Function afTourokuMain()
'*  機能概要　　: データ更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************

	afTourokuMain = False
	
	'登録用変数にデータ格納
    Call asSetData()
    
    'トランザクション開始
	objConn.BeginTrans

    'A_日別売上F登録処理
    If Not afMergeA_HibetsuUriageF Then
		objConn.RollbackTrans
		Exit Function
    End If

	'コミット
    objConn.CommitTrans
    
	afTourokuMain = True

End Function

Sub asSetData()
'************************************************************************
'*  関数名　　　: asSetData
'*  機能概要　　: 登録用変数にデータ格納
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
    Dim xUpdateDateTime
    Dim xIdx
    
	xUpdateDateTime = cfSetdatetime()
	
	Redim apobjA_UriagejissekiNyuuryoku(UBound(apintChgFlg))
    For xIdx = 0 To UBound(apintChgFlg)
		'A_日別売上Fオブジェクト生成
		Set apobjA_UriagejissekiNyuuryoku(xIdx) = New A_UriagejissekiNyuuryoku
		
		'A_日別売上F
		With apobjA_UriagejissekiNyuuryoku(xIdx)
			.DataExistFlg		= Request.Form("DataExistFlg"&apintChgFlg(xIdx))		'データ存在ﾌﾗｸﾞ
			.KigyouCD			= aplngLogonKigyoCd										'企業CD
			.TenpoCD			= aplngTenpoCd											'店舗CD
			.Uriagebi			= Request.Form("Uriagebi"&apintChgFlg(xIdx))			'売上日
			.UriageNendo		= Request.Form("hidNendo")								'売上年度
			.WeekCode			= Request.Form("WeekCd"&apintChgFlg(xIdx))				'週CD
			.YoubiKbn			= Request.Form("YoubiKbn"&apintChgFlg(xIdx))			'曜日区分
			.HolidayKbn			= Request.Form("HolidayKbn"&apintChgFlg(xIdx))			'休日区分
			.SouUriage			= Request.Form("SouUriage"&apintChgFlg(xIdx))			'総売上
			.JunUriage			= Request.Form("HidJunUriage"&apintChgFlg(xIdx))		'純売上
			.Syouhizei			= Request.Form("HidSyouhizei"&apintChgFlg(xIdx))		'消費税
			.GroupNum			= Request.Form("GroupNumb"&apintChgFlg(xIdx))			'組数
			.KyakuNum			= Request.Form("KyakuNumb"&apintChgFlg(xIdx))			'客数
			.UserID				= Session("LogonID")
			.KoushinHiduke		= xUpdateDateTime
			.StandardTaxRate    = Request.Form("HidStandardTaxRate"&apintChgFlg(xIdx))	'消費税(標準税率分)
			.ReducedTaxRate     = Request.Form("HidReducedTaxRate"&apintChgFlg(xIdx))	'消費税(軽減税率分)
		End With 
	Next

End Sub

Function afIsExistData(ByRef xGetDataCnt,xKigyou,xTenpo,xDate)
'************************************************************************
'*  関数名　　: Function afIsExistData() 
'*  機能概要　: 日別売上Fのデータ存在チェック
'*  引数　　　: xGetDataCnt 取得データ件数
'*            : xDate       売上日
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴  : Rev 13.8.5 新規作成 by 森川
'************************************************************************
Dim xSql
Dim xArr()
Dim xParameterList

	afIsExistData = False
	
	Set xParameterList = New ParameterList
	
	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & "  売上日 FROM A_日別売上F "
	xSql = xSql & "WHERE " 
	xSql = xSql & "      企業CD = ? " 
		Call xParameterList.AddNumeric(xKigyou,8,0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "  AND 店舗CD = ? "  
		Call xParameterList.AddNumeric(xTenpo,4,0)	'店舗CD…Numeric(4, 0)
	xSql = xSql & "  AND 売上日 = ? "
		Call xParameterList.AddVarchar(xDate,10)	'売上日…Varchar(10)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql,xParameterList,xGetDataCnt,xArr, "afIsExistData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afIsExistData(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrLogName)
			Exit Function
	End Select

	Set xParameterList = Nothing
	
	afIsExistData = True
End Function

Function afMergeA_HibetsuUriageF()
'************************************************************************
'*  関数名　　　: Function afMergeA_HibetsuUriageF()
'*  機能概要　　: A_日別売上F　登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴    : Rev 13.8.5  新規作成 by 森川
'*              : Rev 14.2.24 総売/純売空入力可能対応 by tamura
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xData


    On Error Resume Next
    
    afMergeA_HibetsuUriageF = False
    
    For xIdx = 0 To UBound(apobjA_UriagejissekiNyuuryoku)
		
		'A_日別売上Fのデータ存在チェック
		If afIsExistData(xData, apobjA_UriagejissekiNyuuryoku(xIdx).KigyouCD, apobjA_UriagejissekiNyuuryoku(xIdx).TenpoCD, apobjA_UriagejissekiNyuuryoku(xIdx).Uriagebi) = False Then
			apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
			Exit Function
		End If
			
		If xData = 0 then
			if apobjA_UriagejissekiNyuuryoku(xIdx).JunUriage <> "" then
				xSql = ""
				xSql = xSql & "INSERT INTO A_日別売上F  (  "
				xSql = xSql & "        企業CD "
				xSql = xSql & "        , 店舗CD "
				xSql = xSql & "        , 売上日 "
				xSql = xSql & "        , 売上年度 "
				xSql = xSql & "        , 週CD "
				xSql = xSql & "        , 曜日区分 "
				xSql = xSql & "        , 休日区分 "
				xSql = xSql & "        , 総売上 "
				xSql = xSql & "        , 純売上 "
				xSql = xSql & "        , 消費税 "
				xSql = xSql & "        , 組数 "
				xSql = xSql & "        , 客数 "
				xSql = xSql & "        , ﾕｰｻﾞID "
				xSql = xSql & "        , 更新日付 "
				xSql = xSql & "        , 消費税_標準税率分 "
				xSql = xSql & "        , 消費税_軽減税率分 "
				xSql = xSql & ") VALUES (  "
				xSql = xSql & "			" & apobjA_UriagejissekiNyuuryoku(xIdx).KigyouCD & " "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).TenpoCD & " "
				xSql = xSql & "        , '" & apobjA_UriagejissekiNyuuryoku(xIdx).Uriagebi & "' "
				xSql = xSql & "        ,  " & apobjA_UriagejissekiNyuuryoku(xIdx).UriageNendo & " "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).WeekCode & " "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).YoubiKbn & " "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).HolidayKbn & " "
				If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then
					xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).SouUriage - apobjA_UriagejissekiNyuuryoku(xIdx).Syouhizei & " "
				Else
					xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).SouUriage & " "
				End If
				If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then
					xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).JunUriage - apobjA_UriagejissekiNyuuryoku(xIdx).Syouhizei & " "
				Else
					xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).JunUriage & " "
				End If
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).Syouhizei & " "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).GroupNum & " "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).KyakuNum & " "
				xSql = xSql & "        , '" & apobjA_UriagejissekiNyuuryoku(xIdx).UserID & "' "
				xSql = xSql & "        ,  '" & apobjA_UriagejissekiNyuuryoku(xIdx).KoushinHiduke & "' "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).StandardTaxRate & " "
				xSql = xSql & "        , " & apobjA_UriagejissekiNyuuryoku(xIdx).ReducedTaxRate & " "
				xSql = xSql & "); "
				
				objConn.execute xSql
			end if
		Else
			if apobjA_UriagejissekiNyuuryoku(xIdx).JunUriage = "" then
				xSql = ""
				xSql = xSql & "DELETE FROM A_日別売上F "
			else
				xSql = ""
				xSql = xSql & "UPDATE A_日別売上F "
				xSql = xSql & "SET "
				xSql = xSql & "    売上年度         =  " & apobjA_UriagejissekiNyuuryoku(xIdx).UriageNendo & " "
				xSql = xSql & "    , 週CD          = " & apobjA_UriagejissekiNyuuryoku(xIdx).WeekCode & " "
				xSql = xSql & "    , 曜日区分         = " & apobjA_UriagejissekiNyuuryoku(xIdx).YoubiKbn & " "
				xSql = xSql & "    , 休日区分         = " & apobjA_UriagejissekiNyuuryoku(xIdx).HolidayKbn & " "
				If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then
					xSql = xSql & "    , 総売上         = " & apobjA_UriagejissekiNyuuryoku(xIdx).SouUriage - apobjA_UriagejissekiNyuuryoku(xIdx).Syouhizei & " "
				Else
					xSql = xSql & "    , 総売上         = " & apobjA_UriagejissekiNyuuryoku(xIdx).SouUriage & " "
				End if
				If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then
					xSql = xSql & "    , 純売上         = " & apobjA_UriagejissekiNyuuryoku(xIdx).JunUriage - apobjA_UriagejissekiNyuuryoku(xIdx).Syouhizei & " "
				Else
					xSql = xSql & "    , 純売上         = " & apobjA_UriagejissekiNyuuryoku(xIdx).JunUriage & " "
				End if
				xSql = xSql & "    , 消費税         = " & apobjA_UriagejissekiNyuuryoku(xIdx).Syouhizei & " "
				xSql = xSql & "    , 組数         = " & apobjA_UriagejissekiNyuuryoku(xIdx).GroupNum & " "	
				xSql = xSql & "    , 客数         = " & apobjA_UriagejissekiNyuuryoku(xIdx).KyakuNum & " "
				xSql = xSql & "    , ﾕｰｻﾞID         = '" & apobjA_UriagejissekiNyuuryoku(xIdx).UserID & "' "	
				xSql = xSql & "    , 更新日付         = '" & apobjA_UriagejissekiNyuuryoku(xIdx).KoushinHiduke & "' "
				xSql = xSql & "    , 消費税_標準税率分  = " & apobjA_UriagejissekiNyuuryoku(xIdx).StandardTaxRate & " "
				xSql = xSql & "    , 消費税_軽減税率分  = " & apobjA_UriagejissekiNyuuryoku(xIdx).ReducedTaxRate & " "
			end if
			
			xSql = xSql & "WHERE "
			xSql = xSql & "         企業CD  = " & apobjA_UriagejissekiNyuuryoku(xIdx).KigyouCD & " "
			xSql = xSql & "        AND 店舗CD = " & apobjA_UriagejissekiNyuuryoku(xIdx).TenpoCD & " "
			xSql = xSql & "        AND 売上日 = '" & apobjA_UriagejissekiNyuuryoku(xIdx).Uriagebi & "' "
			
			objConn.execute xSql
		End If
		
		
		If err<>0 Then
		'エラー時
			Call csOutputLogTxt(err.number, "afMergeA_HibetsuUriageF(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrLogName)
			Exit Function
		End If
    Next
	
	
	afMergeA_HibetsuUriageF = True

End Function
%>
