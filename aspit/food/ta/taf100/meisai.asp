<!-- Rev 20.1.20 meisai.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: meisai.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*  		    : Rev 15.2.17 売上入力改修 営業コメント入力機能追加 by 田中
'*  		    :             営業コメント用明細列追加apstrOX(7)→apstrOX(8)
'*              : Rev 18.6.13 予算が表示されない不具合を修正(help-2681) by 末永    
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
'■定数宣言
const P_CON_MENU_NIPPOU_COMMENT   	= "営業日報入力"
const P_CON_MENU_NIPPOU				= "売上日報入力"
const P_CON_MENU_ZIKANBETSU			= "売上時間別入力"
const P_CON_MENU_MENUBETU			= "売上メニュー別入力"
const P_CON_MENU_KYAKUSOUBETU		= "売上客層別入力"
const P_CON_MENU_NEWARIBIKIMEISAI	= "売上値割引明細入力"
const P_CON_MENU_SHIHARAIMEISAI		= "売上支払明細入力"

const P_CON_URL_NIPPOU_COMMENT   	= "../../ta/tafb30/default.asp"	'--- 営業コメント入力
const P_CON_URL_NIPPOU				= "../../ta/taf110/default.asp"	'--- 売上日報入力
const P_CON_URL_ZIKANBETSU			= "../../ta/taf120/default.asp"	'--- 売上時間別入力
const P_CON_URL_MENUBETU			= "../../ta/taf130/default.asp"	'--- 売上メニュー別入力
const P_CON_URL_KYAKUSOUBETU		= "../../ta/taf140/default.asp"	'--- 売上客層別入力
const P_CON_URL_NEWARIBIKIMEISAI	= "../../ta/taf840/default.asp"	'--- 売上値割引明細入力
const P_CON_URL_SHIHARAIMEISAI		= "../../ta/taf840/default.asp"	'--- 売上支払明細入力

'■変数宣言
Dim apintError
Dim agstrDate					'対象日
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO

Dim apvalTblData()				'検索結果データ
Dim apvalTblCnt					'検索結果データ
Dim apvalNotData()				'検索結果データ
Dim apvalNotCnt					'検索結果データ

Dim apintTenpoCnt

Dim apstrOX(8)
Dim apstrYYYYMM                  '引継ぎ年月
Dim YosanKyaku
Dim JissekiKyaku
Dim YosanKin
Dim JissekiKin
Dim Hiritu

Dim apstrDateY
Dim apstrDateM
Dim apstrDateD
Dim apstrDateDayNm

Dim apstrSelTenpoNm			'--- 選択店舗名称
Dim apstrSelTenpoTxt		'--- 選択店舗CD(ｶﾝﾏ区切り)
Dim apstrSelTenpoArr()		'--- 選択店舗CD(配列)
Dim apstrSelKigyoTenpoTxt	'--- 選択店舗CD(企業CD + 店舗CD  ver ｶﾝﾏ区切り)

Dim apstrNippouComment		'営業コメント遷移判断
Dim apstrNippou				'日報遷移判断
Dim apstrJikanbetu			'時間別遷移判断
Dim apstrMenubetu			'メニュー別遷移判断
Dim apstrKyakusoubetu		'客層別遷移判断
Dim apstrNewaribikimeisai	'値引明細遷移判断


sub csMain_Meisai()
'************************************************************************
'*  関数名　　	: sub csMain_Meisai() 
'*  機能概要　	: 明細部の処理
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*  		    : Rev 15.2.17 売上入力改修 営業コメント入力機能追加 by 田中
'*  		    :             営業コメント画面遷移機能追加(TAFB30)
'************************************************************************
Dim apintIdx
Dim apblnAuthority

    'ユーザ権限チェック
    apblnAuthority = afCheckAuthority()

	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If Not cfCheckUseFunction_t("TAFB30", False) Then	'営業コメント
		    apstrNippouComment = "1"
    Else
	        If Not apblnAuthority Then
		        apstrNippouComment = "1"    '権限なし
	        End If
	End if
	If Not cfCheckUseFunction_t("TAF110", False) Then	'日報
			apstrNippou = "1"
	End if
	If Not cfCheckUseFunction_t("TAF120", False) Then	'時間別
			apstrJikanbetu = "1"
	End if
	If Not cfCheckUseFunction_t("TAF130", False) Then	'メニュー別
			apstrMenubetu = "1"
	End if
	If Not cfCheckUseFunction_t("TAF140", False) Then	'客層別
			apstrKyakusoubetu = "1"
	End if
	If Not cfCheckUseFunction_t("TAF840", False) Then	'値割引明細/支払明細
			apstrNewaribikimeisai = "1"
	End if

	for apintIdx = 0 to 2
		select case apintIdx
			case 0
				'--- 引継データの格納
				 apintError = Getdate
				 apintError = afGetTenpoCd
			case 1
				'--- ファイルの検索
				 apintError =  Kensaku
			case 2
				'--- 合計の計算
				call Goukei

		end select

		select case apintError 
			case SQL_SUCCESS
			case SQL_DATA_NONE
				apintErrCd = 10
				Exit sub
			case else '--- SQL_NG
				apintErrCd = 99
				Exit sub
		end select	
	next

end sub
%>
<%
function Getdate
'************************************************************************
'*  関数名　　: function Getdate() 
'*  機能概要　: 検索条件格納処理
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:正常/SQL_NG:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'*  		  : Rev 15.2.17 売上入力改修 営業コメント入力機能追加 by 田中
'*  		  :             未来日の営業コメントを入力可とするため、
'*  		  :             システム日付比較で当日まで表示する機能を廃止
'************************************************************************
	Dim Sysdate
	Dim xtest
	
	Getdate = SQL_NG

	'--- データセット
	Sysdate = format(now,"yyyy/mm/dd")
	
	apintJyoken   = apintJyoken	
	apstrDateY	  = right("0000" & apstrYear ,4)
	apstrDateM	  = right("00"	 & apstrMonth,2)
	apstrDateD	  = right("00"	 & apstrDay	 ,2)

	'--- 検索条件「売上日」で本部の場合変数に0セット（後の店舗データ取得(afGetTenpoCd)のため
	if apintJyoken = "2" and apintKBN = "1" then
		apintTenpoCnt = 0			
	else
		apintTenpoCnt = apstrSelTenpo''request("selTenpo")
	end if
	
	if apintJyoken = "2" then '売上日
		agstrDate      = apstrDateY & "/" & apstrDateM & "/" & apstrDateD
		apstrDateDayNm = afGetWeekDay(agstrDate) 
						
	else	'店舗(3)
		
		'明細対象期間
		agstrDate   = apstrDateY & "/" & apstrDateM
		apstrYYYYMM = agstrDate & "/" & "01"
		call csGetGetudoDate(agstrDate,apstrKessanD,apintGetudoFlg,apstrDateF,apstrDateT)
		
		'システム日付との比較
		'if Sysdate <= apstrDateT then
		'	apstrDateT = Sysdate
		'end if
		agstrDate = apstrDateY & "/" & right(apstrDateF,5)
	end if
	Getdate  = SQL_SUCCESS
end function

function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function

Function afGetTenpoCd()
'************************************************************************
'*  関数名　　: Function afGetTenpoCd
'*  機能概要　: 引継店舗CDを取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:正常/SQL_NG:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
Dim xSql
Dim xCnt
Dim xTenpoCd
Dim xKigyoTenpo
Dim xIdx
	
	on error resume next
	afGetTenpoCd = SQL_NG

	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, apintTenpoCnt)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, apstrSelTenpoArr, false)
		Case SQL_NG
			afGetTenpoCd = SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoCd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			afGetTenpoCd = SQL_DATA_NONE
			Exit Function
	End Select

	'店舗CDのｶﾝﾏ区切り編集
	xTenpoCd = ""
	xKigyoTenpo = ""
	For xIdx = 0 To Ubound(apstrSelTenpoArr,2)
		If xIdx = 0 Then
			xTenpoCd    = xTenpoCd & Trim(apstrSelTenpoArr(1,xIdx))
			xKigyoTenpo = xKigyoTenpo & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("0000" & Trim(apstrSelTenpoArr(1,xIdx)),4)
		Else
			xTenpoCd    = xTenpoCd & "," & Trim(apstrSelTenpoArr(1,xIdx))
			xKigyoTenpo = xKigyoTenpo & "," & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("0000" & Trim(apstrSelTenpoArr(1,xIdx)),4)
		End If
	Next
	
	apstrSelTenpoTxt      = xTenpoCd	'店舗CD (ｶﾝﾏ区切り)
	apstrSelKigyoTenpoTxt = xKigyoTenpo	'企業CD + 店舗CD (ｶﾝﾏ区切り)
	
	afGetTenpoCd = SQL_SUCCESS

End Function

function Kensaku
'************************************************************************
'*  関数名　　: function Kensaku() 
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:正常/SQL_DATA_NONE:ﾃﾞｰﾀなし/SQL_NG:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
Dim apintUbound
Dim apintidx
Dim apintindex
Dim apintidx2
Dim apintYosan
Dim apintJiseki
Dim apintBound
Dim apstrDate
Dim apintTenpocd
Dim apintlen

Dim xSql
Dim xSelTenpoIdx
	
	if apintJyoken = "2" then  '検索条件"売上日"
	
		xSql ="SELECT '" & agstrDate & "' AS 売上日, MT_店舗選択表示.表示店舗CD, MT_店舗選択表示.表示名称,"
		xSql = xSql & " " & 0 & "," & 0 & "," & 0 & ", " & 0 & ",'" & 0.00 & "', MT_店舗選択表示.表示順"
		xSql = xSql & " FROM MT_店舗選択表示"
		xSql = xSql & " LEFT JOIN M_店舗詳細 ON MT_店舗選択表示.表示企業CD = M_店舗詳細.企業CD AND MT_店舗選択表示.表示店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正 ON MT_店舗選択表示.表示企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE MT_店舗選択表示.表示企業CD=" & aplngKigyoCd 
		xSql = xSql & " AND MT_店舗選択表示.表示店舗区分=0"  '店舗区分が「店舗」のみ
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrDateG_F & "'"			   
		xSql = xSql & " ORDER BY MT_店舗選択表示.表示店舗CD" 	

	else					 '検索条件"店舗"	

		xSql ="SELECT '" & agstrDate & "' AS 売上日, MT_店舗選択表示.表示店舗CD, MT_店舗選択表示.表示名称, "
		xSql = xSql & "" & 0 & "," & 0 & "," & 0 & "," & 0 & ",'" & 0.00 & "', MT_店舗選択表示.表示順 "
		xSql = xSql & " FROM MT_店舗選択表示" 
		xSql = xSql & " WHERE MT_店舗選択表示.表示企業CD=" & aplngKigyoCd 
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗区分=0"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗CD=" & apstrSelTenpoTxt
		
	end if
	'検索データの取得
	select case cfMkArraySearchData(xSql,apvalNotCnt,apvalNotData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "Kensaku(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		Kensaku = SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
	'検索データあり
		Kensaku = SQL_SUCCESS
		apintUbound = ubound(apvalNotData,2)
	end select	
	
	'SQL文作成
	xSql = afMakeSQL(apintUbound)
	
	apstrSelTenpoNm = apvalNotData(2,0)		'--- 店舗名称
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,apvalTblCnt,apvalTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "Kensaku(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Kensaku = SQL_NG
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		
		if apintJyoken = 2 then  '検索条件"売上日"
			redim preserve apvalTblData(8,apintUbound)
			for apintidx = 0 to apintUbound
				for apintindex = 0 to 8
					apvalTblData(apintindex,apintidx) = apvalNotData(apintindex,apintidx)
				next 
			next
		else					 '検索条件"店舗"
			redim preserve apvalTblData(8,1)
			for apintindex = 0 to 8
				apvalTblData(apintindex,0) = apvalNotData(apintindex,0)
			next			
		end if
		Kensaku = SQL_SUCCESS
		
	case SQL_SUCCESS
	'検索データあり
		if apintJyoken = 2 then  '検索条件"売上日"-------------------------------
			for apintindex = 0 to ubound(apvalNotData,2)
				for apintidx = 0 to ubound(apvalTblData,2)
					if clng(apvalTblData(1,apintidx)) = clng(apvalNotData(1,apintindex)) then '店舗CDで判断
						if apvalTblData(2,apintidx) = 1 then
							for apintidx2 = 5 to 6		'日別売上格納
								apvalNotData(apintidx2,apintindex) = apvalTblData(apintidx2,apintidx)
							next
						else
							for apintidx2 = 3 to 4		'日別売上予算格納
								apvalNotData(apintidx2,apintindex) = apvalTblData(apintidx2,apintidx)
							next
						end if
						apintYosan = apvalNotData(4,apintindex)
						apintJiseki = apvalNotData(6,apintindex)
						if ccur(apintYosan) <> 0 and ccur(apintJiseki) <> 0 then
							apvalNotData(7,apintindex) =  formatpercent(ccur(apintJiseki) / ccur(apintYosan),2) '予算比
							apintlen = len(apvalNotData(7,apintindex)) - 1
							apvalNotData(7,apintindex) = left(apvalNotData(7,apintindex),apintlen)
						else
							apvalNotData(7,apintindex) = "0.00"
						end if
					end if
				next
			next
			redim preserve apvalTblData(8,apintUbound)
			for apintidx = 0 to apintUbound
				for apintindex = 0 to 8
					apvalTblData(apintindex,apintidx) = apvalNotData(apintindex,apintidx)
				next		
			next
		else					'検索条件"店舗"----------------------------------
			apintTenpocd = apstrSelTenpoTxt ''Request("selTenpo")
			apstrDate = apvalTblData(0,0)
			xSelTenpoIdx = apvalNotData(8,0)
			for apintidx = 0 to ubound(apvalTblData,2)
				if apstrDate <> apvalTblData(0,apintidx) then
					apintBound = apintBound + 1
					apstrDate = apvalTblData(0,apintidx)
				end if
			next
''			redim preserve apvalNotData(7,apintBound)
			redim preserve apvalNotData(8,apintBound)
			apvalNotData(0,0) = apvalTblData(0,0)
			for apintidx = 0 to ubound(apvalNotData,2)
				for apintindex = 0 to 6
					apvalNotData(apintindex,apintidx) = 0
				next
				apvalNotData(7,apintidx) = "0.00"
				apvalNotData(8,apintidx) = 0				
			next
			apintidx = 0
			for apintindex = 0 to ubound(apvalNotData,2)
				apvalNotData(0,apintindex) = apvalTblData(0,apintidx)
				do until apvalTblData(0,apintidx) <> apvalNotData(0,apintindex)  '売上日で判断
					if apvalTblData(2,apintidx) = 1 then
						for apintidx2 = 5 to 6		'日別売上格納
							apvalNotData(apintidx2,apintindex) = apvalTblData(apintidx2,apintidx)
						next
					else
						for apintidx2 = 3 to 4		'日別売上予算格納
							apvalNotData(apintidx2,apintindex) = apvalTblData(apintidx2,apintidx)
						next
					end if
					apintYosan = apvalNotData(4,apintindex)
					apintJiseki = apvalNotData(6,apintindex)
					if ccur(apintYosan) <> 0 and ccur(apintJiseki) <> 0 then
						apvalNotData(7,apintindex) =  formatpercent(ccur(apintJiseki) / ccur(apintYosan),2)  '予算比
						apintlen = len(apvalNotData(7,apintindex)) - 1
						apvalNotData(7,apintindex) = left(apvalNotData(7,apintindex),apintlen)
					else
						apvalNotData(7,apintindex) = "0.00"
					end if
					apvalNotData(1,apintindex) = apintTenpocd
					apvalNotData(8,apintindex) = xSelTenpoIdx
					apintidx = apintidx + 1
					if apintidx > ubound(apvalTblData,2) then exit do
				loop
				'apintidx = 0
			next
			apintUbound = ubound(apvalNotData,2)
			redim preserve apvalTblData(8,apintUbound)
			for apintidx = 0 to apintUbound
				for apintindex = 0 to 8
					apvalTblData(apintindex,apintidx) = apvalNotData(apintindex,apintidx)
				next		
			next
		end if
		Kensaku = SQL_SUCCESS
		
	end select	
		
end function

function afMakeSQL(pUbound)
'************************************************************************
'*  関数名　　: function afMakeSQL()
'*  機能概要　: SQL文作成処理
'*  引数　　　: pUbound:配列apvalNotDataのｶｳﾝﾄ
'*  戻り値　　: afMakeSQL:SQL文
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'*              : Rev 18.6.13 予算が表示されない不具合を修正(help-2681) by 末永
'************************************************************************
Dim apintIndex
Dim apintZero
Dim apintOne
	
Dim xSql
Dim xSelTenpoIdx

	afMakeSQL = ""
	apintZero = 0
	apintOne = 1

	
	if apintJyoken = 2 then  '検索条件"売上日"

		'--- 店舗表示順をcsvで変数セット
		for apintIndex = 0 to pUbound
			if apintIndex = 0 then
				xSelTenpoIdx = apvalNotData(8,apintIndex)
			else
				xSelTenpoIdx = xSelTenpoIdx & "," & apvalNotData(8,apintIndex)				
			end if
		next			
				 
		xSql = ""
		xSql = xSql & " select A_日別売上F.売上日,MT_店舗選択表示.表示店舗CD," & apintOne & " as flg," & apintZero & " as aaa,"
		xSql = xSql &	   " " & apintZero & " as bbb,A_日別売上F.客数,A_日別売上F.純売上," & apintZero & " as ccc" & ", MT_店舗選択表示.表示順"
		xSql = xSql &  " from " & cfGetJissekiDataSubQuery("A_日別売上F", agstrDate, agstrDate, apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, aplngKigyoCd, xSelTenpoIdx, "", false)
		xSql = xSql &  " ,MT_店舗選択表示"
		xSql = xSql & " where A_日別売上F.企業CD = " & aplngKigyoCd
		xSql = xSql &	" AND MT_店舗選択表示.表示企業CD = A_日別売上F.企業CD"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗CD = A_日別売上F.店舗CD"
		xSql = xSql &	" AND A_日別売上F.売上日 = '" & agstrDate & "'"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗区分 = 0 "
		xSql = xSql & " union "
		xSql = xSql & " select A_日別売上予算F.売上日,MT_店舗選択表示.表示店舗CD," & apintZero & ",A_日別売上予算F.客数,"
		xSql = xSql &		 " A_日別売上予算F.金額," & apintZero & "," & apintZero & "," & apintZero & ", MT_店舗選択表示.表示順"
		xSql = xSql &  " from " & cfGetJissekiDataSubQuery("A_日別売上予算F", agstrDate, agstrDate, apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, aplngKigyoCd, xSelTenpoIdx, "", false)
		xSql = xSql &  " ,MT_店舗選択表示"
		xSql = xSql & " where A_日別売上予算F.企業CD = " & aplngKigyoCd
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗区分 = 0"
		xSql = xSql &	" AND MT_店舗選択表示.表示企業CD = A_日別売上予算F.企業CD"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗CD = A_日別売上予算F.店舗CD"
		xSql = xSql &	" AND A_日別売上予算F.売上日 = '" & agstrDate & "' "

	else			 		 '検索条件"店舗"

		xSql = ""
		xSql = xSql & " select A_日別売上F.売上日,MT_店舗選択表示.表示店舗CD," & apintOne & " as flg," & apintZero
		xSql = xSql &		  ", " & apintZero & ",A_日別売上F.客数,A_日別売上F.純売上," & apintZero & ", MT_店舗選択表示.表示順"
		xSql = xSql &  " from " & cfGetJissekiDataSubQuery("A_日別売上F", agstrDate, agstrDate, apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, aplngKigyoCd, apvalNotData(8,0), "", false)
		xSql = xSql &  " ,MT_店舗選択表示"
		xSql = xSql & " where A_日別売上F.企業CD = " & aplngKigyoCd
		xSql = xSql &	" AND A_日別売上F.売上日 >= '" & apstrDateF & "'"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗区分 = 0"
		xSql = xSql &	" AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
		xSql = xSql &	" AND MT_店舗選択表示.表示企業CD = A_日別売上F.企業CD"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗CD = A_日別売上F.店舗CD"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗CD = " & apstrSelTenpoTxt   
		xSql = xSql & " union "
		xSql = xSql & " select A_日別売上予算F.売上日,MT_店舗選択表示.表示店舗CD," & apintZero & ",A_日別売上予算F.客数,"
		xSql = xSql &		 " A_日別売上予算F.金額," & apintZero & "," & apintZero & "," & apintZero & ", MT_店舗選択表示.表示順"
		xSql = xSql &  " from " & cfGetJissekiDataSubQuery("A_日別売上予算F", agstrDate, agstrDate, apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, aplngKigyoCd, apvalNotData(8,0), "", false)
		xSql = xSql &  " ,MT_店舗選択表示"
		xSql = xSql & " where A_日別売上予算F.企業CD = " & aplngKigyoCd
		xSql = xSql &	" AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗区分 = 0"
		xSql = xSql &	" AND MT_店舗選択表示.表示企業CD = A_日別売上予算F.企業CD"
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗CD = A_日別売上予算F.店舗CD"
		xSql = xSql &	" AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"   
		xSql = xSql &	" AND MT_店舗選択表示.表示店舗CD = " & apstrSelTenpoTxt
	end if
	xSql = xSql &   " ORDER BY 売上日, flg"

	afMakeSQL = xSql
				 	
end function

sub Goukei
'************************************************************************
'*  関数名　　: sub Goukei() 
'*  機能概要　: 合計計算
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
Dim apintidx
Dim apintlen

	for apintidx = 0 to ubound(apvalTblData,2)
		Yosankin = cdbl(Yosankin + ccur(apvalTblData(4,apintIdx)))
		Jissekikin = Jissekikin + ccur(apvalTblData(6,apintIdx))
		Yosankyaku = Yosankyaku + ccur(apvalTblData(3,apintIdx))
		Jissekikyaku = Jissekikyaku + ccur(apvalTblData(5,apintIdx))
	next
	if Yosankin = 0 then
		Hiritu = "0.00"
	else
		Hiritu = FormatPercent((JissekiKin/YosanKin),2)
		apintlen = len(Hiritu) - 1
		Hiritu = left(Hiritu,apintlen)
	end if
end sub

Function afGetExist(tenpocd,hiduke,rSelTenpoIdx)
'************************************************************************
'*  関数名　　: Function afGetExist() 
'*  機能概要　: 存在ﾁｪｯｸ
'*  引数　　　: 店舗CD,売上日,選択店舗のIndex
'*  戻り値　　: apstrOX(0 to 8) ○か×
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'*  		  : Rev 15.2.17 売上入力改修 営業コメント入力機能追加 by 田中
'*  		  :             営業コメント用検索TBL追加(A_営業日報_ﾍｯﾀﾞｰF)
'************************************************************************
Dim apintIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xSql				'ﾃﾞｰﾀﾁｪｯｸ用SQL
Dim apintCD				'ﾃﾞｰﾀ存在ﾁｪｯｸ時取得ﾃﾞｰﾀ
Dim xFileNM				'ﾃﾞｰﾀ存在ﾁｪｯｸ時ﾌｧｲﾙ名
Dim xFileNm2			'--- ﾃﾞｰﾀ存在ﾁｪｯｸ時のﾌｧｲﾙ名
Dim apintTenpoData		'店舗ﾃﾞｰﾀ

Dim xWhere
Dim xDate
	
	'検索条件によって使用ﾌｧｲﾙを変更する
	for apintIdx = 0 to 8
		select case apintIdx
		case 0
			xFileNM = "A_営業日報_ﾍｯﾀﾞｰF"
		case 1
			xFileNM = "A_日別売上F"
		case 2
			xFileNM = "A_日別時間売上F"
		case 3
			xFileNM = "A_日別ﾒﾆｭｰF"
		case 4
			xFileNM = "A_日別客層F"		
		case 5
			xFileNM = "A_日別値引明細F"
		case 6
			xFileNM = "A_日別売上支払明細F"
		case 7
			xFileNM = "A_日別値引明細F2"
		case 8
			xFileNM = "A_日別売上支払明細F2"
		end select
		'****対象ﾃﾞｰﾀ存在ﾁｪｯｸ****

		select case apintJyoken
		case 3
			xWhere = " AND 売上日='" & hiduke & "'"
			xDate = hiduke
		case 2
			xWhere = " AND 売上日='" & agstrDate & "'"
			xDate = agstrDate
		end select
				
		xSql = " SELECT 企業CD FROM " & cfGetJissekiDataSubQuery(xFileNM, xDate, xDate, apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, aplngKigyoCd, rSelTenpoIdx, "", true)
	
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd				   
		xSql = xSql & xWhere
		xSql = xSql & " AND 店舗CD=" & tenpocd
		
		Select Case cfGetSearchData(xSql,apintCD,true)
		case SQL_NG
		'ｴﾗｰ
			call csOutputLogTxt(err.number, "afGetExist(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apstrOX(apintIdx) = "×" 
		case SQL_SUCCESS
			apstrOX(apintIdx) = "○" 

			'--- A_日別値引明細F2、A_日別売上支払明細F2の場合は、A_日別値引明細F、A_日別売上支払明細Fの結果を上書き
			select case apintIdx
			case 7,8
				apstrOX(apintIdx - 2) = "○"
			end select			
		end select

	next
		
end function

sub csMeisaiHTML
'************************************************************************
'*  関数名　　: function csMeisaiHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'*  		  : Rev 15.2.17 売上入力改修 営業コメント入力機能追加 by 田中
'*  		  :             営業コメント用明細列追加(営業コメント)
'*  		  :             売上列名称変更(売上日報)
'*  		  :             (バグ修正)予算比が0で表示される不具合
'*  		  :             売上日検索同様、店舗検索時も売上金額が0ならば
'*  		  :             0.00をセット
'************************************************************************
	dim apintIdx
	dim dateF
	dim apintIndex
	
	Dim xYear
	Dim xMonth
	Dim xDay
	
%>
	<div class="divKensakuJyoken" style="height:20px;">
		<table>
			<tr>
		<%	if apintJyoken = 2 then	
		%>		<td class="cell_left" width="70px;">売上日&nbsp;&nbsp;&nbsp;：</td>
				<td class="cell_left" width="700px;">
					<% = apstrDateY %>年&nbsp;
					<% = apstrDateM %>月&nbsp;
					<% = apstrDateD %>日&nbsp;
					<% = apstrDateDayNm %></td>
		<%	else
		%>		<td class="cell_left" width="90px;">売上月度&nbsp;&nbsp;&nbsp;：</td>
				<td class="cell_left" width="120px;">
					<% = apstrDateY %>年&nbsp;
					<% = apstrDateM %>月度</td>
		<%		if apintLogonTenpoKbn = 1 then
		%>		<td class="cell_left" width="70px;">店舗名&nbsp;&nbsp;&nbsp;：</td>
				<td class="cell_left"width="490px;" ><% = apstrSelTenpoNm %></td>
		<%		end if
			end if
		%>	</tr>
		</table>
	</div>
	<br>
	<form action="default.asp" method="post" name="frmMeisai" onsubmit="return false">
	<%	if apintJyoken = 2 then	%>
		<table id="tblMain" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width= "45px">
				<col width="185px">
				<col width= "70px">
				<col width= "85px">
				<col width= "70px">
				<col width= "85px">
				<col width= "60px">
				<col width= "45px">
				<col width= "45px">
				<col width= "45px">
				<col width= "45px">
				<col width= "45px">
				<col width= "50px">
				<col width= "45px">
			</colgroup>
			<tr>
				<td class="cell_header cell_center" rowspan="2" nowrap>店舗<br>ｺｰﾄﾞ</td>
				<td class="cell_header cell_center" rowspan="2" nowrap>店舗名</td>
				<td class="cell_header cell_center" colspan="2" nowrap>予　算</td>
				<td class="cell_header cell_center" colspan="2" nowrap>実　績</td>
				<td class="cell_header cell_center" rowspan="2" nowrap>予算比(%)</td>
				<td class="cell_header cell_center" colspan="7" nowrap>実　績</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>売上客数</td>
				<td class="cell_header cell_center" nowrap>売上金額</td>
				<td class="cell_header cell_center" nowrap>売上客数</td>
				<td class="cell_header cell_center" nowrap>売上金額</td>
				<td class="cell_header cell_center" nowrap>営業<br>ｺﾒﾝﾄ</td>
				<td class="cell_header cell_center" nowrap>売上<br>日報</td>
				<td class="cell_header cell_center" nowrap>時間</td>
				<td class="cell_header cell_center" nowrap>ﾒﾆｭｰ</td>
				<td class="cell_header cell_center" nowrap>客層</td>
				<td class="cell_header cell_center" nowrap>値割引</td>
				<td class="cell_header cell_center" nowrap>支払</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" colspan="2"nowrap>合　　計</td>
				<td class="cell_field cell_right" id="idYosanKyaku"><%=cfKanmaformat(YosanKyaku)%></td>
				<td class="cell_field cell_right" id="idYosanKin"><%=cfKanmaformat(Yosankin)%></td>
				<td class="cell_field cell_right" id="idjissekiKyaku"><%=cfKanmaformat(Jissekikyaku)%></td>
				<td class="cell_field cell_right" id="idjissekiKin"><%=cfKanmaformat(Jissekikin)%></td>
				<td class="cell_field cell_right" id="idYosanhi"><%=Hiritu%></td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
			</tr>
			<%
			for apintidx = 0 to ubound(apvalTblData,2)%>
			<tr>
				<td class="cell_field cell_right"><%=apvalTblData(1,apintIdx)%></td>
				<td class="cell_field cell_left" ><%=apvalTblData(2,apintIdx)%></td>
				<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(3,apintIdx))%></td>
				<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(4,apintIdx))%></td>
				<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(5,apintIdx))%></td>
				<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(6,apintIdx))%></td>
				<%if clng(apvalTblData(4,apintIdx)) <> 0 then%>
				<td class="cell_field cell_right"><%=cstr(apvalTblData(7,apintIdx))%></td>
				<%else%>
				<td class="cell_field cell_right">0.00</td>
				<%end if%>
				<%
				call afGetExist(apvalTblData(1,apintIdx),"",apvalTblData(8,apintIdx))
				'ファイルの存在チェック
				
				'--- 引継ぎ日付（年、月、日）
				xYear  = Year(agstrDate)
				xMonth = Month(agstrDate)
				xDay   = Day(agstrDate)
				%>
				<!-- ユーザ使用チェック結果に基づきリンク表示を行う -->
				<% if apstrNippou = "1" then '営業ｺﾒﾝﾄ%>
				<td class="cell_field cell_center"><%=apstrOX(0)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NIPPOU_COMMENT%>"	onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NIPPOU_COMMENT%>'	,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(0)%></A></td>
				<% end if %>
				<% if apstrNippou = "1" then '日報%>
				<td class="cell_field cell_center"><%=apstrOX(1)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NIPPOU%>"			onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NIPPOU%>'			,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(1)%></A></td>
				<% end if %>
				<% if apstrJikanbetu = "1" then '時間別%>
				<td class="cell_field cell_center"><%=apstrOX(2)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_ZIKANBETSU%>"		onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_ZIKANBETSU%>'		,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(2)%></A></td>
				<% end if %>
				<% if apstrMenubetu = "1" then 'メニュー別%>
				<td class="cell_field cell_center"><%=apstrOX(3)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_MENUBETU%>"			onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_MENUBETU%>'			,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(3)%></A></td>
				<% end if %>
				<% if apstrKyakusoubetu = "1" then '客層別%>
				<td class="cell_field cell_center"><%=apstrOX(4)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_KYAKUSOUBETU%>"		onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_KYAKUSOUBETU%>'		,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(4)%></A></td>
				<% end if %>
				<% if apstrNewaribikimeisai = "1" then '値割引支払%>
				<td class="cell_field cell_center"><%=apstrOX(5)%></td>
				<td class="cell_field cell_center"><%=apstrOX(6)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NEWARIBIKIMEISAI%>"	onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NEWARIBIKIMEISAI%>'	,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','1')"><%=apstrOX(5)%></A></td>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_SHIHARAIMEISAI%>"	onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_SHIHARAIMEISAI%>'	,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','2')"><%=apstrOX(6)%></A></td>
				<% end if %>
			</tr>
		<%	next	%>
		</table>
	
	<%	else	%>
		<table id="tblMain" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="150px">
				<col width= "75px">
				<col width="115px">
				<col width= "75px">
				<col width="115px">
				<col width= "70px">
				<col width= "45px">
				<col width= "45px">
				<col width= "45px">
				<col width= "45px">
				<col width= "45px">
				<col width= "50px">
				<col width= "45px">
			</colgroup>
			<tr>
				<td class="cell_header cell_center" rowspan="2" nowrap>売　上　日</td>
				<td class="cell_header cell_center" colspan="2" nowrap>予　算</td>
				<td class="cell_header cell_center" colspan="2" nowrap>実　績</td>
				<td class="cell_header cell_center" rowspan="2" nowrap>予算比(%)</td>
				<td class="cell_header cell_center" colspan="7" nowrap>実　績</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>売上客数</td>
				<td class="cell_header cell_center" nowrap>売上金額</td>
				<td class="cell_header cell_center" nowrap>売上客数</td>
				<td class="cell_header cell_center" nowrap>売上金額</td>
				<td class="cell_header cell_center" nowrap>営業<br>ｺﾒﾝﾄ</td>
				<td class="cell_header cell_center" nowrap>売上<br>日報</td>
				<td class="cell_header cell_center" nowrap>時間</td>
				<td class="cell_header cell_center" nowrap>ﾒﾆｭｰ</td>
				<td class="cell_header cell_center" nowrap>客層</td>
				<td class="cell_header cell_center" nowrap>値割引</td>
				<td class="cell_header cell_center" nowrap>支払</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>合　　計</td>
				<td class="cell_field cell_right" id="idYosanKyaku"><%=cfKanmaformat(yosankyaku)%></td>
				<td class="cell_field cell_right" id="idYosanKin"><%=cfKanmaformat(yosankin)%></td>
				<td class="cell_field cell_right" id="idjissekiKyaku"><%=cfKanmaformat(Jissekikyaku)%></td>
				<td class="cell_field cell_right" id="idjissekiKin"><%=cfKanmaformat(Jissekikin)%></td>
				<td class="cell_field cell_right" id="idYosanhi"><%=Hiritu%></td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
			</tr>
		<%	'--- 日付のセット
			DateF = format(apstrDateF,"yyyy/mm/dd")
			do until DateF > apstrDateT
				apintIdx = 0
				apintIndex = 0
				do until apintIdx > ubound(apvalTblData,2)
					if apvalTblData(0,apintIdx) = DateF then
						apintIndex = apintIdx
						exit do
					else
						apintIndex = ""
					end if
					apintIdx = apintIdx + 1
				loop
				if apintIndex = "" then	%>
				<tr>
					<td class="cell_field cell_left" ><%=DateF & " " & "(" & format(DateF,"aaa") & ")"%></td>
					<td class="cell_field cell_right">0</td>
					<td class="cell_field cell_right">0</td>
					<td class="cell_field cell_right">0</td>
					<td class="cell_field cell_right">0</td>
					<td class="cell_field cell_right">0.00</td>
			<%	else	%>
				<tr>
					<td class="cell_field cell_left" ><%=apvalTblData(0,apintIndex) & " " & "(" & format(apvalTblData(0,apintIndex),"aaa") & ")"%></td>
					<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(3,apintIndex))%></td>
					<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(4,apintIndex))%></td>
					<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(5,apintIndex))%></td>
					<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(6,apintIndex))%></td>
				    <%if clng(apvalTblData(4,apintIdx)) <> 0 then%>
				    <td class="cell_field cell_right"><%=cstr(apvalTblData(7,apintIdx))%></td>
				    <%else%>
				    <td class="cell_field cell_right">0.00</td>
				    <%end if%>
			<%	end if
				call afGetExist(apvalTblData(1,0),DateF,apvalTblData(8,0))

				'--- 引継ぎ日付（年、月、日）
				xYear  = Year(DateF)
				xMonth = Month(DateF)
				xDay   = Day(DateF)

				'■ハイパーリンク	%>
					<!-- ユーザ使用チェック結果に基づきリンク表示を行う -->
					<% if apstrNippouComment = "1" then '営業ｺﾒﾝﾄ%>
					<td class="cell_field cell_center"><%=apstrOX(0)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NIPPOU_COMMENT%>"	onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NIPPOU_COMMENT%>'	,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(0)%></A></td>
					<% end if %>
					<% if apstrNippou = "1" then '日報%>
					<td class="cell_field cell_center"><%=apstrOX(1)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NIPPOU%>"			onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NIPPOU%>'			,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(1)%></A></td>
					<% end if %>
					<% if apstrJikanbetu = "1" then '時間別%>
					<td class="cell_field cell_center"><%=apstrOX(2)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_ZIKANBETSU%>"		onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_ZIKANBETSU%>'		,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(2)%></A></td>
					<% end if %>
					<% if apstrMenubetu = "1" then 'メニュー別%>
					<td class="cell_field cell_center"><%=apstrOX(3)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_MENUBETU%>"			onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_MENUBETU%>'			,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(3)%></A></td>
					<% end if %>
					<% if apstrKyakusoubetu = "1" then '客層別%>
					<td class="cell_field cell_center"><%=apstrOX(4)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_KYAKUSOUBETU%>"		onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_KYAKUSOUBETU%>'		,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','0')"><%=apstrOX(4)%></A></td>
					<% end if %>
					<% if apstrNewaribikimeisai = "1" then '値割引支払%>
					<td class="cell_field cell_center"><%=apstrOX(5)%></td>
					<td class="cell_field cell_center"><%=apstrOX(6)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NEWARIBIKIMEISAI%>"	onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NEWARIBIKIMEISAI%>'	,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','1')"><%=apstrOX(5)%></A></td>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_SHIHARAIMEISAI%>"	onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_SHIHARAIMEISAI%>'	,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>','2')"><%=apstrOX(6)%></A></td>
					<% end if %>
				</tr>
			<%	DateF = format(dateadd("d",1,DateF),"yyyy/mm/dd")
			loop	%>
		</table>
<%	end if	%>

	<input type="hidden" name="hidKensakuDisp"		value="<%= Trim(Cstr(Request("hidKensakuDisp")))%>" >
	<input type="hidden" name="hidSelTenpoIndex"	value="<%= Trim(CStr(Request("selTenpo"))) %>">
	
	<input type="hidden" name="selTenpo"			value="<%=apintTenpoCnt%>">

	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	'画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,apintKensakuOn,P_CON_BACK_URL,apstrSeniMotURL,apintNextSearchExc)
	%>

	</form>
<%	
end sub

sub csMeisaiHTML_ForSmartPhone()
'************************************************************************
'*  関数名　　: function csMeisaiHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
dim apintIdx
dim dateF
dim apintIndex

Dim xYear
Dim xMonth
Dim xDay
	
%>
<form action="default.asp" method="post" name="frmMeisai" onsubmit="return false">

	<%	if apintJyoken = 2 then	%>
		<table id="tblMain" class="tbl_radius tbl_shadow tbl_border tbl_smartphone">
			<colgroup>
				<col width= "10%">
				<col width= "19%">
				<col width= "14%">
				<col width= "19%">
				<col width= "9%">
				<col width= "9%">
			</colgroup>
			<tr>
				<td class="cell_header cell_center" rowspan="2" nowrap>店舗<br>ｺｰﾄﾞ</td>
				<td class="cell_header cell_center" rowspan="2" nowrap>店舗名</td>
				<td class="cell_header cell_center" colspan="2" nowrap>実　績</td>
				<td class="cell_header cell_center" colspan="4" nowrap>実　績</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>売上客数</td>
				<td class="cell_header cell_center" nowrap>売上金額</td>
				<td class="cell_header cell_center" nowrap>日報</td>
				<td class="cell_header cell_center" nowrap>ﾒﾆｭｰ</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" colspan="2"nowrap>合　　計</td>
				<td class="cell_field cell_right" id="idjissekiKyaku"><%=cfKanmaformat(Jissekikyaku)%></td>
				<td class="cell_field cell_right" id="idjissekiKin"><%=cfKanmaformat(Jissekikin)%></td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
			</tr>
			<%
			for apintidx = 0 to ubound(apvalTblData,2)%>
			<tr>
				<td class="cell_field cell_right"><%=apvalTblData(1,apintIdx)%></td>
				<td class="cell_field cell_left" ><%=apvalTblData(2,apintIdx)%></td>
				<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(5,apintIdx))%></td>
				<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(6,apintIdx))%></td>
				<%
				call afGetExist(apvalTblData(1,apintIdx),"",apvalTblData(8,apintIdx))
				'ファイルの存在チェック

				'--- 引継ぎ日付（年、月、日）
				xYear  = Year(agstrDate)
				xMonth = Month(agstrDate)
				xDay   = Day(agstrDate)
				%>
				<!-- ユーザ使用チェック結果に基づきリンク表示を行う -->
				<% if apstrNippou = "1" then '日報%>
				<td class="cell_field cell_center"><%=apstrOX(1)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NIPPOU%>"   onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NIPPOU%>'  ,'<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>')"><font size="4"><%=apstrOX(1)%></font></A></td>
				<% end if %>
				<% if apstrMenubetu = "1" then 'ﾒﾆｭｰ別%>
				<td class="cell_field cell_center"><%=apstrOX(3)%></td>
				<% else %>
				<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_MENUBETU%>" onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_MENUBETU%>','<%= aplngKigyoCd%>','<%= apvalTblData(1,apintIdx)%>','<%= apvalTblData(8,apintIdx)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>')"><font size="4"><%=apstrOX(3)%></font></A></td>
				<% end if %>
			</tr>
		<%	next	%>
		</table>
	
	<%	else	%>
		<table id="tblMain" class="tbl_radius tbl_shadow tbl_border tbl_smartphone">
			<colgroup>
				<col width="20%">
				<col width= "13%">
				<col width="18%">
				<col width= "10%">
				<col width= "10%">
			</colgroup>
			<tr>
				<td class="cell_header cell_center" rowspan="2" nowrap>売　上　日</td>
				<td class="cell_header cell_center" colspan="2" nowrap>実　績</td>
				<td class="cell_header cell_center" colspan="4" nowrap>実　績</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>売上客数</td>
				<td class="cell_header cell_center" nowrap>売上金額</td>
				<td class="cell_header cell_center" nowrap>日報</td>
				<td class="cell_header cell_center" nowrap>ﾒﾆｭｰ</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" nowrap>合　　計</td>
				<td class="cell_field cell_right" id="idjissekiKyaku"><%=cfKanmaformat(Jissekikyaku)%></td>
				<td class="cell_field cell_right" id="idjissekiKin"><%=cfKanmaformat(Jissekikin)%></td>
				<td class="cell_field cell_right" id="idnull">　</td>
				<td class="cell_field cell_right" id="idnull">　</td>
			</tr>
		<%	'--- 日付のセット
			DateF = format(apstrDateF,"yyyy/mm/dd")
			do until DateF > apstrDateT
				apintIdx = 0
				apintIndex = 0
				do until apintIdx > ubound(apvalTblData,2)
					if apvalTblData(0,apintIdx) = DateF then
						apintIndex = apintIdx
						exit do
					else
						apintIndex = ""
					end if
					apintIdx = apintIdx + 1
				loop
				if apintIndex = "" then	%>
				<tr>
					<td class="cell_field cell_left" ><%=DateF & " " & "(" & format(DateF,"aaa") & ")"%></td>
					<td class="cell_field cell_right">0</td>
					<td class="cell_field cell_right">0</td>
			<%	else	%>
				<tr>
					<td class="cell_field cell_left" ><%=apvalTblData(0,apintIndex) & " " & "(" & format(apvalTblData(0,apintIndex),"aaa") & ")"%></td>
					<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(5,apintIndex))%></td>
					<td class="cell_field cell_right"><%=cfKanmaformat(apvalTblData(6,apintIndex))%></td>
			<%	end if
				call afGetExist(apvalTblData(1,0),DateF,apvalTblData(8,0))

				'--- 引継ぎ日付（年、月、日）
				xYear  = Year(DateF)
				xMonth = Month(DateF)
				xDay   = Day(DateF)

				'■ハイパーリンク	%>
					<!-- ユーザ使用チェック結果に基づきリンク表示を行う -->
					<% if apstrNippou = "1" then '日報%>
					<td class="cell_field cell_center"><%=apstrOX(1)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_NIPPOU%>"   onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_NIPPOU%>'  ,'<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>')"><font size="4"><%=apstrOX(1)%></font></A></td>
					<% end if %>
					<% if apstrMenubetu = "1" then 'ﾒﾆｭｰ別%>
					<td class="cell_field cell_center"><%=apstrOX(3)%></td>
					<% else %>
					<td class="cell_field cell_center"><A HREF="#" alt="<%= P_CON_MENU_MENUBETU%>" onsubmit="return false;" onclick="asjLinkOnClick('<%= P_CON_URL_MENUBETU%>','<%= aplngKigyoCd%>','<%= apvalTblData(1,0)%>','<%= apvalTblData(8,0)%>','<%= xYear%>','<%= xMonth%>','<%= xDay%>','<%= apintJyoken%>')"><font size="4"><%=apstrOX(3)%></font></A></td>
					<% end if %>
				</tr>
			<%	DateF = format(dateadd("d",1,DateF),"yyyy/mm/dd")
			loop	%>
		</table>
<%	end if	%>

	<input type="hidden" name="hidKensakuDisp"		value="<%= Trim(Cstr(Request("hidKensakuDisp")))%>" >
	<input type="hidden" name="hidSelTenpoIndex"	value="<%= Trim(CStr(Request("selTenpo"))) %>">
		
	<input type="hidden" name="selTenpo"			value="<%=apintTenpoCnt%>">

	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	'画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,apintKensakuOn,P_CON_BACK_URL,apstrSeniMotURL,apintNextSearchExc)
	%>

	</form>
<%	
end sub

function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  機能概要　: カンマ編集(整数12桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
	'Dim apintNum
	'Dim apintKekka
	'Dim apintLen
	'apintNum = xNum
	
	Dim xTarget
	Dim xKekka
	Dim xMinusFlag
	xMinusFlag = (Left(CStr(xNum), 1) = "-")
	xTarget = Replace(Replace(CStr(xNum), ",", ""), "-", "")
	xKekka = ""
	Do While (Len(xTarget) > 3)
		xKekka = "," & Right(xTarget, 3) & xKekka
		
		xTarget = Left(xTarget, Len(xTarget)-3)
	Loop
	If xMinusFlag = True Then
		cfKanmaformat = "-" & xTarget & xKekka
	Else
		cfKanmaformat = xTarget & xKekka
	End If
	
	'select case len(apintNum)
	'case 1,2,3
	'	apintKekka = apintNum
	'case 6,5,4
	'	if ccur(apintNum) < 0 and len(apintNum) = 4 then     '-対応
	'		apintKekka = xNum   
	'	else
	'	apintLen = len(apintNum) - 3
	'	apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
	'	end if		
	'case 7,8,9
	'	if ccur(apintNum) < 0 and len(apintNum) = 7 then		'-対応
	'		apintKekka = left(apintNum,4) & "," & right(apintNum,3)
	'	else
	'	apintLen = len(apintNum) - 6
	'	apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
	'	end if
	'case 10,11,12
	'	if ccur(apintNum) < 0 and len(apintNum) = 10 then		'-対応
	'		apintLen = len(apintNum) - 6
	'		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
	'	else
	'	apintLen = len(apintNum) - 9
	'	apintKekka = left(apintNum,4) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
	'	end if
	'end select 
	'cfKanmaformat = apintKekka
end function

function cfRoundNumber(apcurNumber,apintKeta)
'************************************************************************
'*  関数名　　: function cfRoundNumber()
'*  機能概要　: 四捨五入をする
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintKeta(in) 変換桁数	 1:1の桁　	2:10の桁		3:100の桁		
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成　by takaki
'************************************************************************
Dim aplngRate		'桁数
Dim apResult		'変換後数値
Dim apResultInt

	'桁判定
	select case cint(apintKeta)
	case 1
		aplngRate = 0.01
	case 2		'10の桁
		aplngRate = 10
	case 3		'100の桁
		aplngRate = 100
	case else	'1の桁
		aplngRate = 1
	end select
	apResult = Round(ccur(apcurNumber) * 10)
	apResultInt = (ccur(apResult) / 10) / ccur(aplngRate)
	
	'数値丸め
	if InStr(1,cstr(apResultInt),".")<>0 and right(apResultInt,1)="5" then
		apResult = Round(ccur(apResultInt)) + 1
	else
		apResult = Round(ccur(apResultInt))
	end if
	
	'数値設定
	cfRoundNumber = ccur(apResult) * ccur(aplngRate)
end function

Function afCheckAuthority()
'************************************************************************
'*  関数名　　: Function afCheckAuthority()
'*  機能概要　: 権限のチェック
'*  引数　　　: 無し
'*  戻り値　　: True：権限あり、False：権限なし
'*  備考　　　:
'*  更新履歴　: Rev 15.4.14 新規作成　by 江崎
'************************************************************************
Dim xParameterList
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xIdx

    afCheckAuthority = False
    
    'チェックするのは店舗起動のときのみ
    If apintLogonTenpoKbn = 1 Then
        afCheckAuthority = True
        Exit Function
    End If

	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " WK_店舗.店舗CD "
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0")
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

	xSql = xSql & " WHERE EXISTS( "
	xSql = xSql & "     SELECT 参照店舗区分 "
	xSql = xSql & "     FROM ( "
	xSql = xSql & "         SELECT"
	xSql = xSql & "           M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分"
	xSql = xSql & "           , M_ﾕｰｻﾞ.企業CD 自企業CD"
	xSql = xSql & "           , M_ﾕｰｻﾞ.店舗CD 自店舗CD"
	xSql = xSql & "           , M_閲覧可能店舗.権限対象企業CD 他店舗企業CD"
	xSql = xSql & "           , M_閲覧可能店舗.権限対象店舗CD 他店舗店舗CD"
	xSql = xSql & "           , M_店舗.企業CD 全店舗企業CD"
	xSql = xSql & "           , M_店舗.店舗CD 全店舗店舗CD"
	xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD"
	xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象店舗CD "
	xSql = xSql & "         FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "           LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "             ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "           INNER JOIN M_ﾕｰｻﾞ "
	xSql = xSql & "             ON M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "             AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID "
	xSql = xSql & "           INNER JOIN M_店舗 "
	xSql = xSql & "             ON M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "         WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "           AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = '" & apstrLogonUserId & "'"
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "         SELECT M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分"
	xSql = xSql & "           , M_ﾕｰｻﾞ.企業CD 自企業CD"
	xSql = xSql & "           , M_ﾕｰｻﾞ.店舗CD 自店舗CD"
	xSql = xSql & "           , M_閲覧可能店舗.権限対象企業CD 他店舗企業CD"
	xSql = xSql & "           , M_閲覧可能店舗.権限対象店舗CD 他店舗店舗CD"
	xSql = xSql & "           , M_店舗.企業CD 全店舗企業CD"
	xSql = xSql & "           , M_店舗.店舗CD 全店舗店舗CD"
	xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD"
	xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象店舗CD "
	xSql = xSql & "         FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "           INNER JOIN M_権限ｸﾞﾙｰﾌﾟ関連付け "
	xSql = xSql & "             ON M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.権限ｸﾞﾙｰﾌﾟCD = M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 "
	xSql = xSql & "           LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "             ON M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "             AND M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 = M_閲覧可能店舗.権限ｸﾞﾙｰﾌﾟCD "
	xSql = xSql & "           INNER JOIN M_ﾕｰｻﾞ "
	xSql = xSql & "             ON M_ﾕｰｻﾞ.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	xSql = xSql & "             AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
	xSql = xSql & "           INNER JOIN M_店舗 "
	xSql = xSql & "             ON M_店舗.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	xSql = xSql & "         WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = '" & apstrLogonUserId & "'"
	xSql = xSql & "           AND NOT EXISTS( "
	xSql = xSql & "             SELECT"
	xSql = xSql & "               M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分"
	xSql = xSql & "               , M_ﾕｰｻﾞ.企業CD"
	xSql = xSql & "               , M_閲覧可能店舗.権限対象企業CD"
	xSql = xSql & "               , M_店舗.企業CD"
	xSql = xSql & "               , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD "
	xSql = xSql & "             FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "               LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "                 ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "                 AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "               INNER JOIN M_ﾕｰｻﾞ "
	xSql = xSql & "                 ON M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "                 AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID "
	xSql = xSql & "               INNER JOIN M_店舗 "
	xSql = xSql & "                 ON M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "             WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "               AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = " & aplngKigyoCd
	xSql = xSql & "               AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = '" & apstrLogonUserId & "'"
	xSql = xSql & "           )"
	xSql = xSql & "       ) WK権限 "
	xSql = xSql & "     WHERE WK_店舗.企業CD = CASE WHEN 参照店舗区分 = 0 THEN 自企業CD "
	xSql = xSql & "         WHEN 参照店舗区分 = 1 THEN 他店舗企業CD "
	xSql = xSql & "         WHEN 参照店舗区分 = 2 THEN 全店舗企業CD "
	xSql = xSql & "         WHEN 参照店舗区分 = 9 THEN 権限対象企業CD "
	xSql = xSql & "         END "
	xSql = xSql & "       AND WK_店舗.店舗CD = CASE WHEN 参照店舗区分 = 0 THEN 自店舗CD "
	xSql = xSql & "         WHEN 参照店舗区分 = 1 THEN 他店舗店舗CD "
	xSql = xSql & "         WHEN 参照店舗区分 = 2 THEN 全店舗店舗CD "
	xSql = xSql & "         WHEN 参照店舗区分 = 9 THEN 権限対象店舗CD "
	xSql = xSql & "         END"
	xSql = xSql & "   ) "

	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
    Case SQL_SUCCESS
        '権限設定あり
        For xIdx = 0 To Ubound(xTempTbl, 2)
            If CInt(xTempTbl(0, xIdx)) = CInt(aplngTenpoCd) Then
                afCheckAuthority = True
                Exit For
            End If
        Next
    Case SQL_DATA_NONE
        '権限設定なし
        afCheckAuthority = True
    Case SQL_NG
        'エラー
		Call csOutputLogTxt(err.number, "afCheckAuthority(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
        afCheckAuthority = False
    End Select

    Set xParameterList = Nothing

End Function
%>
