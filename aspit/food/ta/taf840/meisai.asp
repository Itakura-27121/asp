<!-- Rev 19.10.29 meisai.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: meisai.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'*              : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*              : Rev 20.4.13  No.121 支払明細入力の支払内訳名称が消える不具合の改修の件（s-1056） by 廣瀬
'*              : Rev 21.6.4   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*              : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'************************************************************************
'■定数宣言
const P_CON_INDEX_START		= 3		'--- 実績ﾃﾞｰﾀ取得開始ｲﾝﾃﾞｯｸｽ
const P_CON_INDEX_END_NW	= 15	'--- 実績ﾃﾞｰﾀ取得終了ｲﾝﾃﾞｯｸｽ（A_日別値引明細F）
const P_CON_INDEX_END_NW1	= 91	'--- 実績ﾃﾞｰﾀ取得終了ｲﾝﾃﾞｯｸｽ（A_日別値引明細F2）
const P_CON_INDEX_END_S		= 21	'--- 実績ﾃﾞｰﾀ取得終了ｲﾝﾃﾞｯｸｽ（A_日別売上支払明細F）
const P_CON_INDEX_END_S1	= 42	'--- 実績ﾃﾞｰﾀ取得終了ｲﾝﾃﾞｯｸｽ（A_日別売上支払明細F2）_M_売上基本.支払明細2表示ﾌﾗｸﾞ=0の場合の取得範囲
const P_CON_INDEX_END_S2	= 99	'--- 実績ﾃﾞｰﾀ取得終了ｲﾝﾃﾞｯｸｽ（A_日別売上支払明細F2）_M_売上基本.支払明細2表示ﾌﾗｸﾞ=1の場合の取得範囲

const P_CON_INDEX_START_MST	= 2		'--- ﾏｽﾀﾃﾞｰﾀ取得開始ｲﾝﾃﾞｯｸｽ
const P_CON_INDEX_CODE		= 0		'--- ｺｰﾄﾞ
const P_CON_INDEX_KUBUN		= 1		'--- 区分
const P_CON_INDEX_FIELDNM	= 2		'--- 項目名
const P_CON_INDEX_POSKBN	= 3		'--- POS区分

const P_CON_SHUBETU_NW = 3		'--- 値割引明細の種別（割引・値引・販促券）
const P_CON_SHUBETU_S  = 7		'--- 支払内訳明細の種別（現金・ｸﾚｼﾞｯﾄ・金券・ｸｰﾎﾟﾝ釣有・ｸｰﾎﾟﾝ釣無・掛売・その他）

'■変数宣言
Dim apintError
Dim agstrDate					'対象日
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO

Dim apvalTblDataHeader()		'検索結果データ(ヘッダ部)
Dim apvalTblDataHeaderMeiSum()	'検索結果データ(ヘッダ部(明細部実績ﾃﾞｰﾀの合計))
Dim apvalTblDataMeisai()		'検索結果データ(明細部実績データ)
Dim apvalTblDataMeisaiMst()		'検索結果データ(明細部マスタデータ)
Dim apvalTblCnt					'検索結果データ

Dim apstrTenpoNm				'--- 検索店舗名称
Dim apintTanpinFlg				'--- 単品値引表示ﾌﾗｸﾞ（0:表示あり、1:表示なし）
Dim apblnInputable				'--- 入力制御ﾌﾗｸﾞ(true;入力不可、false:入力可)

Dim apstrUpdateTbl()			'--- 登録/更新用ﾃｰﾌﾞﾙ
Dim apintMeisaiCnt				'--- 明細件数
Dim apstrUpdateTime				'--- ﾃﾞｰﾀ更新日付
Dim apintUpdateIndex			'--- 更新実行時の変数のｲﾝﾃﾞｯｸｽ

Dim apstrOX(7)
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

sub asMain_Meisai()
'************************************************************************
'*  関数名　　	: sub asMain_Meisai() 
'*  機能概要　	: 明細部の処理
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim apintIdx

	for apintIdx = 0 to 2
		select case apintIdx
			case 0
				'--- 引継データの格納
				 apintError = afGetdate
				 apintError = afGetTenpoCd
			case 1
				'--- ファイルの検索
				 apintError =  afKensaku
			case 2
				'--- 合計の計算
				''call Goukei

		end select

		select case apintError 
			case SQL_SUCCESS
			case SQL_DATA_NONE
				apintErrCd = 10
				Exit sub
			case SQL_NG
				apintErrCd = 99
				Exit sub
			case else
				apintErrCd = apintError
		end select	
	next

end sub
%>
<%
function afGetdate
'************************************************************************
'*  関数名　　: function afGetdate() 
'*  機能概要　: 検索条件格納処理
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:正常/SQL_NG:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim Sysdate
Dim xtest
	
	afGetdate = SQL_NG

	'--- データセット
	Sysdate = format(now,"yyyy/mm/dd")
	
	apstrDateY	  = right("0000" & apstrYear ,4)
	apstrDateM	  = right("00"	 & apstrMonth,2)
	apstrDateD	  = right("00"	 & apstrDay	 ,2)
	
	agstrDate      = apstrDateY & "/" & apstrDateM & "/" & apstrDateD
	apstrDateDayNm = afGetWeekDay(agstrDate) 
						
	afGetdate  = SQL_SUCCESS
end function

function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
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
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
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
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, apstrSelTenpo)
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
	
	'--- 店舗名称取得
	xSql = ""
	xSql = xSql & " SELECT 表示名称 FROM MT_店舗選択表示"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD=" & aplngKigyoCd				   
	xSql = xSql &   " AND 表示店舗CD=" & xTenpoCd
	
	Select Case cfGetSearchData(xSql,apstrTenpoNm,false)
		Case SQL_NG
			afGetTenpoCd = SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoCd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			afGetTenpoCd = SQL_DATA_NONE
			Exit Function
	End Select

	'--- 入力制御なし(企業ログイン時)
	apblnInputable = False
	
	'--- 入力制御判定(店舗ログイン時)
	If apintLogonTenpoKbn = "0" Then
		apblnInputable = cfIsInputControl(aplngKigyoCd,agstrDate,false)
	End If


	afGetTenpoCd = SQL_SUCCESS

End Function

function afKensaku
'************************************************************************
'*  関数名　　: function afKensaku() 
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:正常/SQL_DATA_NONE:ﾃﾞｰﾀなし/SQL_NG:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
	
	afKensaku = SQL_NG
	
	'■実績データ抽出の判断(入力不可の場合処理終了）
	if not afJissekiTableChk() then
		afKensaku = apintError
		exit function
	end if
	
	'■実績データ(ヘッダ部)の取得
	if not afGetDataHeader() then
		afKensaku = apintError
		exit function
	end if
	
	'■実績データ(明細部)の取得
	if not afGetDataMeisai() then
		afKensaku = apintError
		exit function
	end if

	afKensaku = SQL_SUCCESS
	
end function

Function afJissekiTableChk()
'************************************************************************
'*  関数名　　: Function afJissekiTableChk() 
'*  機能概要　: 実績データの存在を確認し、入力可能かの判断を行う
'*  引数　　　: なし
'*  戻り値　　: 実績テーブルに登録可能な場合Trueを返却、登録不可の場合はFalseを返却
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim apintIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xSql				'ﾃﾞｰﾀﾁｪｯｸ用SQL
Dim apintCD				'ﾃﾞｰﾀ存在ﾁｪｯｸ時取得ﾃﾞｰﾀ
Dim xFileNM				'ﾃﾞｰﾀ存在ﾁｪｯｸ時ﾌｧｲﾙ名
Dim apintTenpoData		'店舗ﾃﾞｰﾀ

Dim xWhere
Dim xDate
	
	afJissekiTableChk = false
	
	'■入力区分
	select case apintInputKbn
	case 1	'--- 値割引明細
		xFileNM = "A_日別値引明細F"
	case 2	'--- 支払内訳
		xFileNM = "A_日別売上支払明細F"
	end select

	if not cfIsRegistableJissekiTable(xFileNM,agstrDate,aplngKigyoCd,false) then
		apintError = 12
		exit function
	end if
	
	afJissekiTableChk = true

end function

Function afGetDataHeader()
'************************************************************************
'*  関数名　　: Function afGetDataHeader
'*  機能概要　: 実績データ(ヘッダ部)を取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常/false:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'************************************************************************
Dim xSql
Dim xIdx
Dim xCol
Dim xRow
Dim xStr
Dim xStr1

Dim xvalTblDataHeader()

	afGetDataHeader = false
	
	xSql =""
	'■入力区分で表示件数制御
	select case apintInputKbn
	case 1	'--- 値割引明細
		xSql = xSql & " select '総売上', isnull(総売上,0), '割引', isnull(割引件数,0), isnull(割引金額,0),"'' isnull(割引件数,0), isnull(割引金額,0),"
		xSql = xSql &		 " '純売上', isnull(純売上,0), '値引', isnull(値引件数,0), isnull(値引金額,0),"'' isnull(値引件数,0), isnull(値引金額,0),"
		xSql = xSql &		 " '', '', '販促券', isnull(販促券件数,0), isnull(販促券金額,0)"'', isnull(販促券件数,0), isnull(販促券金額,0)"
		
		xStr = "割引,値引,販促券"
		xRow = P_CON_SHUBETU_NW -1
	case 2	'--- 支払内訳
		xSql = xSql & " select '総売上', isnull(総売上,0), '現金', isnull(現金売上件数,0), isnull(現金売上金額,0),"'' isnull(現金売上件数,0), isnull(現金売上金額,0),"
		xSql = xSql &        " '純売上', isnull(純売上,0), 'クレジット', isnull(ｸﾚｼﾞｯﾄ売上件数,0), isnull(ｸﾚｼﾞｯﾄ売上金額,0),"'' isnull(ｸﾚｼﾞｯﾄ売上件数,0), isnull(ｸﾚｼﾞｯﾄ売上金額,0),"
		xSql = xSql &		 " '', '', '金券', isnull(金券売上件数,0), isnull(金券売上金額,0),"'' isnull(金券売上件数,0), isnull(金券売上金額,0),"
		xSql = xSql &		 " '', '', 'ｸｰﾎﾟﾝ(釣銭有)', isnull(ｸｰﾎﾟﾝ売上釣銭あり件数,0), isnull(ｸｰﾎﾟﾝ売上釣銭あり金額,0),"'' isnull(ｸｰﾎﾟﾝ売上釣銭あり件数,0), isnull(ｸｰﾎﾟﾝ売上釣銭あり金額,0),"
		xSql = xSql &		 " '', '', 'ｸｰﾎﾟﾝ(釣銭無)', isnull(ｸｰﾎﾟﾝ売上釣銭なし件数,0), isnull(ｸｰﾎﾟﾝ売上釣銭なし金額,0),"'' isnull(ｸｰﾎﾟﾝ売上釣銭なし件数,0), isnull(ｸｰﾎﾟﾝ売上釣銭なし金額,0),"
		xSql = xSql &		 " '', '', '掛売', isnull(掛売売上件数,0), isnull(掛売売上金額,0),"'' isnull(掛売売上件数,0), isnull(掛売売上金額,0),"
		xSql = xSql &		 " '', '', 'その他', 0, 0"'', 0, 0"

		xStr = "現金,クレジット,金券,ｸｰﾎﾟﾝ(釣銭有),ｸｰﾎﾟﾝ(釣銭無),掛売,その他"
		xRow = P_CON_SHUBETU_S -1
	end select

	xSql = xSql & " from " & cfGetJissekiDataSubQuery("A_日別売上F", agstrDate, agstrDate, apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, aplngKigyoCd, apstrSelTenpo, "", false)
	xSql = xSql & " ,MT_店舗選択表示"
	xSql = xSql &  " where A_日別売上F.企業CD = " & aplngKigyoCd
	xSql = xSql &	 " and A_日別売上F.店舗CD = " & apstrSelTenpoTxt
	xSql = xSql &	 " and A_日別売上F.売上日 = '" & agstrDate & "'"
	xSql = xSql &	 " and MT_店舗選択表示.表示企業CD = A_日別売上F.企業CD"
	xSql = xSql &	 " and MT_店舗選択表示.表示店舗CD = A_日別売上F.店舗CD"
	xSql = xSql &	 " and MT_店舗選択表示.表示店舗区分 = 0"

	select case cfMkArraySearchData(xSql,apvalTblCnt,xvalTblDataHeader,false)
	case SQL_NG
	'エラー
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "Kensaku(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	end select		
	
	'■取得データより表示用にデータ形成
	for xIdx = 0 to xRow
		if apvalTblCnt = 0 then
			xStr1 = split(xStr,",")
			
			redim preserve apvalTblDataHeader(4,xRow)
			apvalTblDataHeader(0,xIdx) = cfIIf(xIdx = 0,"総売上",cfIIf(xIdx = 1, "純売上",""))
			apvalTblDataHeader(1,xIdx) = 0
			apvalTblDataHeader(2,xIdx) = xStr1(xIdx)
			apvalTblDataHeader(3,xIdx) = 0
			apvalTblDataHeader(4,xIdx) = 0
		else
			redim preserve apvalTblDataHeader(4,xRow)
			apvalTblDataHeader(0,xIdx) = xvalTblDataHeader(0 + (5 * xIdx), 0)
			apvalTblDataHeader(1,xIdx) = xvalTblDataHeader(1 + (5 * xIdx), 0)
			apvalTblDataHeader(2,xIdx) = xvalTblDataHeader(2 + (5 * xIdx), 0)
			apvalTblDataHeader(3,xIdx) = xvalTblDataHeader(3 + (5 * xIdx), 0)
			apvalTblDataHeader(4,xIdx) = xvalTblDataHeader(4 + (5 * xIdx), 0)
		end if
	next
	
	afGetDataHeader = true
	
end function

Function afGetDataMeisai()
'************************************************************************
'*  関数名　　: Function afGetDataMeisai
'*  機能概要　: 実績データ(明細部)を取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常/false:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*            : Rev 20.4.13  No.121 支払明細入力の支払内訳名称が消える不具合の改修の件（s-1056） by 廣瀬
'*            : Rev 21.6.4   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx2
Dim xCount
Dim xCol
Dim xRow
Dim xRowSum
Dim xStart
Dim xEnd
Dim xMstDataCnt
Dim xMstDataFlg		'--- ﾏｽﾀﾃﾞｰﾀの有無ﾌﾗｸﾞ（0:ﾃﾞｰﾀあり、1:ﾃﾞｰﾀなし）
Dim xIdxMst			'--- ﾏｽﾀ設定ありデータの場合のｲﾝﾃﾞｯｸｽ
Dim xKaisuSum
Dim xKingakuSum
Dim xMeisaiF2Flg    '--- 0:明細42まで表示  1:43～99も表示

Dim xDataTableNm
Dim xDataTableNm2
Dim xMstTableNm
Dim xMstTableNm2
Dim xWhere
Dim xWhere2

'--- 明細表示データ格納変数
Dim xvalTblDataMeisai()
Dim xvalTblDataMeisai2()
Dim xvalTblDataMeisaiMst()
Dim xvalTblCnt
Dim xvalTblCnt2
Dim xvalTblCntMst


	afGetDataMeisai = false
	
	xRow = 0
	erase xvalTblDataMeisai
	erase xvalTblDataMeisaiMst
	
	'--- 入力区分
	select case apintInputKbn
	case 1
		xDataTableNm  = "A_日別値引明細F"
		xMstTableNm   = "M_値引区分"
		xDataTableNm2 = "A_日別値引明細F2"
		xMstTableNm2  = "M_値引区分2"
		
		xIdx2 = P_CON_SHUBETU_NW -1
''		redim apvalTblDataHeaderMeiSum(1, xIdx)
		
		xRow   = P_CON_INDEX_END_NW1	'--- 項目数の最大
		xStart = P_CON_INDEX_END_NW + 1	'--- 実績ﾃｰﾌﾞﾙ2の項目の始まり
		xEnd   = P_CON_INDEX_END_NW		'--- 実績ﾃｰﾌﾞﾙの項目数の終わり
	case 2
		xStr  = "支払内訳"
		xDataTableNm  = "A_日別売上支払明細F"
		xMstTableNm   = "M_売上区分"
		xDataTableNm2 = "A_日別売上支払明細F2"
		xMstTableNm2  = "M_売上区分2"

		xIdx2 = P_CON_SHUBETU_S -1
''		redim apvalTblDataHeaderMeiSum(1, xIdx)
        xMeisaiF2Flg = afGetMeisaiF2Flg()
        If xMeisaiF2Flg = 0 Then
		    xRow   = P_CON_INDEX_END_S1		'--- 項目数の最大
        Else
            xRow   = P_CON_INDEX_END_S2		'--- 項目数の最大
        End If
		xStart = P_CON_INDEX_END_S + 1	'--- 実績ﾃｰﾌﾞﾙ2の項目の始まり
		xEnd   = P_CON_INDEX_END_S		'--- 実績ﾃｰﾌﾞﾙの項目数の終わり
	end select

	'--- 各種別合計値の初期値ｾｯﾄ
		redim apvalTblDataHeaderMeiSum(1, xIdx2)
	for xIdx = 0 to xIdx2
		apvalTblDataHeaderMeiSum(0, xIdx) = 0
		apvalTblDataHeaderMeiSum(1, xIdx) = 0
	next		
	
'■マスタデータ取得
	xSql =""
	xSql = xSql & " select " & afMakeMstKoumoku()
	xSql = xSql & " from " & xMstTableNm & " WITH(NOLOCK), MT_店舗選択表示 WITH(NOLOCK)"
	xSql = xSql &  " where " & xMstTableNm & ".企業CD = " & aplngKigyoCd
	xSql = xSql &	 " and " & xMstTableNm & ".店舗CD = " & apstrSelTenpoTxt
	xSql = xSql &	 " and MT_店舗選択表示.表示企業CD  = " & xMstTableNm & ".企業CD"
	xSql = xSql &	 " and MT_店舗選択表示.表示店舗CD  = " & xMstTableNm & ".店舗CD"
	xSql = xSql &	 " and MT_店舗選択表示.表示店舗区分 = 0"
	xSql = xSql & " union"
	xSql = xSql & " select " & afMakeMstKoumoku()
	xSql = xSql & " from " & xMstTableNm2 & " WITH(NOLOCK), MT_店舗選択表示 WITH(NOLOCK)"
	xSql = xSql &  " where " & xMstTableNm2 & ".企業CD = " & aplngKigyoCd
	xSql = xSql &	 " and " & xMstTableNm2 & ".店舗CD = " & apstrSelTenpoTxt
	xSql = xSql &	 " and MT_店舗選択表示.表示企業CD  = " & xMstTableNm2 & ".企業CD"
	xSql = xSql &	 " and MT_店舗選択表示.表示店舗CD  = " & xMstTableNm2 & ".店舗CD"
	xSql = xSql &	 " and MT_店舗選択表示.表示店舗区分 = 0"

	select case cfMkArraySearchData(xSql,xvalTblCntMst,xvalTblDataMeisaiMst,false)
	case SQL_NG
	'エラー
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetDataMeisai(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function

	case SQL_DATA_NONE
	'--- データなしの場合、企業基本設定（店舗CD = 0）の設定をみる
		xSql =""
		xSql = xSql & " select " & afMakeMstKoumoku()
		xSql = xSql & " from " & xMstTableNm & " WITH(NOLOCK)"
		xSql = xSql &  " where " & xMstTableNm & ".企業CD = " & aplngKigyoCd
		xSql = xSql &	 " and " & xMstTableNm & ".店舗CD = 0"	
		xSql = xSql & " union"
		xSql = xSql & " select " & afMakeMstKoumoku()
		xSql = xSql & " from " & xMstTableNm2 & " WITH(NOLOCK)"
		xSql = xSql &  " where " & xMstTableNm2 & ".企業CD = " & aplngKigyoCd
		xSql = xSql &	 " and " & xMstTableNm2 & ".店舗CD = 0"

		select case cfMkArraySearchData(xSql,xvalTblCntMst,xvalTblDataMeisaiMst,false)
		case SQL_NG
		'エラー
			apintError = SQL_NG
			call csOutputLogTxt(err.number, "afGetDataMeisai(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			exit function
		end select
	end select

'■実績データ取得(テーブル1)
	xSql =""
	xSql = xSql & " select " & afMakeDataKoumoku(0,0,0)
	xSql = xSql & " from " & xDataTableNm & " WITH(NOLOCK), MT_店舗選択表示 WITH(NOLOCK)"
	xSql = xSql & " where " & xDataTableNm & ".企業CD = " & aplngKigyoCd
	xSql = xSql &	" and " & xDataTableNm & ".店舗CD = " & apstrSelTenpoTxt
	xSql = xSql &	" and " & xDataTableNm & ".売上日 = '" & agstrDate & "'"
	xSql = xSql &	" and MT_店舗選択表示.表示企業CD  = " & xDataTableNm & ".企業CD"
	xSql = xSql &	" and MT_店舗選択表示.表示店舗CD  = " & xDataTableNm & ".店舗CD"
	xSql = xSql &	" and MT_店舗選択表示.表示店舗区分 = 0"

	select case cfMkArraySearchData(xSql,xvalTblCnt,xvalTblDataMeisai,false)
	case SQL_NG
	'エラー
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetDataMeisai(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	end select		

'■実績データ取得(テーブル2)
	xSql =""
	xSql = xSql & " select " & afMakeDataKoumoku(1,0,xMeisaiF2Flg)
	xSql = xSql & " from " & xDataTableNm2 & " WITH(NOLOCK), MT_店舗選択表示 WITH(NOLOCK)"
	xSql = xSql & " where " & xDataTableNm2 & ".企業CD = " & aplngKigyoCd
	xSql = xSql &	" and " & xDataTableNm2 & ".店舗CD = " & apstrSelTenpoTxt
	xSql = xSql &	" and " & xDataTableNm2 & ".売上日 = '" & agstrDate & "'"
	xSql = xSql &	" and MT_店舗選択表示.表示企業CD  = " & xDataTableNm2 & ".企業CD"
	xSql = xSql &	" and MT_店舗選択表示.表示店舗CD  = " & xDataTableNm2 & ".店舗CD"
	xSql = xSql &	" and MT_店舗選択表示.表示店舗区分 = 0"

	select case cfMkArraySearchData(xSql,xvalTblCnt2,xvalTblDataMeisai2,false)
	case SQL_NG
	'エラー
		apintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetDataMeisai(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	end select		
	
	'--- ﾏｽﾀ設定”あり”でﾏｽﾀﾃﾞｰﾀが存在しない場合
	if apintMst = 1 and not(xvalTblCntMst > 0) then
		apintError = SQL_DATA_NONE
		exit function
	end if
	
'■取得データより表示用にデータ形成
	xMstDataCnt	 = 0
	xIdxMst = 0
	
	'--- 値割引明細で、ﾏｽﾀﾃﾞｰﾀなしかPOS区分=1(POS:NEC)以外は単品値引情報の表示なし
	apintTanpinFlg = 0
	if apintInputKbn = 1 then
		if xvalTblCntMst > 0 then 
			if xvalTblDataMeisaiMst(P_CON_INDEX_POSKBN, 0) <> "1" then
				apintTanpinFlg = 1
			end if
		else
			apintTanpinFlg = 1
		end if
	end if
		
	for xIdx = 0 to xRow
		
		xMstDataFlg = 0
		'--- ﾏｽﾀありか全てでﾃﾞｰﾀ格納変数のｲﾝﾃﾞｯｸｽを操作
		select case apintMst
		case 1	'--- ﾏｽﾀあり
			xIdx2 = xIdxMst
		case 2	'--- 全て
			xIdx2 = xIdx
		end select

	'■ﾏｽﾀ部
		'--- ﾏｽﾀ設定が”全て”の場合
		if apintMst = 2 then
			'--- 初期値をｾｯﾄし、データがあれば上書きとする
			redim preserve apvalTblDataMeisaiMst(2,xIdx2)
			apvalTblDataMeisaiMst(P_CON_INDEX_CODE,xIdx2) = xIdx2
			'--- 単品値引情報の場合
			if xIdx = 0 and apintInputKbn = 1 and apintTanpinFlg = 0 then
				apvalTblDataMeisaiMst(P_CON_INDEX_KUBUN,xIdx2) = 0	'--- 単品値引
			elseif apintInputKbn = 2 then
				apvalTblDataMeisaiMst(P_CON_INDEX_KUBUN,xIdx2) = 6	'--- その他
			else
				apvalTblDataMeisaiMst(P_CON_INDEX_KUBUN,xIdx2) = 2	'--- 値引
			end if
			apvalTblDataMeisaiMst(P_CON_INDEX_FIELDNM,xIdx2) = ""
		end if
			
		'--- ﾏｽﾀﾃﾞｰﾀが存在する場合
		if xvalTblCntMst > 0 and xvalTblCntMst > xMstDataCnt then

			'--- 区分CDが一致する場合ﾃﾞｰﾀｾｯﾄ(ﾏｽﾀﾃｰﾌﾞﾙ)
			if xIdx = cint(xvalTblDataMeisaiMst(P_CON_INDEX_CODE,xMstDataCnt)) then
				
				'--- ﾏｽﾀ設定が”あり”の場合
				if apintMst = 1 then
					redim preserve apvalTblDataMeisaiMst(2,xIdx2)
				end if
				
				apvalTblDataMeisaiMst(P_CON_INDEX_CODE,xIdx2) = xvalTblDataMeisaiMst(P_CON_INDEX_CODE, xMstDataCnt)
				apvalTblDataMeisaiMst(P_CON_INDEX_KUBUN,xIdx2) = xvalTblDataMeisaiMst(P_CON_INDEX_KUBUN, xMstDataCnt)
				apvalTblDataMeisaiMst(P_CON_INDEX_FIELDNM,xIdx2) = xvalTblDataMeisaiMst(P_CON_INDEX_FIELDNM, xMstDataCnt)
					
				'--- ｲﾝﾃﾞｯｸｽのｶｳﾝﾄUP
				xMstDataCnt = xMstDataCnt + 1	
				xIdxMst = xIdxMst + 1
					
			else
				'--- ﾏｽﾀ設定が”あり”の場合
				if apintMst = 1 then
					xMstDataFlg = 1	'--- ﾏｽﾀﾃﾞｰﾀなし
				end if
			end if
		elseif apintMst = 1 then
			xMstDataFlg = 1	'--- ﾏｽﾀﾃﾞｰﾀなし
		end if

	'■実績ﾃﾞｰﾀ部		
		'--- ﾏｽﾀﾃﾞｰﾀなしの場合、実績ﾃﾞｰﾀのｾｯﾄなし
		if xMstDataFlg = 0 then
			'--- 初期値をｾｯﾄし、データがあれば上書き
			redim preserve apvalTblDataMeisai(1,xIdx2)
			apvalTblDataMeisai(0,xIdx2) = 0
			apvalTblDataMeisai(1,xIdx2) = 0		

			'--- A_日別値引明細F or A_日別売上支払明細F
			if xvalTblCnt > 0 and xIdx <= xEnd then
				xCount = (xIdx * 2) ''+ P_CON_INDEX_START
				redim preserve apvalTblDataMeisai(1,xIdx2)
				apvalTblDataMeisai(0,xIdx2) = cfiif(isnull(xvalTblDataMeisai(xCount, 0)), 0, xvalTblDataMeisai(xCount, 0))
				apvalTblDataMeisai(1,xIdx2) = cfiif(isnull(xvalTblDataMeisai(xCount + 1,0)), 0 , xvalTblDataMeisai(xCount + 1, 0))
			end if

			'--- A_日別値引明細F2 or A_日別売上支払明細F2
			if xvalTblCnt2 > 0 and xIdx >= xStart then
				xCount = ((xIdx - xStart)* 2) ''+ P_CON_INDEX_START
				redim preserve apvalTblDataMeisai(1,xIdx2)
				apvalTblDataMeisai(0,xIdx2) = cfiif(isnull(xvalTblDataMeisai2(xCount, 0)), 0, xvalTblDataMeisai2(xCount, 0))
				apvalTblDataMeisai(1,xIdx2) = cfiif(isnull(xvalTblDataMeisai2(xCount + 1, 0)), 0, xvalTblDataMeisai2(xCount + 1, 0))
			end if
			
			'--- ﾍｯﾀﾞ部表示の合計値を計算
            select case apintInputKbn
            case 1
			    select case cint(apvalTblDataMeisaiMst(1,xIdx2))
			    case 1		'--- 割引
				    xRowSum = 0
			    case 0, 2	'--- (単品)値引
				    xRowSum = 1
			    case 3		'--- 販促券
				    xRowSum = 2
			    end select
            case 2
			    select case cint(apvalTblDataMeisaiMst(1,xIdx2))
                case 0      '--- 現金
                    xRowSum = 0
			    case 1		'--- ｸﾚｼﾞｯﾄ
				    xRowSum = 1
			    case 2  	'--- 金券
				    xRowSum = 2
			    case 3		'--- ｸｰﾎﾟﾝ釣あり
				    xRowSum = 3
			    case 4		'--- ｸｰﾎﾟﾝ釣なし
				    xRowSum = 4
			    case 5		'--- 掛売
				    xRowSum = 5
			    case 6		'--- その他
				    xRowSum = 6
			    end select
            end select
			
			apvalTblDataHeaderMeiSum(0, xRowSum) = apvalTblDataHeaderMeiSum(0, xRowSum)   + clng(apvalTblDataMeisai(0,xIdx2))
			apvalTblDataHeaderMeiSum(1, xRowSum) = apvalTblDataHeaderMeiSum(1, xRowSum) + clng(apvalTblDataMeisai(1,xIdx2))
			
		end if
	next
	
	afGetDataMeisai = true
	
end function

function afMain_Update
'************************************************************************
'*  関数名　　: function afMain_Update() 
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx2
Dim xCount
Dim xCol
Dim xRow
Dim xStart
Dim xEnd
Dim xMsgFlg

Dim xDataTableNm

	afMain_Update = False

	apintMeisaiCnt  = request("hidMeisaiCnt") + 1 '--- 明細件数
	apstrUpdateTime = cfSetdatetime()			  '--- 更新日付
	xMsgFlg = 0
	apintUpdateIndex = 0
	
'■登録/更新処理
	objConn.BeginTrans '-- ﾄﾗﾝｻﾞｸｼｮﾝ開始

	for xIdx = 0 to 1

		'--- 入力区分
		select case apintInputKbn
		case 1
			select case xIdx
			case 0
				xDataTableNm  = "A_日別値引明細F"
			case 1
				xDataTableNm = "A_日別値引明細F2"
			end select
		case 2
			select case xIdx
			case 0
				xDataTableNm  = "A_日別売上支払明細F"
			case 1
				xDataTableNm = "A_日別売上支払明細F2"
			end select
		end select

		'--- ﾏｽﾀ設定
		select case apintMst
		case 1	'--- あり

			Select Case afSearchExist(xDataTableNm)
			Case SQL_NG
			'--- ｴﾗｰ
				objConn.RollbackTrans
				Exit Function
			Case SQL_DATA_NONE
				'--- 登録
				If Not afInsertData(xDataTableNm,xIdx) Then
					objConn.RollbackTrans
					Exit Function
				End If
''				apintErrCd = 20
			Case SQL_SUCCESS
				'--- 更新
				If Not afUpdateData(xDataTableNm,xIdx) Then
					objConn.RollbackTrans
					Exit Function
				End If
''				apintErrCd = 21
			End Select

		case 2	'--- 全て
		
			'--- 登録
			If Not afInsertData(xDataTableNm,xIdx) Then
				objConn.RollbackTrans
				Exit Function
			End If
		
		end select
	next

	objConn.CommitTrans '--- ｺﾐｯﾄ
	apintErrCd = 21

	afMain_Update = True

end function

Function afSearchExist(pDataTableNm)
'************************************************************************
'*  関数名　　　: Function afSearchExist()
'*  機能概要　　: ﾃﾞｰﾀ存在ﾁｪｯｸ
'*  引数　　　　: pDataTableNm : ﾃｰﾌﾞﾙ名
'*  戻り値　　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:ｴﾗｰ
'*  備考　　　　: 
'*  更新履歴　  : Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim xSql
Dim xData
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT 企業CD"
	xSql = xSql & "   FROM " & pDataTableNm
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 店舗CD = " & apstrSelTenpoCd
	xSql = xSql & "    AND 売上日 = '" & apstrSelDate & "'"
	'ﾃﾞｰﾀ検索処理
	xResult = cfGetSearchData(xSql,xData,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afSearchExist(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = 99
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select
	
	'戻り値ｾｯﾄ
	afSearchExist = xResult	

End Function

Function afUpdateData(pDataTableNm,pLvl)
'************************************************************************
'*  関数名　　　: Function afUpdateData()
'*  機能概要　　: ﾃﾞｰﾀ更新処理(Update)
'*  引数　　　　: pDataTableNm:対象ﾃｰﾌﾞﾙ名
'*		　　　　: pLvl		  :取得ﾃｰﾌﾞﾙの区別(1:ﾃｰﾌﾞﾙ名、2:ﾃｰﾌﾞﾙ名2)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.13 新規作成 by takaki
'************************************************************************
Dim xSql
Dim xIdx
Dim xCode	'--- ｺｰﾄﾞ
Dim xStart
Dim xEnd

On Error Resume Next

	afUpdateData = False

	'--- 入力区分
	select case apintInputKbn
	case 1		'--- 値割引
		xStart = P_CON_INDEX_END_NW +1
		xEnd   = P_CON_INDEX_END_NW
	case 2		'--- 支払
		xStart = P_CON_INDEX_END_S +1
		xEnd   = P_CON_INDEX_END_S
	end select
	
	xSql = ""
	xSql = xSql & " UPDATE " & pDataTableNm & " SET "

	'--- ｺｰﾄﾞが一致するとき取得ﾃﾞｰﾀをｾｯﾄ
	for xIdx = 0 to apintMeisaiCnt - 1
	
		xCode = cint(request("hidCode" & xIdx))
		
		'--- ﾃﾞｰﾀｾｯﾄ対象かを判断
		if (pLvl = 0 and xcode <= xEnd) or (pLvl = 1 and xCode >= xStart) then
			'--- 入力区分
			select case apintInputKbn
			case 1		'--- 値割引

				if xCode = 0 then
					xSql = xSql & " 単品値引回数 = " & clng(request("hidKaisu" & xIdx)) & ","
					xSql = xSql & " 単品値引金額 = " & clng(request("hidKingaku" & xIdx)) & ","
				else
					xSql = xSql & " 値引" & xCode & "回数 = " & clng(request("hidKaisu" & xIdx)) & ","
					xSql = xSql & " 値引" & xCode & "金額 = " & clng(request("hidKingaku" & xIdx)) & ","
				end if

			case 2		'--- 支払
				xSql = xSql & " 計" & xCode & "回数 = " & clng(request("hidKaisu" & xIdx)) & ","
				xSql = xSql & " 計" & xCode & "金額 = " & clng(request("hidKingaku" & xIdx)) & ","
			end select
		end if
	next
	
	xSql = xSql & " ﾕｰｻﾞID = '" & apstrLogonUserId & "',"
	xSql = xSql & " 更新日付 = '" & apstrUpdateTime & "'"

	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & apstrSelTenpoCd
	xSql = xSql & "   AND 売上日 = '" & apstrSelDate & "'"

	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afUpdateData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		apintErrCd = 99
		Exit Function
	End If
	
	afUpdateData = True

End Function

Function afInsertData(pDataTableNm,pLvl)
'************************************************************************
'*  関数名　　　: Function afInsertData()
'*  機能概要　　: ﾃﾞｰﾀの登録処理(Delete ⇒ Insert)
'*  引数　　　　: pDataTableNm:対象ﾃｰﾌﾞﾙ名
'*		　　　　: pLvl		  :取得ﾃｰﾌﾞﾙの区別(1:ﾃｰﾌﾞﾙ名、2:ﾃｰﾌﾞﾙ名2)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.13 新規作成 by takaki
'*              : Rev 21.6.4   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Dim xSql
Dim xIdx
''Dim xCount
Dim xStart	 '--- 実績ﾃｰﾌﾞﾙ2の項目の始まり
Dim xEnd	 '--- 実績ﾃｰﾌﾞﾙの項目数の終わり
Dim xIdxCtrl 

Dim xDataTableNm
Dim xDataTableNm2
Dim xMeisaiF2Flg    '--- 0:明細42まで表示  1:43～99も表示

On Error Resume Next

	afInsertData = False

	'--- 入力区分
	select case apintInputKbn
	case 1		'--- 値割引
''		xIdxCtrl = apintMeisaiCnt - P_CON_INDEX_END_NW1	'--- 単品値割引の有無でｲﾝﾃﾞｯｸｽをｺﾝﾄﾛｰﾙ
		select case pLvl
		case 0
			xStart = 0
			xEnd   = P_CON_INDEX_END_NW'' + xIdxCtrl
		case 1
			xStart = P_CON_INDEX_END_NW + 1
			'--- ﾏｽﾀ設定条件で登録ﾃﾞｰﾀの件数を判断
''			select case apintMst
''			case 1	'--- ﾏｽﾀあり
''				xEnd   = apintMeisaiCnt		
''			case 2	'--- 全て
				xEnd   = P_CON_INDEX_END_NW1		
''			end select
		end select
	case 2		'--- 支払
		select case pLvl
		case 0
			xStart = 0
			xEnd   = P_CON_INDEX_END_S
		case 1
			xStart = P_CON_INDEX_END_S + 1
			'--- ﾏｽﾀ設定条件で登録ﾃﾞｰﾀの件数を判断
''			select case apintMst
''			case 1	'--- ﾏｽﾀあり
''				xEnd   = apintMeisaiCnt		
''			case 2	'--- 全て
                xMeisaiF2Flg = afGetMeisaiF2Flg()
		        If xMeisaiF2Flg = 0 Then
				    xEnd   = P_CON_INDEX_END_S1		
                Else
                    xEnd   = P_CON_INDEX_END_S2
                End If
''			end select
		end select
	end select

	'■DELETE
	xSql = ""
	xSql = xSql & " DELETE FROM " & pDataTableNm
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 店舗CD = " & apstrSelTenpoCd
	xSql = xSql & "    AND 売上日 = '" & apstrSelDate & "'"
	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afInsertData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		apintErrCd = 99
		Exit Function
	End If

''	xCount = 0''xStart
	
	'■INSERT
	xSql = ""
	xSql = xSql & " INSERT INTO " & pDataTableNm & "("
	xSql = xSql & afMakeDataKoumoku(pLvl,1,xMeisaiF2Flg)
	xSql = xSql & " )VALUES("
	xSql = xSql & aplngKigyoCd & ", " & apstrSelTenpoCd & ", '" & apstrSelDate & "'"

	for xIdx = xStart to xEnd 
''		'--- ｺｰﾄﾞが一致するとき取得ﾃﾞｰﾀをｾｯﾄ
		if xIdx = cint(request("hidCode" & apintUpdateIndex)) then			
			xSql = xSql & " ," & clng(request("hidKaisu" & apintUpdateIndex))
			xSql = xSql & " ," & clng(request("hidKingaku" & apintUpdateIndex))
			
			apintUpdateIndex = apintUpdateIndex + 1
		else
''			'--- 値割引明細Fの場合、単品値割引を初期値ｾｯﾄ
''			if apintInputKbn = 1 and pLvl = 0 then
				xSql = xSql & ", 0, 0"
''			end if
		end if
	next
	xSql = xSql & " ,'" & apstrLogonUserId & "', '" & apstrUpdateTime & "')"

	objConn.execute xSql

	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afInsertData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		apintErrCd = 99
		Exit Function
	End If

	afInsertData = True

End Function

Function afMakeMstKoumoku()
'************************************************************************
'*  関数名　　　: Function afMakeMstKoumoku()
'*  機能概要　　: 対象ﾃｰﾌﾞﾙ項目名の取得(ﾏｽﾀﾃﾞｰﾀ)
'*  引数　　　　: なし
'*  戻り値　　　: 項目名のSQL
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.13 新規作成 by takaki
'************************************************************************
Dim xsql

	afMakeMstKoumoku = ""
	
	select case apintInputKbn
	case 1		'--- M_値引区分、M_値引区分2
		xsql = xsql & " 値引区分CD, 値引区分, 項目名, POS区分"
				
	case 2		'--- M_売上区分、M_売上区分2
		xsql = xsql & " 売上区分CD, 売上区分, 支払項目名, POS区分"
		
	end select

	afMakeMstKoumoku = xsql
	
end function

Function afMakeDataKoumoku(pLvl,pMode,xMeisaiF2Flg)
'************************************************************************
'*  関数名　　　: Function afMakeDataKoumoku()
'*  機能概要　　: 対象ﾃｰﾌﾞﾙ項目名の取得(実績ﾃﾞｰﾀ)
'*  引数　　　　: pLvl :取得ﾃｰﾌﾞﾙの区別(0:ﾃｰﾌﾞﾙ名、1:ﾃｰﾌﾞﾙ名2)
'*		　　　　: pMode:処理ﾓｰﾄﾞ(0:select、1:insert)
'*  戻り値　　　: 項目名のSQL
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.13 新規作成 by takaki
'*              : Rev 21.6.4   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
Dim xsql

	afMakeDataKoumoku = ""
	
	select case apintInputKbn
	case 1
		select case pLvl
		case 0		'--- A_日別値引明細F
			if pMode = 1 then
				xsql = xsql & " 企業CD, 店舗CD, 売上日,"
			end if
			xsql = xsql & " 単品値引回数, 単品値引金額, 値引1回数,  値引1金額,  値引2回数,  値引2金額,  値引3回数,  値引3金額,"
			xsql = xsql & " 値引4回数,    値引4金額,    値引5回数,  値引5金額,  値引6回数,  値引6金額,  値引7回数,  値引7金額,"
			xsql = xsql & " 値引8回数,    値引8金額,    値引9回数,  値引9金額,  値引10回数, 値引10金額, 値引11回数, 値引11金額,"
			xsql = xsql & " 値引12回数,   値引12金額,   値引13回数, 値引13金額, 値引14回数, 値引14金額, 値引15回数, 値引15金額"
			if pMode = 1 then
				xsql = xsql & ", ﾕｰｻﾞID, 更新日付"
			end if
		case 1		'--- A_日別値引明細F2
			if pMode = 1 then
				xsql = xsql & " 企業CD, 店舗CD, 売上日,"
			end if
			xsql = xsql & " 値引16回数, 値引16金額, 値引17回数, 値引17金額, 値引18回数, 値引18金額, 値引19回数, 値引19金額,"
			xsql = xsql & " 値引20回数, 値引20金額, 値引21回数, 値引21金額, 値引22回数, 値引22金額, 値引23回数, 値引23金額,"
			xsql = xsql & " 値引24回数, 値引24金額, 値引25回数, 値引25金額, 値引26回数, 値引26金額, 値引27回数, 値引27金額,"
			xsql = xsql & " 値引28回数, 値引28金額, 値引29回数, 値引29金額, 値引30回数, 値引30金額, 値引31回数, 値引31金額,"
			xsql = xsql & " 値引32回数, 値引32金額, 値引33回数, 値引33金額, 値引34回数, 値引34金額, 値引35回数, 値引35金額,"
			xsql = xsql & " 値引36回数, 値引36金額, 値引37回数, 値引37金額, 値引38回数, 値引38金額, 値引39回数, 値引39金額,"
			xsql = xsql & " 値引40回数, 値引40金額, 値引41回数, 値引41金額, 値引42回数, 値引42金額, 値引43回数, 値引43金額,"
			xsql = xsql & " 値引44回数, 値引44金額, 値引45回数, 値引45金額, 値引46回数, 値引46金額, 値引47回数, 値引47金額,"
			xsql = xsql & " 値引48回数, 値引48金額, 値引49回数, 値引49金額, 値引50回数, 値引50金額, 値引51回数, 値引51金額,"
			xsql = xsql & " 値引52回数, 値引52金額, 値引53回数, 値引53金額, 値引54回数, 値引54金額, 値引55回数, 値引55金額,"
			xsql = xsql & " 値引56回数, 値引56金額, 値引57回数, 値引57金額, 値引58回数, 値引58金額, 値引59回数, 値引59金額,"
			xsql = xsql & " 値引60回数, 値引60金額, 値引61回数, 値引61金額, 値引62回数, 値引62金額, 値引63回数, 値引63金額,"
			xsql = xsql & " 値引64回数, 値引64金額, 値引65回数, 値引65金額, 値引66回数, 値引66金額, 値引67回数, 値引67金額,"
			xsql = xsql & " 値引68回数, 値引68金額, 値引69回数, 値引69金額, 値引70回数, 値引70金額, 値引71回数, 値引71金額,"
			xsql = xsql & " 値引72回数, 値引72金額, 値引73回数, 値引73金額, 値引74回数, 値引74金額, 値引75回数, 値引75金額,"
			xsql = xsql & " 値引76回数, 値引76金額, 値引77回数, 値引77金額, 値引78回数, 値引78金額, 値引79回数, 値引79金額,"
			xsql = xsql & " 値引80回数, 値引80金額, 値引81回数, 値引81金額, 値引82回数, 値引82金額, 値引83回数, 値引83金額,"
			xsql = xsql & " 値引84回数, 値引84金額, 値引85回数, 値引85金額, 値引86回数, 値引86金額, 値引87回数, 値引87金額,"
			xsql = xsql & " 値引88回数, 値引88金額, 値引89回数, 値引89金額, 値引90回数, 値引90金額, 値引91回数, 値引91金額"
			if pMode = 1 then
				xsql = xsql & ", ﾕｰｻﾞID, 更新日付"
			end if
		end select
				
	case 2
		select case pLvl
		case 0		'--- A_日別売上支払明細F
			if pMode = 1 then
				xsql = xsql & " 企業CD, 店舗CD, 売上日,"
			end if
			xsql = xsql & " 計0回数,  計0金額,  計1回数,  計1金額,  計2回数,  計2金額,  計3回数,  計3金額,  計4回数,  計4金額,"
			xsql = xsql & " 計5回数,  計5金額,  計6回数,  計6金額,  計7回数,  計7金額,  計8回数,  計8金額,  計9回数,  計9金額,"
			xsql = xsql & " 計10回数, 計10金額, 計11回数, 計11金額, 計12回数, 計12金額, 計13回数, 計13金額, 計14回数, 計14金額,"
			xsql = xsql & " 計15回数, 計15金額, 計16回数, 計16金額, 計17回数, 計17金額, 計18回数, 計18金額, 計19回数, 計19金額,"
			xsql = xsql & " 計20回数, 計20金額, 計21回数, 計21金額"
			if pMode = 1 then
				xsql = xsql & ", ﾕｰｻﾞID, 更新日付"
			end if

		case 1		'--- A_日別売上支払明細F2
			if pMode = 1 then
				xsql = xsql & " 企業CD, 店舗CD, 売上日,"
			end if
			xsql = xsql & " 計22回数, 計22金額, 計23回数, 計23金額, 計24回数, 計24金額, 計25回数, 計25金額, 計26回数, 計26金額,"
			xsql = xsql & " 計27回数, 計27金額, 計28回数, 計28金額, 計29回数, 計29金額, 計30回数, 計30金額, 計31回数, 計31金額,"
			xsql = xsql & " 計32回数, 計32金額, 計33回数, 計33金額, 計34回数, 計34金額, 計35回数, 計35金額, 計36回数, 計36金額,"
			xsql = xsql & " 計37回数, 計37金額, 計38回数, 計38金額, 計39回数, 計39金額, 計40回数, 計40金額, 計41回数, 計41金額,"
			xsql = xsql & " 計42回数, 計42金額"

            If xMeisaiF2Flg = 1 Then
			    xsql = xsql & " ,"
			    xsql = xsql & " 計43回数, 計43金額, 計44回数, 計44金額, 計45回数, 計45金額, 計46回数, 計46金額, 計47回数, 計47金額,"
			    xsql = xsql & " 計48回数, 計48金額, 計49回数, 計49金額, 計50回数, 計50金額, 計51回数, 計51金額, 計52回数, 計52金額,"
			    xsql = xsql & " 計53回数, 計53金額, 計54回数, 計54金額, 計55回数, 計55金額, 計56回数, 計56金額, 計57回数, 計57金額,"
			    xsql = xsql & " 計58回数, 計58金額, 計59回数, 計59金額, 計60回数, 計60金額, 計61回数, 計61金額, 計62回数, 計62金額,"
			    xsql = xsql & " 計63回数, 計63金額, 計64回数, 計64金額, 計65回数, 計65金額, 計66回数, 計66金額, 計67回数, 計67金額,"
			    xsql = xsql & " 計68回数, 計68金額, 計69回数, 計69金額, 計70回数, 計70金額, 計71回数, 計71金額, 計72回数, 計72金額,"
			    xsql = xsql & " 計73回数, 計73金額, 計74回数, 計74金額, 計75回数, 計75金額, 計76回数, 計76金額, 計77回数, 計77金額,"
			    xsql = xsql & " 計78回数, 計78金額, 計79回数, 計79金額, 計80回数, 計80金額, 計81回数, 計81金額, 計82回数, 計82金額,"
			    xsql = xsql & " 計83回数, 計83金額, 計84回数, 計84金額, 計85回数, 計85金額, 計86回数, 計86金額, 計87回数, 計87金額,"
			    xsql = xsql & " 計88回数, 計88金額, 計89回数, 計89金額, 計90回数, 計90金額, 計91回数, 計91金額, 計92回数, 計92金額,"
			    xsql = xsql & " 計93回数, 計93金額, 計94回数, 計94金額, 計95回数, 計95金額, 計96回数, 計96金額, 計97回数, 計97金額,"
			    xsql = xsql & " 計98回数, 計98金額, 計99回数, 計99金額"
            End If
			if pMode = 1 then
				xsql = xsql & ", ﾕｰｻﾞID, 更新日付"
			end if
		end select
		
	end select

	afMakeDataKoumoku = xsql
	
end function

Function afIncrement(ByRef vIndex)
'************************************************************************
'*  関数名      : Function afIncrement
'*  機能概要    : インクリメント（TabIndex付番用）
'*  引数        : vIndex ※参照渡し
'*  戻り値　　　: vIndexに 1 加算した値
'************************************************************************
	vIndex = vIndex + 1
	afIncrement = vIndex
End Function

sub asMeisaiHTML
'************************************************************************
'*  関数名　　: function asMeisaiHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*            : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'************************************************************************
Dim xIdx
Dim xStr
Dim xStr1
Dim xStr2
Dim xRowspan
Dim xColspan
Dim xFlg

Dim xStrKbnNm		'--- 区分の表示名称
Dim xIdxTanpin		'--- 単品情報の表示/非表示によるｲﾝﾃﾞｯｸｽの制御用ｲﾝﾃﾞｯｸｽ

dim dateF
dim apintIndex
	
Dim xYear
Dim xMonth
Dim xDay

Dim xTabIndex
xTabIndex = 0

	'■入力区分で売上日報情報の表示件数制御
	select case apintInputKbn
	case 1	'--- 値割引明細
		xRowspan = P_CON_SHUBETU_NW + 1
	case 2	'--- 支払内訳
		xRowspan = P_CON_SHUBETU_S + 1
	end select	
	
%>
	<div class="divKensakuJyoken" style="height:20px;">
		<table>
			<tr>
				<td class="cell_left">売上日&nbsp;：</td>
				<td class="cell_left" style="padding-left:5px;">
					<% = apstrDateY %>年&nbsp;
					<% = apstrDateM %>月&nbsp;
					<% = apstrDateD %>日&nbsp;
					<% = apstrDateDayNm %></td>
		<%	if apintLogonTenpoKbn = "1" then
		%>		<td class="cell_left" style="padding-left:30px;">店舗名&nbsp;：</td>
				<td class="cell_left" style="padding-left:5px;"><%= apstrTenpoNm %></td>
		<%	end if
		%>		<td class="cell_left" style="padding-left:30px;">入力区分&nbsp;：</td>
		<%	
			'--- 区分別に表示の制御
			select case apintInputKbn
			case 1
				xStr  = "値割引明細"
			case 2
				xStr  = "支払内訳"
			end select
		%>
				<td class="cell_left" style="padding-left:5px;"><%= xStr %></td>
			</tr>
		</table>
	</div>
	<br>
	<form action="default.asp" method="post" name="frmMeisai" onsubmit="return false">
		<table id="tblMain" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width= "80px">
				<col width="100px">
				<col width="100px">
				<col width="130px">
				<col width= "90px">
				<col width= "90px">
				<col width="100px">
				<col width="100px">
			</colgroup>
			<tr>
				<td class="cell_header cell_center" rowspan="<%= xRowspan %>" nowrap>売上日報</td>
				<td class="cell_header cell_center" colspan="3" nowrap></td>
				<td class="cell_header cell_center" colspan="1" nowrap>回数</td>
				<td class="cell_header cell_center" rowspan="1" nowrap>金額</td>
				<td class="cell_header cell_center" colspan="1" nowrap>回数計</td>
				<td class="cell_header cell_center" rowspan="1" nowrap>金額計</td>
			</tr>
			
		<%	xFlg = 0
			for xIdx = 0 to ubound(apvalTblDataHeader,2) %>
			<tr>
		<%		if xIdx < 2 then	%>
					<td class="cell_header cell_center"><%= apvalTblDataHeader(0,xIdx) %></td>
					<td class="cell_field cell_right">  <%= cfKanmaformat(apvalTblDataHeader(1,xIdx)) %></td>
		<%		else
					if xFlg = 0 then
						xRowspan = xRowspan - 3
		%>
						<td class="cell_header cell_center" id="idnull" rowspan="<%= xRowspan %>" colspan="2"><%= apvalTblDataHeader(0,xIdx) %></td>
		<%				xFlg = 1
					end if
				end if
		%>
				<td class="cell_header cell_center"><%= apvalTblDataHeader(2,xIdx) %></td>
				<td name="JissekiKaisuSum<%= xIdx %>"	id="idJissekiKaisuSum<%= xIdx %>"   class="cell_field cell_right">	<%= cfKanmaformat(apvalTblDataHeader(3,xIdx)) %></td>
				<td name="JissekiKingakuSum<%= xIdx %>"	id="idJissekiKingakuSum<%= xIdx %>" class="cell_field cell_right">	<%= cfKanmaformat(apvalTblDataHeader(4,xIdx)) %></td>
				<td class="cell_field cell_right">
					<label id="idKaisuSum<%= xIdx %>"><%= cfKanmaformat(apvalTblDataHeaderMeiSum(0,xIdx)) %></label></td>
				<td class="cell_field cell_right">
					<label id="idKingakuSum<%= xIdx %>"><%= cfKanmaformat(apvalTblDataHeaderMeiSum(1,xIdx)) %></label></td>
			</tr>
		<%	next	%>
		
			<tr>
				<td class="cell_header cell_center" nowrap>ｺｰﾄﾞ</td>
				<td class="cell_header cell_center" nowrap>区分</td>
		<%
			'--- 区分別に表示の制御
			select case apintInputKbn
			case 1
				xStr  = "値割引名称"
				xStr1 = "値割引回数"
				xStr2 = "値割引金額"
			case 2
				xStr  = "支払内訳名称"
				xStr1 = "支払回数"
				xStr2 = "支払金額"
			end select
		%>
				<td class="cell_header cell_center" colspan="4" nowrap><%= xStr %></td>
				<td class="cell_header cell_center" nowrap><%= xStr1 %></td>
				<td class="cell_header cell_center" nowrap><%= xStr2 %></td>
			</tr>
			
		<%	'--- 単品値引情報を表示しない場合、実績ﾃﾞｰﾀの単品値引情報を飛ばすためｲﾝﾃﾞｯｸｽ + 1
			xIdxTanpin = 0
			if apintMst = 2 and apintTanpinFlg = 1 then
				xIdxTanpin = 1
			end if			

			for xIdx = 0 to ubound(apvalTblDataMeisaiMst,2) - xIdxTanpin
		%>
			<tr>
				<td id="idKbnCode<%= xidx %>" class="cell_field cell_right" ><%= apvalTblDataMeisaiMst(0,xIdx + xIdxTanpin) %></td>

		<%			'--- 区分別に表示の制御(1:値割引、2:支払)
				select case cint(apvalTblDataMeisaiMst(1,xIdx + xIdxTanpin))
				case 0
					select case apintInputKbn
                    case 1
					    xStrKbnNm = "単品値引"
                    case 2
                        xStrKbnNm = "現金"
                    end select
				case 1
					select case apintInputKbn
					case 1
						xStrKbnNm = "割引"
					case 2
						xStrKbnNm = "ｸﾚｼﾞｯﾄ"
					end select						
				case 2
					select case apintInputKbn
					case 1
						xStrKbnNm = "値引"
					case 2
						xStrKbnNm = "金券"
					end select
				case 3
					select case apintInputKbn
					case 1
						xStrKbnNm = "販促券"
					case 2
						xStrKbnNm = "ｸｰﾎﾟﾝ(釣銭有)"
					end select
				case 4
					select case apintInputKbn
					case 1
					case 2
						xStrKbnNm = "ｸｰﾎﾟﾝ(釣銭無)"
					end select
				case 5
					select case apintInputKbn
					case 1
					case 2
						xStrKbnNm = "掛売"
					end select
				case 6
					select case apintInputKbn
					case 1
					case 2
						xStrKbnNm = "その他"
					end select
				end select
		%>
				<td class="cell_field cell_center"><%= xStrKbnNm %></td>
				<td class="cell_field cell_lert"  colspan="4"><%= apvalTblDataMeisaiMst(2,xIdx + xIdxTanpin) %></td>
		<%	'--- 入力制御(ﾃｷｽﾄ/ﾗﾍﾞﾙ)
			if not apblnInputable then
		%>		<td class="cell_field cell_right" >
                    <% if cfEqDeviceType(G_CON_DEVICE_PC) then %>
					    <input type="text" name="txtKaisu<%= xIdx %>"	class="txtNum11" maxlength="7"	
					     onchange="afKeisanKaisu(<%= xIdx %>, <%= apvalTblDataMeisaiMst(1,xIdx + xIdxTanpin) %>, <%= apintInputKbn %>);"
					     onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>"
					     value="<%= cfKanmaformat(apvalTblDataMeisai(0,xIdx + xIdxTanpin)) %>">
                    <% else %>
                        <div class="clearfix">
                        <div id="lblKaisu<%= xIdx %>" class="numberArea" style="width:82px"><%= cfKanmaformat(apvalTblDataMeisai(0,xIdx + xIdxTanpin)) %></div>
                        <input type="hidden" id="txtKaisu<%= xIdx %>" name="txtKaisu<%= xIdx %>" value="<%= cfKanmaformat(apvalTblDataMeisai(0,xIdx + xIdxTanpin)) %>" />
                        </div>
                    <% end if %>
		  		</td>
				<td class="cell_field cell_right" >
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
					<input type="text" name="txtKingaku<%= xIdx %>" class="txtNum11" maxlength="11" 
					 onchange="afKeisanKingaku(<%= xIdx %>, <%= apvalTblDataMeisaiMst(1,xIdx + xIdxTanpin) %>, <%= apintInputKbn %>);" 
		             <% if xIdx < ubound(apvalTblDataMeisaiMst,2) - xIdxTanpin then %>
					     onKeyDown="if(event.keyCode==13){afEnterToTab(this)};"
		             <% end if %>
                     value="<%= cfKanmaformat(apvalTblDataMeisai(1,xIdx + xIdxTanpin)) %>" tabindex="<%= (afIncrement(xTabIndex)) %>">
                    <% else %>
                        <div class="clearfix">
                        <div id="lblKingaku<%= xIdx %>" class="numberArea" style="width:82px"><%= cfKanmaformat(apvalTblDataMeisai(1,xIdx + xIdxTanpin)) %></div>
                        <input type="hidden" id="txtKingaku<%= xIdx %>" name="txtKingaku<%= xIdx %>" value="<%= cfKanmaformat(apvalTblDataMeisai(1,xIdx + xIdxTanpin)) %>" />
                        </div>
                    <% end if %>
				</td>
		<%	else
		%>		<td class="cell_field cell_right" ><%= cfKanmaformat(apvalTblDataMeisai(0,xIdx + xIdxTanpin)) %></td>
					<input type="hidden" name="txtKaisu<%= xIdx %>" value="<%= cfKanmaformat(apvalTblDataMeisai(0,xIdx + xIdxTanpin)) %>">
				<td class="cell_field cell_right" ><%= cfKanmaformat(apvalTblDataMeisai(1,xIdx + xIdxTanpin)) %></td>
					<input type="hidden" name="txtKingaku<%= xIdx %>" value="<%= cfKanmaformat(apvalTblDataMeisai(1,xIdx + xIdxTanpin)) %>">
		<%	end if
		next
	%>
		</table>
	<%	'--- 明細部ﾃﾞｰﾀ
		for xIdx = 0 to ubound(apvalTblDataMeisaiMst,2) - xIdxTanpin
	%>
		<input type="hidden" name="hidCode<%= xIdx %>"	  value="<%= apvalTblDataMeisaiMst(0,xIdx + xIdxTanpin) %>">	<!-- ｺｰﾄﾞ -->
		<input type="hidden" name="hidKbnCode<%= xIdx %>" value="<%= apvalTblDataMeisaiMst(1,xIdx + xIdxTanpin) %>">	<!-- 区分ｺｰﾄﾞ -->
		<input type="hidden" name="hidKaisu<%= xIdx %>"	  value="<%= apvalTblDataMeisai(0,xIdx + xIdxTanpin) %>">		<!-- 回数 -->
		<input type="hidden" name="hidKingaku<%= xIdx %>" value="<%= apvalTblDataMeisai(1,xIdx + xIdxTanpin) %>">		<!-- 金額 -->
	<%
		next
	%>
		<input type="hidden" name="hidMstKbn"	 value="<%= apintMst %>" >										<!-- ﾏｽﾀ設定 -->
		<input type="hidden" name="hidInputKbn"	 value="<%= apintInputKbn %>" >									<!-- 入力区分 -->
		<input type="hidden" name="hidMeisaiCnt" value="<%= ubound(apvalTblDataMeisaiMst,2) - xIdxTanpin %>" >	<!-- 明細件数 -->
	
		<input type="hidden" name="hidShoriMode"	 value="<%= apintShoriMode %>">
		<input type="hidden" name="hidKensakuDisp"	 value="<%= Trim(Cstr(Request("hidKensakuDisp")))%>" >
		<input type="hidden" name="hidSelTenpoIndex" value="<%= Trim(CStr(Request("selTenpo"))) %>">
	
	<!--- 検索条件 --->
		<input type="hidden" name="selFromYear"  value="<%= apstrDateY %>">
		<input type="hidden" name="selFromMonth" value="<%= apstrDateM %>">
		<input type="hidden" name="selFromDay"	 value="<%= apstrDateD %>">
		<input type="hidden" name="rdoMst"		 value="<%= apintMst %>">
		<input type="hidden" name="selTenpo"	 value="<%= apstrSelTenpo%>">
		<input type="hidden" name="selTenpoCd"	 value="<%= apstrSelTenpoTxt%>">
		<input type="hidden" name="rdoInputKbn"  value="<%= apintInputKbn %>">

	<!-- 画面初期表示項目(ﾒﾆｭｰから遷移、別画面から遷移時） -->
		<input type="hidden" name="hidLoadDate"		value="<% = apstrLoadDate %>">
		<input type="hidden" name="hidLoadYear"		value="<% = left(apstrLoadDate,4) %>">
		<input type="hidden" name="hidLoadMonth"	value="<% = mid(apstrLoadDate,6,2) %>">
		<input type="hidden" name="hidLoadDay"		value="<% = right(apstrLoadDate,2) %>">
		<input type="hidden" name="hidLoadMstSet"	value="<% = apstrLoadMstSet %>">
		<input type="hidden" name="hidLoadTenpo"	value="<% = apstrLoadTenpo %>">
		<input type="hidden" name="hidLoadInputKbn"	value="<% = apstrLoadInputKbn %>">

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
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
Dim apintNum
Dim apintKekka
Dim apintLen
	
	apintNum = xNum
	select case len(apintNum)
	case 1,2,3
		apintKekka = apintNum
	case 6,5,4
		if ccur(apintNum) < 0 and len(apintNum) = 4 then     '-対応
			apintKekka = xNum   
		else
		apintLen = len(apintNum) - 3
		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
		end if		
	case 7,8,9
		if ccur(apintNum) < 0 and len(apintNum) = 7 then		'-対応
			apintKekka = left(apintNum,4) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 6
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		end if
	case 10,11,12
		if ccur(apintNum) < 0 and len(apintNum) = 10 then		'-対応
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 9
''		apintKekka = left(apintNum,4) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		end if
	end select 
	cfKanmaformat = apintKekka
end function

function cfRoundNumber(apcurNumber,apintKeta)
'************************************************************************
'*  関数名　　: function cfRoundNumber()
'*  機能概要　: 四捨五入をする
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintKeta(in) 変換桁数	 1:1の桁　	2:10の桁		3:100の桁		
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: Rev 11.7.13 新規作成　by takaki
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

Function afGetMeisaiF2Flg()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiF2Flg()
'*  機能概要　　: 支払明細2表示ﾌﾗｸﾞ取得
'*  引数　　　　: なし
'*  戻り値　　　: 支払明細2表示ﾌﾗｸﾞ(0(明細42まで) or 1(明細99まで))
'*  備考　　　　: 
'*  更新履歴　  : Rev 21.6.8 新規作成　by 倉元
'************************************************************************
Dim xSql
Dim xData
Dim xResult

	afGetMeisaiF2Flg = 0
	xSql = ""
	xSql = xSql & " SELECT 支払明細2表示ﾌﾗｸﾞ"
	xSql = xSql & "   FROM M_売上基本 WITH(NOLOCK)"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	'ﾃﾞｰﾀ取得処理
	xResult = cfGetSearchData(xSql,xData,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetMeisaiF2Flg(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
            Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select
	
	'戻り値ｾｯﾄ
	afGetMeisaiF2Flg = xData

End Function
%>
