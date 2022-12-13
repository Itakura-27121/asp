<!-- Rev 22.12.13 meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<% Response.Buffer = TRUE
'************************************************************************
'*  ファイル名	   : meisai.asp
'*  機能概要	   : 明細表示
'*  備考		   :
'*  更新履歴　　　 : Rev 11.10.5 新規作成 by 高木
'*                 : Rev 19.2.8   No.19_003 店舗価格マスタ一覧表示の不具合対応(s-912) by tamura
'*                 : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************

'************************************************************************
' ■変数宣言 
'************************************************************************

Dim apstrKigyoCd				'企業CD
Dim apstrSvrUserId              'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintTenpoKbn				'店舗区分(1:本部/0:店舗)
Dim apintFcKbn					'FC区分
Dim apstrSysDate				'システム日
Dim apstrKitenDay				'--- 基点日


Dim apintDispMode			'--- 画面ﾓｰﾄﾞ（0：価格設定、1：端数設定）
Dim apintSetteiTaniFlg		'--- 設定単位（1:FC単位、2:店舗単位、3:企業単位）
Dim apintKakakuSetteiTaniFlg'--- 設定単位（1:FC、2:店舗、3:FC＋仕入先、4:店舗＋仕入先、
							'---		   5:FC＋大分類、6:FC＋大分類、7:店舗＋食材、8:店舗＋食材、
							'---		   9:FC＋仕入先＋大分類、10:店舗＋仕入先＋大分類、
							'---		   11:FC＋仕入先＋食材、12:店舗＋仕入先＋食材、
							'---		   13:FC＋大分類＋食材、14:店舗＋大分類＋食材、
							'---		   15:FC＋仕入先＋大分類＋食材、16:店舗＋仕入先＋大分類＋食材）
							
Dim apintNoSelectFlg		'--- 選択なしかの判断（1：選択なし、以外：選択あり）

'■検索条件
'--- 共通変数
Dim apintHyojiKensu			'--- 表示件数（5/10/15/20/25）
Dim apintSetteiTani			'--- ①価格定単位（1:FC、2:FC+仕入先、3:店舗、4:店舗+仕入先）
							'--- ②端数設定単位（1:企業、2:FC）
Dim apintDataViewFlg		'--- 価格/端数設定（1：全て、2：未設定、3：設定済）

Dim apstrSelFCOwner			'--- FCｵｰﾅｰ選択

'--- 価格設定
Dim apstrSelTenpo			'--- 店舗選択（表示順）
Dim apstrSelTenpoCD			'--- 店舗選択（店舗CD）
Dim apstrSelShiire			'--- 仕入先選択
Dim apstrSelDaiBunrui		'--- 大分類選択
Dim apstrSyokuzaiCd_From	'--- 食材ｺｰﾄﾞ（From）
Dim apstrSyokuzaiCd_To		'--- 食材ｺｰﾄﾞ（To）
Dim apstrSyokuzaiName		'--- 食材名称
Dim apintChkDaibunrui		'--- 検索表示指定-大分類（0:ﾁｪｯｸなし、1:ﾁｪｯｸあり）
Dim apintChkSyokuzai		'--- 検索表示指定-食材（0:ﾁｪｯｸなし、1:ﾁｪｯｸあり）
Dim apintChkToriatukai      '--- 取扱終了（1:含む）

'--- 端数設定
Dim apintHasuKeta			'--- 端数桁数（1:１円、2:、3:、）
Dim apintHasuKbn			'--- 端数処理区分（1:、2:、3:、）

'■画面明細出力用
Dim apstrMeisaiData()		'--- 明細表示用ﾃﾞｰﾀ
Dim apintMeisaiDataCnt		'--- 明細ﾃﾞｰﾀ件数
Dim apintPageIndex			'--- 明細表示ﾍﾟｰｼﾞIndex
Dim apintP_Start_DataIdx	'--- 明細表示先頭ﾃﾞｰﾀIndex
Dim apintP_End_DataIdx		'--- 明細表示末尾ﾃﾞｰﾀIndex
Dim apstrTaniCount			'--- 設定単位数

'■検索条件表示項目名
Dim apstrSelFCOwnerNm
Dim apstrSelTenpoNm
Dim apstrSelShiireNm
Dim apstrSelDaiBunruiNm

Dim apintErrorCd

'************************************************************************
' ■定数定義 
'************************************************************************
Const P_CON_MEISAI_MAX_COUNT = "1000"	'--- 一度の検索で表示可能な明細件数を指定

Const P_CON_HYOJI_KENSAKU = "1"	'検索結果表示：明細(画面上)

'--- 設定単位
Const P_CON_SETTEITANI_1 = "FC"
Const P_CON_SETTEITANI_2 = "FC＋仕入先"
Const P_CON_SETTEITANI_3 = "店舗"
Const P_CON_SETTEITANI_4 = "店舗＋仕入先"
Const P_CON_SETTEITANI_5 = "企業"

Const P_CON_SETTEIDATA_1 = "全て"
Const P_CON_SETTEIDATA_2 = "未設定"
Const P_CON_SETTEIDATA_3 = "設定済"

'■価格設定
'--- 検索表示指定
Const P_CON_HYOJISHITEI_1 = "大分類"
Const P_CON_HYOJISHITEI_2 = "食材"
Const P_CON_HYOJISHITEI_3 = "大分類＋食材"
'--- 価格設定区分
Const P_CON_SETTEI_KBN_1  = "UP率(%)"
Const P_CON_SETTEI_KBN_2  = "UP額"
Const P_CON_SETTEI_KBN_3  = "金額"
'--- 価格設定単位
Const P_CON_KAKAKU_SETTEI_1	 = 1  '--- FC
Const P_CON_KAKAKU_SETTEI_2	 = 2  '--- 店舗
Const P_CON_KAKAKU_SETTEI_3	 = 3  '--- FC＋仕入先
Const P_CON_KAKAKU_SETTEI_4	 = 4  '--- 店舗＋仕入先
Const P_CON_KAKAKU_SETTEI_5	 = 5  '--- FC＋大分類
Const P_CON_KAKAKU_SETTEI_6	 = 6  '--- 店舗＋大分類
Const P_CON_KAKAKU_SETTEI_7	 = 7  '--- FC＋食材
Const P_CON_KAKAKU_SETTEI_8	 = 8  '--- 店舗＋食材
Const P_CON_KAKAKU_SETTEI_9	 = 9  '--- FC＋仕入先＋大分類
Const P_CON_KAKAKU_SETTEI_10 = 10 '--- 店舗＋仕入先＋大分類
Const P_CON_KAKAKU_SETTEI_11 = 11 '--- FC＋仕入先＋食材
Const P_CON_KAKAKU_SETTEI_12 = 12 '--- 店舗＋仕入先＋食材
Const P_CON_KAKAKU_SETTEI_13 = 13 '--- FC＋大分類＋食材
Const P_CON_KAKAKU_SETTEI_14 = 14 '--- 店舗＋大分類＋食材
Const P_CON_KAKAKU_SETTEI_15 = 15 '--- FC＋仕入先＋大分類＋食材
Const P_CON_KAKAKU_SETTEI_16 = 16 '--- 店舗＋仕入先＋大分類＋食材

'■端数設定
'--- 端数桁数
Const P_CON_HASUKETA_1	= "１円"
Const P_CON_HASUKETA_2	= "小数点第１位"
Const P_CON_HASUKETA_3	= "小数点第２位"
'--- 端数処理区分
Const P_CON_HASUKBN_1	= "切捨て"
Const P_CON_HASUKBN_2	= "四捨五入"
Const P_CON_HASUKBN_3	= "切上げ"



	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain
	
	'----------------------------------------------
	'　ﾃﾞｰﾀﾍﾞｰｽ接続解除
	'----------------------------------------------
	call cfCloseDatabase


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
Dim objBASP
Dim xIdx
Dim xStr
Dim xArray

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'■変数値取得■
	apstrSysDate    = cfSetDatetime()				'システム日付

	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apintFcKbn			= CInt(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrSvrUserId		= Session("LogonId")				   'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apintTenpoKbn       = 0									   '店舗区分【1:本部/0:店舗】
	
	'----------------------------------------------
	'　引継ぎ項目値の取得
	'----------------------------------------------
	apstrKitenDay		= Request("hidapstrKitenDay")			
	
	apintDispMode		= Request("hidDispMode")
	apintSetteiTaniFlg	= Request("hidSetteiTaniFlg")
	apintPageIndex		= Request("hidPageIndex")
	if apintPageIndex = "" then 
		apintPageIndex = 0 
	else
		apintPageIndex = cint(Request("hidPageIndex"))
	end if


	apintHyojiKensu			= Request("hidHyojiKensu")
	apintSetteiTani			= Request("hidSetteiTani")
	apstrSelFCOwner			= Request("hidSelFCOwner")
	apstrSelTenpo			= Request("hidSelTenpo")
	apstrSelShiire			= Request("hidSelShiire")
	apstrSelDaiBunrui		= Request("hidSelDaiBunrui")
	apstrSyokuzaiCd_From	= Trim(Request("hidSyokuzaiCd_From"))
	apstrSyokuzaiCd_To		= Trim(Request("hidSyokuzaiCd_To"))
	apstrSyokuzaiName		= Trim(objBASP.Base64(Trim(CStr(Request("hidSyokuzaiName"))), 5))
	apintDataViewFlg		= Request("hidDataViewFlg")
	apintChkDaibunrui		= Request("hidChkDaiBunrui")
	apintChkSyokuzai		= Request("hidChkSyokuzai")
	apintChkToriatukai		= Request("hidChkToriatukai")

	Set objBASP = Nothing

	if apintHyojiKensu		= ""	then apintHyojiKensu = 10		end if
	if apstrSelFCOwner		= ""	then apstrSelFCOwner = 0		end if
	if apstrSelTenpo		= ""	then apstrSelTenpo = 0			end if
	if apstrSelShiire		= ""	then apstrSelShiire = 0			end if
	if apstrSelDaiBunrui	= ""	then apstrSelDaiBunrui	= 0		end if
	if apstrSyokuzaiCd_From	= ""	then apstrSyokuzaiCd_From = ""	end if
	if apstrSyokuzaiCd_To	= ""	then apstrSyokuzaiCd_To	= ""	end if
	if apstrSyokuzaiName	= ""	then apstrSyokuzaiName	= ""	end if
	if apintDataViewFlg		= ""	then apintDataViewFlg = 1		end if
	if apintChkDaibunrui	<> "1"	then apintChkDaibunrui = 0		end if
	if apintChkSyokuzai		<> "1"	then apintChkSyokuzai = 0		end if
	if apintChkToriatukai	<> "1"	then apintChkToriatukai = 0		end if

	'--- 選択FC
	if apintSetteiTaniFlg = 1 then
		xStr = apstrSelFCOwner
		xArray = split(xStr,",")
		xStr = ""
		for xIdx = 0 to ubound(xArray)
			if xIdx > 0 then xStr = xStr & "," end if
			xStr = xStr & clng(right(xArray(xIdx),8))
			if xStr = "0" then exit for end if			'--- 選択CDが0の場合は処理終了（選択なし）
		next
		apstrSelFCOwner = xStr
	end if
	
	'ｴﾗｰｺｰﾄﾞ初期化
	apintErrorCd = 0

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If cfConnectDatabase = False Then Exit Sub
		

	'店舗が選択された場合、店舗CDを取得
	if apintSetteiTaniFlg = 2 then 
		If afGetTenpoCd() = False Then
			Exit Sub
		end if
	End If

	'■検索条件表示項目の名称取得
	call asGetKensakuItemName
	
	'■表示ﾃﾞｰﾀを取得する
	If (afGetKensakuData = False) Then
		Exit Sub
	End If
	
	
	'■明細HTML文作成
	if apintDispMode = 0 then
		call asMakeMeisaiHTML
	else
		call asMakeMeisai_HusuHTML
	end if
	
End Sub
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　: Function afGetTenpoCd
'*  版数　　　: 001
'*  機能概要　: 引継店舗CDを取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: Rev 11.10.12 新規作成  by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xSelTenpoArr()
Dim xTenpoCd
Dim xTenpoName
Dim xKigyoTenpo
Dim xIdx

	on error resume next
	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT WK_選択店舗.企業CD"
	xSql = xSql & "      ,WK_選択店舗.店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrKitenDay, apstrKigyoCd, apstrSelTenpo)
	xSql = xSql & "       ) WK_選択店舗"
	xSql = xSql & "		  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "		  ON"
	xSql = xSql & "			  WK_選択店舗.企業CD = M_店舗.企業CD"
	xSql = xSql & "		  AND WK_選択店舗.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " WHERE M_店舗.FC区分 = 1"
	
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xSelTenpoArr, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoCd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	'店舗CDのｶﾝﾏ区切り編集
	xTenpoCd = ""
	
	For xIdx = 0 To Ubound(xSelTenpoArr,2)
		If xIdx = 0 Then
			xTenpoCd    = xTenpoCd & Trim(xSelTenpoArr(1,xIdx))
		Else
			xTenpoCd    = xTenpoCd & "," & Trim(xSelTenpoArr(1,xIdx))
		End If
	Next
	
	apstrSelTenpoCD      = xTenpoCd	'店舗CD (ｶﾝﾏ区切り)
        
	afGetTenpoCd = True

End Function
%>

<%
Function asGetKensakuItemName()
'************************************************************************
'*  関数名　　: Function asGetKensakuItemName() 
'*  機能概要　: 検索条件項目の名称取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.10.12 新規作成  by 高木
'************************************************************************
Dim xSql
Dim xItemName
Dim xIdx
Dim xLoopCnt
Dim xStr
Dim xDataCnt

	asGetKensakuItemName = False
	
	xLoopCnt = 4	'--- 1:FCｵｰﾅｰ、2:店舗、3:仕入先、4:大分類

	for xIdx = 1 to xLoopCnt
		
		'--- 取得処理制御
		if xIdx = 1 and apintSetteiTaniFlg = 2 then 
			xIdx = xIdx +1
		elseif xIdx = 2 and apintSetteiTaniFlg = 1 then
			xIdx = xIdx +1			
		end if
		
		xItemName = ""
		xDataCnt  = 0
		
		'--- 明細取得用SQL文作成
		select case xIdx
		case 1	'--- FCｵｰﾅｰ
			xStr = Split(apstrSelFCOwner,",")
			
			if xStr(0) = 0 then
				xItemName = "選択なし"
			else
				xDataCnt = ubound(xStr)

				xSql = ""
				xSql = xSql & " SELECT 企業略称 FROM M_企業"
				xSql = xSql & " WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xStr(0)
			end if
		case 2	'--- 店舗
			xStr = Split(apstrSelTenpo,",")
			
			if xStr(0) = 0 then
				xItemName = "選択なし"
			else
				xDataCnt = ubound(xStr)

				xSql = ""
				xSql = xSql & " SELECT 表示名称 FROM MT_店舗選択表示"
				xSql = xSql & " WHERE CONVERT( NUMERIC , RIGHT ( '0000000' + CONVERT ( VARCHAR , 表示企業CD ), 8 )) = " & apstrKigyoCd
				xSql = xSql &   " and 表示順 = " & xStr(0)
			end if
			
		case 3	'--- 仕入先
			if apstrSelShiire = 0 then
				xItemName = "選択なし"
			else
				xSql = ""
				xSql = xSql & " SELECT 仕入先略称 FROM M_企業仕入先"
				xSql = xSql & " WHERE CONVERT( NUMERIC , RIGHT ( '0000000' + CONVERT ( VARCHAR , 企業CD ), 8 )) = " & apstrKigyoCd
				xSql = xSql &   " and CONVERT( NUMERIC , RIGHT ( '0000000' + CONVERT ( VARCHAR , 仕入先CD ), 8 )) = " & clng(right(apstrSelShiire,8))
			end if
		case 4	'--- 大分類
			if apstrSelDaiBunrui = 0 then
				xItemName = "選択なし"
			else
				xSql = ""
				xSql = xSql & " SELECT 大分類名称 FROM M_大分類"
				xSql = xSql & " WHERE CONVERT( NUMERIC , RIGHT ( '0000000' + CONVERT ( VARCHAR , 企業CD ), 8 )) = " & apstrKigyoCd
				xSql = xSql &   " and CONVERT( NUMERIC , RIGHT ( '000' + CONVERT ( VARCHAR , 大分類CD ), 4 )) = " & cint(right(apstrSelDaiBunrui,4))
			end if
		end select

		if xItemName = "" then
			'--- SQL実行
			Select Case cfGetSearchData(xSql,xItemName,False)
			Case SQL_NG
				Call csOutputLogTxt(Err.Number, "asGetKensakuItemName(meisai.asp)" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
''				asErrorHTML(SQL_NG)
''				Exit Function
			Case SQL_DATA_NONE
			''	asErrorHTML(SQL_DATA_NONE)
			''	Exit Function
			End Select
		end if

		'--- 表示項目名
		select case xIdx
		case 1
			if xDataCnt > 0 then 
				xItemName = xItemName & "　他" & xDataCnt & "企業"
			end if
			apstrSelFCOwnerNm	= xItemName
		case 2
			if xDataCnt > 0 then 
				xItemName = xItemName & "　他" & xDataCnt & "店舗"
			end if
			apstrSelTenpoNm		= xItemName
		case 3
			apstrSelShiireNm	= xItemName
		case 4
			apstrSelDaiBunruiNm = xItemName
		end select
		
		If apintDispMode = 1 Then Exit For End If
	next	

	asGetKensakuItemName = True
	
End Function
%>

<%
Function afCreateSQLMeisai_FCOwner()
'************************************************************************
'*  関数名　　: Function afCreateSQLMeisai_FCOwner() 
'*  機能概要　: 明細取得用SQL作成(価格設定) ◆FC単位◆
'*  引数　　　: 無し
'*  戻り値　　: 明細取得用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.10.26 新規作成  by 高木
'*            : Rev 19.2.8   No.19_003 店舗価格マスタ一覧表示の不具合対応(s-912) by tamura
'************************************************************************
Dim xSql
Dim xIdx
	
	afCreateSQLMeisai_FCOwner = ""
	
	xSql = ""
	xSql = xSql & " SELECT TOP " & (Cint(P_CON_MEISAI_MAX_COUNT) + 1)
	xSql = xSql & "     1 AS 単位NO"    
	xSql = xSql & "     ,WK_マスタ.企業CD"
	xSql = xSql & "     ,WK_マスタ.FCｵｰﾅｰ企業CD"
	xSql = xSql & "     ,Null AS 仕入先CD"
	xSql = xSql & "     ,Null AS 大分類CD"
	xSql = xSql & "     ,Null AS 企業食材CD"
	xSql = xSql & "     ,WK_マスタ.企業略称 AS 名称"
	xSql = xSql & "     ,'' AS 規格"
	xSql = xSql & "     ,現情報.UP率 AS 現_UP率"
	xSql = xSql & "     ,現情報.UP額 AS 現_UP額"
	xSql = xSql & "     ,Null AS 現_適用後単価"
	xSql = xSql & "     ,新情報.開始日 AS 新_開始日"
	xSql = xSql & "     ,新情報.UP率 AS 新_UP率"
	xSql = xSql & "     ,新情報.UP額 AS 新_UP額"
	xSql = xSql & "     ,Null AS 新_適用後単価"
	xSql = xSql & "     ,WK_マスタ.企業略称 AS FC_店舗名"
	xSql = xSql & "     ,'' AS 仕入先名"
	xSql = xSql & "     ,'' AS 大分類名"
	
	'***** FROM *****
	xSql = xSql & " FROM"
	xSql = xSql & " ("
	xSql = xSql & "		SELECT"
	xSql = xSql & "			M_店舗.企業CD"
	xSql = xSql & "         ,M_店舗.店舗CD"
	xSql = xSql & "         ,M_店舗.FCｵｰﾅｰ企業CD"
	xSql = xSql & "         ,M_企業.企業略称"
	xSql = xSql & "         ,M_店舗.FC区分"
	xSql = xSql & "     FROM"
	xSql = xSql & "		(" & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrKitenDay, apstrKigyoCd, 0)
	xSql = xSql & "		) WK_選択店舗"
	xSql = xSql & "		LEFT JOIN"
	xSql = xSql & "     M_店舗"
	xSql = xSql & "		ON"
	xSql = xSql & "			WK_選択店舗.企業CD = M_店舗.企業CD"
	xSql = xSql & "		AND WK_選択店舗.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     M_企業"
	xSql = xSql & "     ON"
	xSql = xSql & "			M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD"
	xSql = xSql & " )"
	xSql = xSql & " WK_マスタ"

	'***** JOIN 現情報 *****
	xSql = xSql & "   LEFT JOIN"
	xSql = xSql & "        M_店舗仕入単価設定 現情報"
	xSql = xSql & "     ON WK_マスタ.企業CD = 現情報.企業CD"
	xSql = xSql & "    AND WK_マスタ.FCｵｰﾅｰ企業CD = 現情報.FCｵｰﾅｰ企業CD"
	xSql = xSql & "    AND 現情報.店舗CD = 0"
	xSql = xSql & "    AND 現情報.仕入先CD = 0"
	xSql = xSql & "    AND 現情報.大分類CD = 0"
	xSql = xSql & "    AND 現情報.企業食材CD = ''"
	xSql = xSql & "    AND 現情報.開始日 = '0000/00/00'"

	'***** JOIN 新情報 *****
	xSql = xSql & "   LEFT JOIN"
	xSql = xSql & "        M_店舗仕入単価設定 新情報"
	xSql = xSql & "     ON WK_マスタ.企業CD = 新情報.企業CD"
	xSql = xSql & "    AND WK_マスタ.FCｵｰﾅｰ企業CD = 新情報.FCｵｰﾅｰ企業CD"
	xSql = xSql & "    AND 新情報.店舗CD = 0"
	xSql = xSql & "    AND 新情報.仕入先CD = 0"
	xSql = xSql & "    AND 新情報.大分類CD = 0"
	xSql = xSql & "    AND 新情報.企業食材CD = ''"
	xSql = xSql & "    AND 新情報.開始日 <> '0000/00/00'"

	'***** WHERE *****
	xSql = xSql & " WHERE"
	xSql = xSql & "         WK_マスタ.企業CD = " & apstrKigyoCd
	xSql = xSql & "     AND WK_マスタ.FCｵｰﾅｰ企業CD > 0"
	if apstrSelFCOwner <> "0" then
		xSql = xSql & " AND WK_マスタ.FCｵｰﾅｰ企業CD IN (" & apstrSelFCOwner & ")"
	end if
	xSql = xSql & "		AND WK_マスタ.FC区分 = 1"
	'--- 価格設定
	Select Case apintDataViewFlg
	Case 1	'--- 全て
	Case 2	'--- 未設定
		xSql = xSql & "         AND 現情報.企業CD Is Null"
	Case 3	'--- 設定済
		xSql = xSql & "         AND 現情報.企業CD Is Not Null"
	End Select
	
	'***** GROUP BY *****
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     WK_マスタ.企業CD"
	xSql = xSql & "     ,WK_マスタ.FCｵｰﾅｰ企業CD"
	xSql = xSql & "     ,WK_マスタ.企業略称"
	xSql = xSql & "     ,現情報.UP率"
	xSql = xSql & "     ,現情報.UP額"
	xSql = xSql & "     ,新情報.開始日"
	xSql = xSql & "     ,新情報.UP率"
	xSql = xSql & "     ,新情報.UP額"
	xSql = xSql & "     ,WK_マスタ.企業略称"

	afCreateSQLMeisai_FCOwner = xSql

End Function
%>

<%
Function afCreateSQLMeisai_Tenpo()
'************************************************************************
'*  関数名　　: Function afCreateSQLMeisai_Tenpo() 
'*  機能概要　: 明細取得用SQL作成(価格設定) ◆店舗単位◆
'*  引数　　　: 無し
'*  戻り値　　: 明細取得用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.10.26 新規作成  by 高木
'************************************************************************
Dim xSql
Dim xIdx
	
	afCreateSQLMeisai_Tenpo = ""
	
	xSql = ""
	xSql = xSql & " SELECT TOP " & (Cint(P_CON_MEISAI_MAX_COUNT) + 1)
	xSql = xSql & "		   2 AS 単位NO"
	xSql = xSql & "      , M_店舗.企業CD"
	xSql = xSql & "      , M_店舗.店舗CD"
	xSql = xSql & "      , NULL AS 仕入先CD"
	xSql = xSql & "      , NULL AS 大分類CD"
	xSql = xSql & "      , NULL AS 企業食材CD"
	xSql = xSql & "      , M_店舗.店舗名称 AS 名称"
	xSql = xSql & "      , '' AS 規格"
	xSql = xSql & "      , 現情報.UP率 AS 現_UP率"
	xSql = xSql & "      , 現情報.UP額 AS 現_UP額"
	xSql = xSql & "      , NULL AS 現_適用後単価"
	xSql = xSql & "      , 新情報.開始日 AS 新_開始日"
	xSql = xSql & "      , 新情報.UP率 AS 新_UP率"
	xSql = xSql & "      , 新情報.UP額 AS 新_UP額"
	xSql = xSql & "      , NULL AS 新_適用後単価"
	xSql = xSql & "      , M_店舗.店舗名称 AS FC_店舗名"
	xSql = xSql & "      , '' AS 仕入先名称"
	xSql = xSql & "      , '' AS 大分類名称"

	'***** FROM *****
	xSql = xSql & "   FROM M_店舗"

	'***** JOIN 現情報 *****
	xSql = xSql & "   LEFT JOIN"
	xSql = xSql & "        M_店舗仕入単価設定 現情報"
	xSql = xSql & "     ON M_店舗.企業CD = 現情報.企業CD"
	xSql = xSql & "    AND M_店舗.店舗CD = 現情報.店舗CD"
	xSql = xSql & "    AND 現情報.FCｵｰﾅｰ企業CD = 0"
	xSql = xSql & "    AND 現情報.仕入先CD = 0"
	xSql = xSql & "    AND 現情報.大分類CD = 0"
	xSql = xSql & "    AND 現情報.企業食材CD = ''"
	xSql = xSql & "    AND 現情報.開始日 = '0000/00/00'"

	'***** JOIN 新情報 *****
	xSql = xSql & "   LEFT JOIN"
	xSql = xSql & "        M_店舗仕入単価設定 新情報"
	xSql = xSql & "     ON M_店舗.企業CD = 新情報.企業CD"
	xSql = xSql & "    AND M_店舗.店舗CD = 新情報.店舗CD"
	xSql = xSql & "    AND 新情報.FCｵｰﾅｰ企業CD = 0"
	xSql = xSql & "    AND 新情報.仕入先CD = 0"
	xSql = xSql & "    AND 新情報.大分類CD = 0"
	xSql = xSql & "    AND 新情報.企業食材CD = ''"
	xSql = xSql & "    AND 新情報.開始日 <> '0000/00/00'"
	
	'***** WHERE *****
	xSql = xSql & " WHERE"
	xSql = xSql & "         M_店舗.企業CD = " & apstrKigyoCd
	if apstrSelTenpoCD <> "0" then
		xSql = xSql & " AND M_店舗.店舗CD IN (" & apstrSelTenpoCD & ")"
	end if
	xSql = xSql & "     AND M_店舗.FC区分 = 1"
	'--- 価格設定
	Select Case apintDataViewFlg
	Case 1	'--- 全て
	Case 2	'--- 未設定
		xSql = xSql & "         AND 現情報.企業CD Is Null"
	Case 3	'--- 設定済
		xSql = xSql & "         AND 現情報.企業CD Is Not Null"
	End Select
		
	'***** GROUP BY *****
	xSql = xSql & " GROUP BY"
	xSql = xSql & "        M_店舗.企業CD"
	xSql = xSql & "      , M_店舗.店舗CD"
	xSql = xSql & "      , M_店舗.店舗名称"
	xSql = xSql & "      , 現情報.UP率"
	xSql = xSql & "      , 現情報.UP額"
	xSql = xSql & "      , 新情報.開始日"
	xSql = xSql & "      , 新情報.UP率"
	xSql = xSql & "      , 新情報.UP額"
	xSql = xSql & "      , M_店舗.店舗名称"


	afCreateSQLMeisai_Tenpo = xSql

End Function
%>

<%
Function afCreateSQLMeisai_Shiiresaki()
'************************************************************************
'*  関数名　　: Function afCreateSQLMeisai_Shiiresaki() 
'*  機能概要　: 明細取得用SQL作成(価格設定) ◆仕入単位◆
'*  引数　　　: 無し
'*  戻り値　　: 明細取得用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.10.26 新規作成  by 高木
'************************************************************************
Dim xSql
Dim xIdx
	
	afCreateSQLMeisai_Shiiresaki = ""
	
	xSql = ""
	xSql = xSql & " SELECT TOP " & (Cint(P_CON_MEISAI_MAX_COUNT) + 1)
	xSql = xSql & "     3 AS 単位NO"
	xSql = xSql & "     ,M_店舗.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " ,M_店舗.FCｵｰﾅｰ企業CD"
	else
		xSql = xSql & " ,M_店舗.店舗CD"
	end if
	xSql = xSql & "     ,M_企業仕入先.仕入先CD"
	xSql = xSql & "     ,Null AS 大分類CD"
	xSql = xSql & "     ,Null AS 企業食材CD"
	xSql = xSql & "     ,M_企業仕入先.仕入先略称 AS 名称"
	xSql = xSql & "     ,'' AS 規格"
	xSql = xSql & "     ,現情報.UP率 AS 現_UP率"
	xSql = xSql & "     ,現情報.UP額 AS 現_UP額"
	xSql = xSql & "     ,Null AS 現_適用後単価"
	xSql = xSql & "     ,新情報.開始日 AS 新_開始日"
	xSql = xSql & "     ,新情報.UP率 AS 新_UP率"
	xSql = xSql & "     ,新情報.UP額 AS 新_UP額"
	xSql = xSql & "     ,Null AS 新_適用後単価"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " ,M_企業.企業略称 AS FC_店舗名"
	else
		xSql = xSql & " ,M_店舗.店舗名称 AS FC_店舗名"
	end if
	xSql = xSql & "     ,M_企業仕入先.仕入先略称 AS 仕入先名"
	xSql = xSql & "     ,'' AS 大分類名"
	
	'***** FROM *****
	xSql = xSql & " FROM M_企業仕入先"
	
	'***** JOIN *****
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "    M_店舗"
	xSql = xSql & " ON M_店舗.企業CD = M_企業仕入先.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then
		xSql = xSql & "	LEFT JOIN"
		xSql = xSql & "	M_企業"
		xSql = xSql & "	ON"
		xSql = xSql & "		M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD"
	end if		
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "    M_店舗仕入先選択"
	xSql = xSql & " ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"

	'***** JOIN 現情報 *****
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "    M_店舗仕入単価設定 現情報"
	xSql = xSql & " ON M_店舗.企業CD = 現情報.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = 現情報.FCｵｰﾅｰ企業CD"
		xSql = xSql & " AND 現情報.店舗CD = 0"
	else
		xSql = xSql & " AND 現情報.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & " AND M_店舗.店舗CD = 現情報.店舗CD"
	end if
	xSql = xSql & " AND M_企業仕入先.仕入先CD = 現情報.仕入先CD"
	xSql = xSql & " AND 現情報.大分類CD = 0"
	xSql = xSql & " AND 現情報.企業食材CD = ''"
	xSql = xSql & " AND 現情報.開始日 = '0000/00/00'"

	'***** JOIN 新情報 *****
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "    M_店舗仕入単価設定 新情報"
	xSql = xSql & " ON M_店舗.企業CD = 新情報.企業CD"

	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = 現情報.FCｵｰﾅｰ企業CD"
		xSql = xSql & " AND 現情報.店舗CD = 0"
	else
		xSql = xSql & " AND 現情報.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & " AND M_店舗.店舗CD = 現情報.店舗CD"
	end if
	xSql = xSql & " AND M_企業仕入先.仕入先CD = 新情報.仕入先CD"
	xSql = xSql & " AND 新情報.大分類CD = 0"
	xSql = xSql & " AND 新情報.企業食材CD = ''"
	xSql = xSql & " AND 新情報.開始日 <> '0000/00/00'"

	'***** WHERE *****
	xSql = xSql & " WHERE"
	xSql = xSql & "         M_店舗.企業CD = " & apstrKigyoCd
	xSql = xSql & "     AND M_店舗.FC区分 = 1"
	if apintSetteiTani < 3 then
	'--- FCｵｰﾅｰ選択
		xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD > 0"
		if apstrSelFCOwner <> "0" then
			xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD IN (" & apstrSelFCOwner & ")"
		end if
	else
	'--- 店舗選択
		if apstrSelTenpoCD <> "0" then
			xSql = xSql & " AND M_店舗.店舗CD IN (" & apstrSelTenpoCD & ")"
		end if
	end if
	'--- 仕入先選択
	if apstrSelShiire <> "0" then
		xSql = xSql & " AND M_企業仕入先.仕入先CD IN (" & clng(right(apstrSelShiire,8)) & ")"
	end if
	'--- 検索条件「取扱終了」　含まない場合の条件
	if apintChkToriatukai <> 1 then
		xSql = xSql &	 " AND (M_店舗仕入先選択.取引終了日 IS NULL"
		xSql = xSql &	 "		OR M_店舗仕入先選択.取引終了日 >= '" & apstrSysDate & "')"	
	end if
	'--- 価格設定
	Select Case apintDataViewFlg
	Case 1	'--- 全て
	Case 2	'--- 未設定
		xSql = xSql & "         AND 現情報.企業CD Is Null"
	Case 3	'--- 設定済
		xSql = xSql & "         AND 現情報.企業CD Is Not Null"
	End Select

	'***** GROUP BY *****
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     M_店舗.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " ,M_店舗.FCｵｰﾅｰ企業CD"
	else
		xSql = xSql & " ,M_店舗.店舗CD"
	end if
	xSql = xSql & "     ,M_企業仕入先.仕入先CD"
	xSql = xSql & "     ,M_企業仕入先.仕入先略称"
	xSql = xSql & "     ,現情報.UP率"
	xSql = xSql & "     ,現情報.UP額"
	xSql = xSql & "     ,新情報.開始日"
	xSql = xSql & "     ,新情報.UP率"
	xSql = xSql & "     ,新情報.UP額"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " ,M_企業.企業略称"
	else
		xSql = xSql & " ,M_店舗.店舗名称"
	end if
	xSql = xSql & "     ,M_企業仕入先.仕入先略称"
	
	afCreateSQLMeisai_Shiiresaki = xSql

End Function
%>

<%
Function afCreateSQLMeisai_Daibunrui()
'************************************************************************
'*  関数名　　: Function afCreateSQLMeisai_Daibunrui() 
'*  機能概要　: 明細取得用SQL作成(価格設定) ◆大分類単位◆
'*  引数　　　: 無し
'*  戻り値　　: 明細取得用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.10.26 新規作成  by 高木
'************************************************************************
Dim xSql
Dim xIdx
	
	afCreateSQLMeisai_Daibunrui = ""
	
	xSql = ""
	xSql = xSql & " SELECT TOP " & (Cint(P_CON_MEISAI_MAX_COUNT) + 1)
	xSql = xSql & "     4 AS 単位NO"
	xSql = xSql & "     ,M_店舗.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " ,M_店舗.FCｵｰﾅｰ企業CD"
	else
		xSql = xSql & " ,M_店舗.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "     ,M_企業仕入先.仕入先CD"
	Else
		xSql = xSql & "     ,Null AS 仕入先CD"
	End If
	xSql = xSql & "     ,M_大分類.大分類CD"
	xSql = xSql & "     ,Null AS 企業食材CD"
	xSql = xSql & "     ,M_大分類.大分類名称"
	xSql = xSql & "     ,'' AS 規格"
	xSql = xSql & "     ,現情報.UP率 AS 現_UP率"
	xSql = xSql & "     ,現情報.UP額 AS 現_UP額"
	xSql = xSql & "     ,Null AS 現_適用後単価"
	xSql = xSql & "     ,新情報.開始日 AS 新_開始日"
	xSql = xSql & "     ,新情報.UP率 AS 新_UP率"
	xSql = xSql & "     ,新情報.UP額 AS 新_UP額"
	xSql = xSql & "     ,Null AS 新_適用後単価"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " ,M_企業.企業略称 AS FC_店舗名"
	else
		xSql = xSql & " ,M_店舗.店舗名称 AS FC_店舗名"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & " ,M_企業仕入先.仕入先略称 AS 仕入先名"
	Else
		xSql = xSql & " ,'' AS 仕入先名"
	End If
	xSql = xSql & "     ,M_大分類.大分類名称 AS 大分類名"
	
	'***** FROM *****
	xSql = xSql & " FROM M_大分類"

	'***** JOIN *****
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "    M_店舗"
	xSql = xSql & " ON M_店舗.企業CD = M_大分類.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then
		xSql = xSql & "	LEFT JOIN"
		xSql = xSql & "	M_企業"
		xSql = xSql & "	ON"
		xSql = xSql & "		M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD"
	end if		
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " M_企業仕入先"
		xSql = xSql & " ON"
		xSql = xSql & "		M_店舗.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " M_店舗仕入先選択"
		xSql = xSql & " ON"
		xSql = xSql & "		M_店舗.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & " AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & " AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	End If
	
	'***** JOIN 現情報 *****
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "    M_店舗仕入単価設定 現情報"
	xSql = xSql & " ON M_店舗.企業CD = 現情報.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = 現情報.FCｵｰﾅｰ企業CD"
		xSql = xSql & " AND 現情報.店舗CD = 0"
	else
		xSql = xSql & " AND 現情報.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & " AND M_店舗.店舗CD = 現情報.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & " AND M_企業仕入先.仕入先CD = 現情報.仕入先CD"
	Else
		xSql = xSql & " AND 現情報.仕入先CD = 0"
	End If
	xSql = xSql & " AND M_大分類.大分類CD = 現情報.大分類CD"
	xSql = xSql & " AND 現情報.企業食材CD = ''"
	xSql = xSql & " AND 現情報.開始日 = '0000/00/00'"

	'***** JOIN 新情報 *****
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "    M_店舗仕入単価設定 新情報"
	xSql = xSql & " ON M_店舗.企業CD = 新情報.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = 新情報.FCｵｰﾅｰ企業CD"
		xSql = xSql & " AND 新情報.店舗CD = 0"
	else
		xSql = xSql & " AND 新情報.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & " AND M_店舗.店舗CD = 新情報.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & " AND M_企業仕入先.仕入先CD = 新情報.仕入先CD"
	Else
		xSql = xSql & " AND 新情報.仕入先CD = 0"
	End If
	xSql = xSql & " AND M_大分類.大分類CD = 新情報.大分類CD"
	xSql = xSql & " AND 新情報.企業食材CD = ''"
	xSql = xSql & " AND 新情報.開始日 <> '0000/00/00'"


	xSql = xSql & " WHERE"
	xSql = xSql & "         M_店舗.企業CD = " & apstrKigyoCd
	xSql = xSql & "     AND M_店舗.FC区分 = 1"
	if apintSetteiTani < 3 then
	'--- FCｵｰﾅｰ選択
		xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD > 0"
		if apstrSelFCOwner <> "0" then
			xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD IN (" & apstrSelFCOwner & ")"
		end if
	else
	'--- 店舗選択
		if apstrSelTenpoCD <> "0" then
			xSql = xSql & " AND M_店舗.店舗CD IN (" & apstrSelTenpoCD & ")"
		end if
	end if
	'--- 仕入先も単位指定の場合
	if (apintSetteiTani Mod 2) = 0 Then

		'--- 仕入先が選択された場合
		If apstrSelShiire <> "0" then
			xSql = xSql & " AND M_企業仕入先.仕入先CD IN (" & clng(right(apstrSelShiire,8)) & ")"
		End If

		'--- 検索条件「取扱終了」　含まない場合
		if apintChkToriatukai <> 1 then
			xSql = xSql & " AND (M_店舗仕入先選択.取引終了日 IS NULL"
			xSql = xSql & "		 OR M_店舗仕入先選択.取引終了日 >= '" & apstrSysDate & "')"	
		end if
	end if
	'--- 大分類選択
	if apintChkDaibunrui = 1 and apstrSelDaiBunrui <> "0" then
		xSql = xSql & " AND M_大分類.大分類CD IN (" & cint(right(apstrSelDaiBunrui,4)) & ")"
	end if
	'--- 価格設定
	Select Case apintDataViewFlg
	Case 1	'--- 全て
	Case 2	'--- 未設定
		xSql = xSql & "     AND 現情報.企業CD Is Null"
	Case 3	'--- 設定済
		xSql = xSql & "		AND 現情報.企業CD Is Not Null"
	End Select

	'***** GROUP BY *****
	xSql = xSql & " GROUP BY"
	xSql = xSql & "     M_店舗.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & "		,M_店舗.FCｵｰﾅｰ企業CD"
	else
		xSql = xSql & "     ,M_店舗.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "     ,M_企業仕入先.仕入先CD"
	End If
	xSql = xSql & "     ,M_大分類.大分類CD"
	xSql = xSql & "     ,M_大分類.大分類名称"
	xSql = xSql & "     ,現情報.UP率"
	xSql = xSql & "     ,現情報.UP額"
	xSql = xSql & "     ,新情報.開始日"
	xSql = xSql & "     ,新情報.UP率"
	xSql = xSql & "     ,新情報.UP額"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & " ,M_企業.企業略称"
	else
		xSql = xSql & " ,M_店舗.店舗名称"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & " ,M_企業仕入先.仕入先略称"
	End If
	xSql = xSql & "     ,M_大分類.大分類名称"


	afCreateSQLMeisai_Daibunrui = xSql

End Function
%>

<%
Function afCreateSQLMeisai_Syokuzai()
'************************************************************************
'*  関数名　　: Function afCreateSQLMeisai_Syokuzai() 
'*  機能概要　: 明細取得用SQL作成(価格設定) ◆食材単位◆
'*  引数　　　: 無し
'*  戻り値　　: 明細取得用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.10.26 新規作成  by 高木
'*            : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************
Dim xSql
Dim xIdx
	
	afCreateSQLMeisai_Syokuzai = ""
	
	xSql = ""
	xSql = xSql & "SELECT TOP " & (Cint(P_CON_MEISAI_MAX_COUNT) + 1)
	xSql = xSql & "       5 AS 単位NO"
	xSql = xSql & "     , WK_食材.企業CD"
	if apintSetteiTani < 3 then 
		xSql = xSql & "     , WK_食材.FCｵｰﾅｰ企業CD"
	else
		xSql = xSql & "     , WK_食材.店舗CD"
	end if
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "     , WK_食材.仕入先CD"
	Else
		xSql = xSql & "     , Null AS 仕入先CD"
	End If
	If apintChkDaibunrui = 1 Then
		xSql = xSql & "     , WK_食材.大分類CD"
	Else
		xSql = xSql & "     , Null AS 大分類CD"
	End If
	xSql = xSql & "     , WK_食材.企業食材CD"
	xSql = xSql & "     , WK_食材.企業食材名称"
	xSql = xSql & "     , IsNull( WK_食材.規格 , '' ) AS 規格"
	'--- 現情報
	xSql = xSql & "     , WK_食材.UP率_現"
	xSql = xSql & "     , WK_食材.UP額_現"
	xSql = xSql & "     , CASE WHEN CASE WHEN WK_食材.開始日_新 Is Null"
	xSql = xSql & "                      THEN WK_食材.基準日"
	xSql = xSql & "                      ELSE CONVERT( VARCHAR , DATEADD ( d , - 1 , WK_食材.基準日 ), 111)"
	xSql = xSql & "                  END < IsNull( WK_食材.新単価開始日 , '9999/99/99' )"
	xSql = xSql & "            THEN dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部旧売価"
	xSql = xSql & "                        , WK_食材.店舗旧売価"
	xSql = xSql & "                        , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                        , WK_食材.UP率_現"
	xSql = xSql & "                        , WK_食材.UP額_現"
	xSql = xSql & "                        , WK_食材.端数処理区分"
	xSql = xSql & "                        , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "            ELSE dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部新売価"
	xSql = xSql & "                        , WK_食材.店舗新売価"
	xSql = xSql & "                        , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                        , WK_食材.UP率_現"
	xSql = xSql & "                        , WK_食材.UP額_現"
	xSql = xSql & "                        , WK_食材.端数処理区分"
	xSql = xSql & "                        , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "        END AS 店舗売価_現"
	'--- 新情報
	xSql = xSql & "     , WK_食材.開始日_新"
	xSql = xSql & "     , WK_食材.UP率_新"
	xSql = xSql & "     , WK_食材.UP額_新"
	xSql = xSql & "     , CASE WHEN IsNull(WK_食材.新単価開始日, '9999/99/99') > WK_食材.基準日"
	xSql = xSql & "            THEN dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部旧売価"
	xSql = xSql & "                        , WK_食材.店舗旧売価"
	xSql = xSql & "                        , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                        , WK_食材.UP率_新"
	xSql = xSql & "                        , WK_食材.UP額_新"
	xSql = xSql & "                        , WK_食材.端数処理区分"
	xSql = xSql & "                        , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "            ELSE dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部新売価"
	xSql = xSql & "                        , WK_食材.店舗新売価"
	xSql = xSql & "                        , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                        , WK_食材.UP率_新"
	xSql = xSql & "                        , WK_食材.UP額_新"
	xSql = xSql & "                        , WK_食材.端数処理区分"
	xSql = xSql & "                        , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "        END AS 店舗売価_新"
	xSql = xSql & "     , WK_食材.FC_店舗名"
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "     , WK_食材.仕入先名"
	Else
		xSql = xSql & "     , '' AS 仕入先略称"
	End If
	'--- 大分類も単位指定の場合
	If apintChkDaibunrui = 1 Then
		xSql = xSql & "     , WK_食材.大分類名"
	Else
		xSql = xSql & "     , '' AS 大分類名"
	End If
	'■FROM
	xSql = xSql & "  FROM (SELECT WK_マスタ.企業CD"
	xSql = xSql & "             , WK_マスタ.FCｵｰﾅｰ企業CD"
	if apintSetteiTani < 3 then
		xSql = xSql & "             , M_企業.企業略称 AS FC_店舗名"
	else
		xSql = xSql & "             , WK_マスタ.店舗CD"
		xSql = xSql & "             , WK_マスタ.店舗名称 AS FC_店舗名"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "             , WK_マスタ.仕入先CD"
		xSql = xSql & "             , M_企業仕入先.仕入先略称 AS 仕入先名"
	Else
		xSql = xSql & "             , '' AS 仕入先名"
	End If
	'--- 大分類も単位指定の場合
	If apintChkDaibunrui = 1 Then
		xSql = xSql & "             , WK_マスタ.大分類CD"
		xSql = xSql & "             , M_大分類.大分類名称 AS 大分類名"
	Else
		xSql = xSql & "             , '' AS 大分類名"
	End If
	xSql = xSql & "             , WK_マスタ.企業食材CD"
	xSql = xSql & "             , WK_マスタ.企業食材名称"
	xSql = xSql & "             , WK_マスタ.規格"
	xSql = xSql & "             , WK_店舗仕入単価設定_食材_現.UP率 AS UP率_現"
	xSql = xSql & "             , WK_店舗仕入単価設定_食材_現.UP額 AS UP額_現"
	xSql = xSql & "             , WK_店舗仕入単価設定_食材_新.開始日 AS 開始日_新"
	xSql = xSql & "             , WK_店舗仕入単価設定_食材_新.UP額 AS UP額_新"
	xSql = xSql & "             , WK_店舗仕入単価設定_食材_新.UP率 AS UP率_新"
	xSql = xSql & "             , ISNULL( WK_店舗仕入単価設定_食材_新.開始日 , '" & apstrSysDate & "' ) AS 基準日"
	xSql = xSql & "             , WK_マスタ.新単価開始日"
	xSql = xSql & "             , WK_マスタ.本部旧売価"
	xSql = xSql & "             , WK_マスタ.店舗旧売価"
	xSql = xSql & "             , WK_マスタ.本部新売価"
	xSql = xSql & "             , WK_マスタ.店舗新売価"
	xSql = xSql & "             , WK_マスタ.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "             , IsNull(M_店舗仕入単価端数設定_FC.端数処理区分, M_店舗仕入単価端数設定_企業.端数処理区分) As 端数処理区分"
	xSql = xSql & "             , IsNull(M_店舗仕入単価端数設定_FC.端数桁数, M_店舗仕入単価端数設定_企業.端数桁数) As 端数桁数"

	'***** FROM *****
	xSql = xSql & "          FROM (SELECT VM_店舗使用食材一覧.企業CD"
	xSql = xSql & "                     , VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD"
	if apintSetteiTani >= 3 then 
		xSql = xSql & "                     , VM_店舗使用食材一覧.店舗CD"
		xSql = xSql & "                     , VM_店舗使用食材一覧.店舗名称"
	end if
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "                     , VM_店舗使用食材一覧.仕入先CD"
	End If
	If apintChkDaibunrui = 1 Then
		xSql = xSql & "                     , VM_店舗使用食材一覧.大分類CD"
	End If
	xSql = xSql & "                     , VM_店舗使用食材一覧.企業食材CD"
	xSql = xSql & "                     , VM_店舗使用食材一覧.企業食材名称"
	xSql = xSql & "                     , VM_店舗使用食材一覧.規格"
	xSql = xSql & "                     , VM_店舗使用食材一覧.新単価開始日"
	xSql = xSql & "                     , VM_店舗使用食材一覧.本部旧売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.店舗旧売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.本部新売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.店舗新売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                     , VM_店舗使用食材一覧.開始日"
	xSql = xSql & "                     , VM_店舗使用食材一覧.終了日"
	xSql = xSql & "                  FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
	xSql = xSql & "						  LEFT JOIN"
	xSql = xSql & "						  M_店舗 WITH(NOLOCK)"
	xSql = xSql & "						  ON"
	xSql = xSql & "							  VM_店舗使用食材一覧.企業CD = M_店舗.企業CD"
	xSql = xSql & "						  AND VM_店舗使用食材一覧.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "                 WHERE VM_店舗使用食材一覧.企業CD = " & apstrKigyoCd
	xSql = xSql & "                   AND 店舗単価適用ﾌﾗｸﾞ = 1"
	xSql = xSql & "					  AND M_店舗.FC区分 = 1"
	xSql = xSql & "                   AND 半製品区分 = 0"
	'--- 仕入先単位が含まれず、食材ﾁｪｯｸありで仕入先ｾﾚｸﾄ選択時、VM_店舗使用食材一覧の仕入先で絞込み
	if (apintSetteiTani Mod 2) <> 0 and apintChkSyokuzai = 1 and apstrSelShiire <> "0" then
		xSql = xSql & "                   AND VM_店舗使用食材一覧.仕入先CD IN (" & clng(right(apstrSelShiire,8)) & ")"
	end if	
	'大分類ﾁｪｯｸなし、食材ﾁｪｯｸありで大分類ｾﾚｸﾄ選択時、VM_店舗使用食材一覧の大分類で絞込み
	if apintChkDaibunrui = 0 and apintChkSyokuzai = 1 and apstrSelDaiBunrui <> "0" then
		xSql = xSql & "                   AND VM_店舗使用食材一覧.大分類CD IN (" & cint(right(apstrSelDaiBunrui,4)) & ")"
	end if
	'仕入先の単位指定ではない場合 ⇒ システム日時点の仕入先を選択
	If (apintSetteiTani Mod 2) <> 0 Then
		xSql = xSql & "                     AND VM_店舗使用食材一覧.開始日 <= '" & apstrSysDate & "'"
		xSql = xSql & "                     AND VM_店舗使用食材一覧.終了日 > '" & apstrSysDate & "'"
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       VM_店舗使用食材一覧.企業CD"
	xSql = xSql & "                     , VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD"
	if apintSetteiTani >= 3 then
		xSql = xSql & "                     , VM_店舗使用食材一覧.店舗CD"
		xSql = xSql & "                     , VM_店舗使用食材一覧.店舗名称"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "                     , VM_店舗使用食材一覧.仕入先CD"
	End If
	If apintChkDaibunrui = 1 Then
		xSql = xSql & "                     , VM_店舗使用食材一覧.大分類CD"
	End If
	xSql = xSql & "                     , VM_店舗使用食材一覧.企業食材CD"
	xSql = xSql & "                     , VM_店舗使用食材一覧.企業食材名称"
	xSql = xSql & "                     , VM_店舗使用食材一覧.規格"
	xSql = xSql & "                     , VM_店舗使用食材一覧.新単価開始日"
	xSql = xSql & "                     , VM_店舗使用食材一覧.本部旧売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.店舗旧売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.本部新売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.店舗新売価"
	xSql = xSql & "                     , VM_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                     , VM_店舗使用食材一覧.開始日"
	xSql = xSql & "                     , VM_店舗使用食材一覧.終了日"
	'--- 検索条件「取扱終了」　含まない場合の条件
	if apintChkToriatukai <> 1 then
		xSql = xSql & "                HAVING (    MAX(VM_店舗使用食材一覧.取扱開始日) < '" & apstrSysDate & "'"
		xSql = xSql & "					       AND MIN(VM_店舗使用食材一覧.取扱終了日) >= '" & apstrSysDate & "')"	
	end if
	xSql = xSql & "               ) WK_マスタ"
	'****** 現情報JOIN ******
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD = 0"
	else
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD <> 0"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD <> 0"
	Else
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD = 0"
	End If
	xSql = xSql & "                   AND M_店舗仕入単価設定.大分類CD = 0"
	xSql = xSql & "                   AND M_店舗仕入単価設定.企業食材CD <> ''"
	xSql = xSql & "                   AND M_店舗仕入単価設定.開始日 = '0000/00/00'"
	xSql = xSql & "               ) WK_店舗仕入単価設定_食材_現"
	xSql = xSql & "            ON WK_マスタ.企業CD = WK_店舗仕入単価設定_食材_現.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & "           AND WK_マスタ.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_食材_現.FCｵｰﾅｰ企業CD"
	else
		xSql = xSql & "           AND WK_マスタ.店舗CD = WK_店舗仕入単価設定_食材_現.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "           AND WK_マスタ.仕入先CD = WK_店舗仕入単価設定_食材_現.仕入先CD"
	End If
	xSql = xSql & "           AND WK_マスタ.企業食材CD = WK_店舗仕入単価設定_食材_現.企業食材CD"
	'****** 新情報JOIN ******
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD = 0"
	else
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD <> 0"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD <> 0"
	Else
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD = 0"
	End If
	xSql = xSql & "                   AND M_店舗仕入単価設定.大分類CD = 0"
	xSql = xSql & "                   AND M_店舗仕入単価設定.企業食材CD <> ''"
	xSql = xSql & "                   AND M_店舗仕入単価設定.開始日 <> '0000/00/00'"
	xSql = xSql & "               ) WK_店舗仕入単価設定_食材_新"
	xSql = xSql & "            ON WK_マスタ.企業CD = WK_店舗仕入単価設定_食材_新.企業CD"
	'--- FC/店舗
	if apintSetteiTani < 3 then 
		xSql = xSql & "           AND WK_マスタ.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_食材_新.FCｵｰﾅｰ企業CD"
	else
		xSql = xSql & "           AND WK_マスタ.店舗CD = WK_店舗仕入単価設定_食材_新.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "           AND WK_マスタ.仕入先CD = WK_店舗仕入単価設定_食材_新.仕入先CD"
	End If
	xSql = xSql & "           AND WK_マスタ.企業食材CD = WK_店舗仕入単価設定_食材_新.企業食材CD"
	'****** その他JOIN ******	
	'--- FC
	if apintSetteiTani < 3 then
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業 WITH(NOLOCK)"
		xSql = xSql & "            ON WK_マスタ.FCｵｰﾅｰ企業CD = M_企業.企業CD"
	end if		
	'--- 仕入先も単位指定の場合
	If (apintSetteiTani Mod 2) = 0 Then
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & "            ON WK_マスタ.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "           AND WK_マスタ.仕入先CD =M_企業仕入先.仕入先CD"
	End If
	'--- 大分類も単位指定の場合
	If apintChkDaibunrui = 1 Then
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_大分類 WITH(NOLOCK)"
		xSql = xSql & "            ON WK_マスタ.企業CD = M_大分類.企業CD"
		xSql = xSql & "           AND WK_マスタ.大分類CD = M_大分類.大分類CD"
	end if
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗仕入単価端数設定 M_店舗仕入単価端数設定_FC WITH(NOLOCK)"
	xSql = xSql & "            ON WK_マスタ.企業CD = M_店舗仕入単価端数設定_FC.企業CD"
	xSql = xSql & "           AND WK_マスタ.FCｵｰﾅｰ企業CD = M_店舗仕入単価端数設定_FC.FCｵｰﾅｰ企業CD"
	xSql = xSql & "           AND M_店舗仕入単価端数設定_FC.FCｵｰﾅｰ企業CD <> 0"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗仕入単価端数設定 M_店舗仕入単価端数設定_企業 WITH(NOLOCK)"
	xSql = xSql & "            ON WK_マスタ.企業CD = M_店舗仕入単価端数設定_企業.企業CD"
	xSql = xSql & "           AND M_店舗仕入単価端数設定_企業.FCｵｰﾅｰ企業CD = 0"
	'--- 価格設定
	Select Case apintDataViewFlg
	Case 1	'--- 全て
	Case 2	'--- 未設定
		xSql = xSql & "         WHERE WK_店舗仕入単価設定_食材_現.企業CD Is Null"
	Case 3	'--- 設定済
		xSql = xSql & "         WHERE WK_店舗仕入単価設定_食材_現.企業CD Is Not Null"
	End Select
	xSql = xSql & "       ) WK_食材"
	xSql = xSql & " WHERE WK_食材.企業CD = " & apstrKigyoCd
	if apintSetteiTani < 3 then
	'--- FCｵｰﾅｰ選択
		xSql = xSql & "   AND WK_食材.FCｵｰﾅｰ企業CD > 0"
		if apstrSelFCOwner <> "0" then
			xSql = xSql & "   AND WK_食材.FCｵｰﾅｰ企業CD IN (" & apstrSelFCOwner & ")"
		end if
	else
	'--- 店舗選択
		if apstrSelTenpoCD <> "0" then
			xSql = xSql & "   AND WK_食材.店舗CD IN (" & apstrSelTenpoCD & ")"
		end if
	end if
	'--- 仕入先選択
	if apstrSelShiire <> "0" and (apintSetteiTani Mod 2) = 0 then
		xSql = xSql & "   AND WK_食材.仕入先CD IN (" & clng(right(apstrSelShiire,8)) & ")"
	end if
	'--- 大分類選択
	if apintChkDaibunrui = 1 and apstrSelDaiBunrui <> "0" then
		xSql = xSql & "   AND WK_食材.大分類CD IN (" & cint(right(apstrSelDaiBunrui,4)) & ")"
	end if
	'--- 食材ｺｰﾄﾞ（From）
	if apintChkSyokuzai = 1 and apstrSyokuzaiCd_From <> "" then
		xSql = xSql & "   AND (WK_食材.企業食材CD >='" & apstrSyokuzaiCd_From & "')"
	end if
	'--- 食材ｺｰﾄﾞ（To）
	if apintChkSyokuzai = 1 and apstrSyokuzaiCd_To <> "" then
		xSql = xSql & "   AND (WK_食材.企業食材CD <='" & apstrSyokuzaiCd_To & "')"
	end if
	'--- 食材名称
	if apintChkSyokuzai = 1 and apstrSyokuzaiName <> "" then
		xSql = xSql & "   AND WK_食材.企業食材名称 like '%" & apstrSyokuzaiName & "%'"
	end if
	
	afCreateSQLMeisai_Syokuzai = xSql

End Function
%>

<%
Function afCreateSQLMeisai_Hasu()
'************************************************************************
'*  関数名　　: Function afCreateSQLMeisai_Hasu() 
'*  機能概要　: 明細取得用SQL作成(端数設定)
'*  引数　　　: 無し
'*  戻り値　　: 明細取得用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.10.11 新規作成  by 高木
'************************************************************************
Dim xSql

	afCreateSQLMeisai_Hasu = ""
	
	'■帳票データ抽出用SQL
	select case apintSetteiTaniFlg
	case 1	'--- 企業単位
	
		xSql = ""
		xSql = xSql & " select"
		xSql = xSql & "     WK_店舗.企業CD as ログイン企業CD"
		xSql = xSql & "     ,WK_店舗.FCｵｰﾅｰ企業CD"
		xSql = xSql & "     ,企業略称"
		xSql = xSql & "     ,端数桁数"
		xSql = xSql & "     ,端数処理区分"
		xSql = xSql & " from"
		xSql = xSql & "     ("
		xSql = xSql & "         SELECT"
		xSql = xSql & "             WK_選択店舗.企業CD"
		xSql = xSql & "             ,FCｵｰﾅｰ企業CD"
		xSql = xSql & "             ,FC区分"
		xSql = xSql & "         FROM"
		xSql = xSql & "             (" & cfGetSelectedTenpoSubQuery(apintFcKbn, apstrKigyoCd, apstrSvrUserId, apintTenpoKbn, apstrKitenDay, apstrKigyoCd, 0)
		xSql = xSql & "             ) WK_選択店舗"
		xSql = xSql & "             left join"
		xSql = xSql & "             M_店舗"
		xSql = xSql & "             on"
		xSql = xSql & "                 WK_選択店舗.企業CD = M_店舗.企業CD"
		xSql = xSql & "             and WK_選択店舗.店舗CD = M_店舗.店舗CD"
		if apstrSelFCOwner = "0" then
			xSql = xSql & "     where"
			xSql = xSql & "				FC区分 = 1"
			xSql = xSql & "			AND FCｵｰﾅｰ企業CD > 0"
		else
			xSql = xSql & "     where"
			xSql = xSql & "             M_店舗.FCｵｰﾅｰ企業CD IN (" & apstrSelFCOwner & ")"
			xSql = xSql & "         and FC区分 = 1"
			xSql = xSql & "			AND FCｵｰﾅｰ企業CD > 0"
		end if
		xSql = xSql & "         group by"
		xSql = xSql & "             WK_選択店舗.企業CD"
		xSql = xSql & "             ,FCｵｰﾅｰ企業CD"
		xSql = xSql & "             ,FC区分"
		xSql = xSql & "     )"
		xSql = xSql & "     WK_店舗"
		xSql = xSql & "     left join"
		xSql = xSql & "     M_企業"
		xSql = xSql & "     on"
		xSql = xSql & "         WK_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD"
		xSql = xSql & "     left join"
		xSql = xSql & "     M_店舗仕入単価端数設定"
		xSql = xSql & "     on"
		xSql = xSql & "         WK_店舗.企業CD = M_店舗仕入単価端数設定.企業CD"
		xSql = xSql & "     and WK_店舗.FCｵｰﾅｰ企業CD = M_店舗仕入単価端数設定.FCｵｰﾅｰ企業CD"

		Select Case apintDataViewFlg
			Case 1	'--- 全て
			Case 2	'--- 未設定
				xSql = xSql & " where (端数桁数 is Null" 
				xSql = xSql &	 " or  端数処理区分 is Null)" 
			Case 3	'--- 設定済
				xSql = xSql & " where (端数桁数 is Not Null" 
				xSql = xSql &	 " or  端数処理区分 is Not Null)" 
		End Select	

	case 3	'--- FC単位
	
		xSql = ""
		xSql = xSql & " select"
		xSql = xSql & "     M_企業.企業CD"
		xSql = xSql & "     ,isnull( FCｵｰﾅｰ企業CD , 0 ) as FCｵｰﾅｰ企業CD"
		xSql = xSql & "     ,企業略称"
		xSql = xSql & "     ,端数桁数"
		xSql = xSql & "     ,端数処理区分"
		xSql = xSql & " from"
		xSql = xSql & "     M_企業"
		xSql = xSql & "     left join"
		xSql = xSql & "    ("
 		xSql = xSql & "        select"
 		xSql = xSql & "            *"
 		xSql = xSql & "        from"
 		xSql = xSql & "            M_店舗仕入単価端数設定"
 		xSql = xSql & "        where"
 		xSql = xSql & "                企業CD = " & apstrKigyoCd
 		xSql = xSql & "            and FCｵｰﾅｰ企業CD = 0"
 		xSql = xSql & "    )"
 		xSql = xSql & "    WK_端数設定"
 		xSql = xSql & "     on"
		xSql = xSql & "         M_企業.企業CD = WK_端数設定.企業CD"
		xSql = xSql & " where"
		xSql = xSql & "         M_企業.企業CD = " & apstrKigyoCd

		Select Case apintDataViewFlg
			Case 1	'--- 全て
			Case 2	'--- 未設定
				xSql = xSql & " and (端数桁数 is Null" 
				xSql = xSql & "  or  端数処理区分 is Null)" 
			Case 3	'--- 設定済
				xSql = xSql & " and (端数桁数 is Not Null" 
				xSql = xSql & "  or  端数処理区分 is Not Null)" 
		End Select	
	
	end select 	
		
	'戻り値設定
	afCreateSQLMeisai_Hasu = xSql
	
End Function
%>

<%
Function afGetKensakuData()
'************************************************************************
'*  関数名　　: function afGetKensakuData() 
'*  機能概要　: 明細表示ﾃﾞｰﾀの取得(検索実行押下時)
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.10.11 新規作成  by 高木
'************************************************************************
Dim xResult
Dim xSql
Dim xSqlMeisai
Dim xSqlOrderBy
Dim xSql_FC
Dim xSql_Tenpo
Dim xSql_Shiiresaki
Dim xSql_Daibunrui
Dim xSql_Syokuzai
Dim xIdx
Dim xCnt

	afGetKensakuData = False

	'明細取得用SQL文作成
	if apintDispMode = 0 then
		
		'■価格設定単位の判断
		select case apintSetteiTani
		case 1
			if apintChkDaibunrui = 0 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_1		'--- FC
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_5		'--- FC＋大分類
			elseif apintChkDaibunrui = 0 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_7		'--- FC＋食材
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_13		'--- FC＋大分類＋食材
			end if
		case 2
			if apintChkDaibunrui = 0 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_3		'--- FC＋仕入先
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_9		'--- FC＋仕入先＋大分類
			elseif apintChkDaibunrui = 0 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_11		'--- FC＋仕入先＋食材
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_15		'--- FC＋仕入先＋大分類＋食材
			end if
		case 3
			if apintChkDaibunrui = 0 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_2		'--- 店舗
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_6		'--- 店舗＋大分類
			elseif apintChkDaibunrui = 0 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_8		'--- 店舗＋食材
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_14		'--- 店舗＋大分類＋食材
			end if
		case 4
			if apintChkDaibunrui = 0 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_4		'--- 店舗＋仕入先
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 0 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_10		'--- 店舗＋仕入先＋大分類
			elseif apintChkDaibunrui = 0 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_12		'--- 店舗＋仕入先＋食材
			elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 1 then
				apintKakakuSetteiTaniFlg = P_CON_KAKAKU_SETTEI_16		'--- 店舗＋仕入先＋大分類＋食材
			end if
		end select 
	
	
		'■設定単位数
		select case apintKakakuSetteiTaniFlg
		case 1, 2
			apstrTaniCount = 1
		case 3,4,5,6,7,8
			apstrTaniCount = 2
		case 9,10,11,12,13,14
			apstrTaniCount = 3
		case 15, 16
			apstrTaniCount = 4
		end select

		
		'■SQL作成
		xSql = ""
		
		Select Case apintKakakuSetteiTaniFlg
		Case 1									'--- FC
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql = xSql_FC

		Case 2									'--- 店舗
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql = xSql_Tenpo

		Case 3									'--- FC＋仕入先
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_FC

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,FCｵｰﾅｰ企業CD"
			xSql = xSql & "         ,仕入先CD"
			
		Case 4									'--- 店舗＋仕入先
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki
		
			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_Tenpo

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,店舗CD"
			xSql = xSql & "         ,仕入先CD"

		Case 5									'--- FC＋大分類
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_FC

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,FCｵｰﾅｰ企業CD"
			xSql = xSql & "         ,大分類CD"

		Case 6									'--- 店舗＋大分類
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_Tenpo

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,店舗CD"
			xSql = xSql & "         ,大分類CD"

		Case 7									'--- FC＋食材
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_FC

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,FCｵｰﾅｰ企業CD"
			xSql = xSql & "         ,企業食材CD"

		Case 8									'--- 店舗＋食材
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_Tenpo

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,店舗CD"
			xSql = xSql & "         ,企業食材CD"

		Case 9									'--- FC＋仕入先＋大分類
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_FC

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,FCｵｰﾅｰ企業CD"
			xSql = xSql & "         ,仕入先CD"
			xSql = xSql & "         ,大分類CD"

		Case 10									'--- 店舗＋仕入先＋大分類
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_Tenpo

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui
			
			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,店舗CD"
			xSql = xSql & "         ,仕入先CD"
			xSql = xSql & "         ,大分類CD"

		Case 11									'--- FC＋仕入先＋食材
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_FC

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,FCｵｰﾅｰ企業CD"
			xSql = xSql & "         ,仕入先CD"
			xSql = xSql & "         ,企業食材CD"

		Case 12									'--- 店舗＋仕入先＋食材
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_Tenpo

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,店舗CD"
			xSql = xSql & "         ,仕入先CD"
			xSql = xSql & "         ,企業食材CD"
			
		Case 13									'--- FC＋大分類＋食材
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_FC

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,FCｵｰﾅｰ企業CD"
			xSql = xSql & "         ,大分類CD"
			xSql = xSql & "         ,企業食材CD"

		Case 14									'--- 店舗＋大分類＋食材
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_Tenpo

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,店舗CD"
			xSql = xSql & "         ,大分類CD"
			xSql = xSql & "         ,企業食材CD"
			
		Case 15									'--- FC＋仕入先＋大分類＋食材
			xSql_FC = afCreateSQLMeisai_FCOwner
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_FC

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,FCｵｰﾅｰ企業CD"
			xSql = xSql & "         ,仕入先CD"
			xSql = xSql & "         ,大分類CD"
			xSql = xSql & "         ,企業食材CD"
			
		Case 16									'--- 店舗＋仕入先＋大分類＋食材
			xSql_Tenpo = afCreateSQLMeisai_Tenpo
			xSql_Shiiresaki = afCreateSQLMeisai_Shiiresaki
			xSql_Daibunrui = afCreateSQLMeisai_Daibunrui
			xSql_Syokuzai = afCreateSQLMeisai_Syokuzai

			xSql = xSql & " SELECT * FROM "
			xSql = xSql & " ( "

			xSql = xSql & xSql_Tenpo

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Shiiresaki

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Daibunrui

			xSql = xSql & " UNION "

			xSql = xSql & xSql_Syokuzai

			xSql = xSql & " ) WK_Meisai"
			xSql = xSql & "     ORDER BY"
			xSql = xSql & "         企業CD"
			xSql = xSql & "         ,店舗CD"
			xSql = xSql & "         ,仕入先CD"
			xSql = xSql & "         ,大分類CD"
			xSql = xSql & "         ,企業食材CD"
			
		End Select

	else
		xSql = afCreateSQLMeisai_Hasu()
	end if

	'検索データが標示可能かを判断する
	xResult = cfMkArraySearchData(xSql,apintMeisaiDataCnt,apstrMeisaiData,False)
	Select Case xResult	
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call asErrorHTML(SQL_DATA_DEL)
		Exit Function	
	Case SQL_DATA_NONE
	'該当データ無し
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function	
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function	
	Case SQL_SUCCESS
		
		if apintDispMode = 0 then
		
			'--- 検索データが標示可能件数より多い場合は警告メッセージ表示
			If apintMeisaiDataCnt > Cint(P_CON_MEISAI_MAX_COUNT) Then
				Call asErrorHTML(11)
				Exit Function
			End If
		
		End If
		
'--- デバッグ用
''Call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Debug", SESSION("PROCID"))
		
	End Select

	afGetKensakuData = True
	
End Function
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成（価格設定）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.6 新規作成 by 高木
'************************************************************************
	'/** 定数宣言 **/
	Const CON_NULL = ""

	'/** 変数宣言 **/
	'--- キー情報
	Dim xSelSetteiFlg		'--- 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
	Dim xSetteiNm
	Dim xCode
	Dim xName
	'--- 現情報
	Dim xValSetteiKbn_Now
	Dim xValKakakuSettei_Now
	Dim xWK_SetteiKbn_Now
	Dim xWK_KakakuSettei_Now
	Dim xAfterTanka_Now

	'--- 新情報
	Dim xStartDay_New
	Dim xValSetteiKbn_New
	Dim xValKakakuSettei_New
	Dim xWK_SetteiKbn_New
	Dim xWK_KakakuSettei_New
	Dim xAfterTanka_New

	Dim xParcent_Now
	Dim xParcent_New

	Dim xTopCode
	Dim xTop1DataNm
	Dim xTop2DataNm
	Dim xTop3DataNm

	Dim xBGColor		'--- 明細背景色
	Dim xDataIdx		'--- ﾃﾞｰﾀのｲﾝﾃﾞｯｸｽ
	Dim xMeisaiRowIdx	'--- 明細表示行のｲﾝﾃﾞｯｸｽ
	Dim xItems
	Dim xKeyBreakCnt
	Dim xPageFlg		'--- 明細ﾃﾞｰﾀが今回表示件数内であるかのﾌﾗｸ（0:表示件数以上、1:表示件数内）
	Dim xHeadCheck1
	Dim xHeadCheck2
	Dim xHeadCheck3
	Dim xHeadCheck4


	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
  <form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML(0) %>

<!-- 明細部 -->
	<br>
	<table class="tbl_radius tbl_shadow tbl_border">
	  <colgroup>
	    <col style="width: 62px">
	    <col style="width: 100px">
	    <col style="width: 250px">
	    <col style="width: 65px">
	    <col style="width: 65px">
	    <col style="width: 80px">
	    <col style="width: 80px">
	    <col style="width: 65px">
	    <col style="width: 65px">
	    <col style="width: 80px">
	  </colgroup>
	  <tr>
	    <td class="cell_header cell_center" rowspan="2">設定<br>単位</td>
	    <td class="cell_header cell_center" rowspan="2">コード</td>
	    <td class="cell_header cell_center" rowspan="2">名称【規格】</td>
	    <td class="cell_header cell_center" colspan="3">現情報</td>
	    <td class="cell_header cell_center" colspan="4">新情報</td></tr>
	  <tr>
	    <td class="cell_header cell_center">設定区分</td>
	    <td class="cell_header cell_center">価格設定</td>
	    <td class="cell_header cell_center">適用後単価</td>
	    <td class="cell_header cell_center">適用開始日</td>
	    <td class="cell_header cell_center">設定区分</td>
	    <td class="cell_header cell_center">価格設定</td>
	    <td class="cell_header cell_center">適用後単価</td>
	  </tr>
<%  
	xPageFlg = 0

	'--- 最終ﾍﾟｰｼﾞの場合の末尾ﾃﾞｰﾀIndexの調整
	if apintMeisaiDataCnt <= apintP_End_DataIdx then
		apintP_End_DataIdx = apintMeisaiDataCnt -1
		xPageFlg = 1
	end if 
	
	'■初期化
	xHeadCheck1 = 0
	xHeadCheck2 = 0
	xHeadCheck3 = 0
	xHeadCheck4 = 0
	xDataIdx = apintP_Start_DataIdx
	xMeisaiRowIdx = 0
	
	Do until xDataIdx > apintP_End_DataIdx
	
		'--- 単位NO
		xSelSetteiFlg = apstrMeisaiData(0, xDataIdx)
		
		'--- 設定単位、選択ｺｰﾄﾞ
		xSetteiNm	= afGetSetteiNm(xSelSetteiFlg)
		xCode		= afGetCode(xSelSetteiFlg, xDataIdx)
		xKeyBreakCnt = afGetKeyBreakCnt(xSelSetteiFlg)
		Select Case xSelSetteiFlg
		Case 1
			xTop1DataNm = apstrMeisaiData(6, xDataIdx)
		Case 2
			xTop1DataNm = apstrMeisaiData(6, xDataIdx)
		Case 3
			xTop2DataNm = apstrMeisaiData(6, xDataIdx)
		Case 4
			xTop3DataNm = apstrMeisaiData(6, xDataIdx)
		Case 5
		End Select		
		
		'割り込んで上位のヘッダーを出すか判定
		If apintSetteiTani = 1 Or apintSetteiTani = 2 Then
			'FCｵｰﾅｰ
			If xSelSetteiFlg = 1 Then
				xHeadCheck1 = afGetCode(1, xDataIdx)
			End If
			If xSelSetteiFlg = 3 Or xSelSetteiFlg = 4 Or xSelSetteiFlg = 5 Then
				If CLng(xHeadCheck1) <> CLng(afGetCode(1, xDataIdx)) Then
					Call asMakeAppendHeader(1, xDataIdx, xMeisaiRowIdx)
					xHeadCheck1 = afGetCode(1, xDataIdx)
				End If
			End If
		End If
		If apintSetteiTani = 3 Or apintSetteiTani = 4 Then
			'店舗
			If xSelSetteiFlg = 2 Then
				xHeadCheck2 = afGetCode(2, xDataIdx)
			End If
			If xSelSetteiFlg = 3 Or xSelSetteiFlg = 4 Or xSelSetteiFlg = 5 Then
				If CLng(xHeadCheck2) <> CLng(afGetCode(2, xDataIdx)) Then
					Call asMakeAppendHeader(2, xDataIdx, xMeisaiRowIdx)
					xHeadCheck2 = afGetCode(2, xDataIdx)
				End If
			End If
		End If
		If (apintSetteiTani Mod 2) = 0 Then
			'仕入先
			If xSelSetteiFlg = 3 Then
				xHeadCheck3 = afGetCode(3, xDataIdx)
			End If
			If xSelSetteiFlg = 4 Or xSelSetteiFlg = 5 Then
				If CLng(xHeadCheck3) <> CLng(afGetCode(3, xDataIdx)) Then
					Call asMakeAppendHeader(3, xDataIdx, xMeisaiRowIdx)
					xHeadCheck3 = afGetCode(3, xDataIdx)
				End If
			End If
		End If
		If apintChkDaibunrui = 1 Then
			'大分類
			If xSelSetteiFlg = 4 Then
				xHeadCheck4 = afGetCode(4, xDataIdx)
			End If
			If xSelSetteiFlg = 5 Then
				If CLng(xHeadCheck4) <> CLng(afGetCode(4, xDataIdx)) Then
					Call asMakeAppendHeader(4, xDataIdx, xMeisaiRowIdx)
					xHeadCheck4 = afGetCode(4, xDataIdx)
				End If
			End If
		End If


		'■■■　キー情報　■■■
		'--- 名称（規格）
		if xSelSetteiFlg = 5 And apstrMeisaiData(7, xDataIdx) <> ""then
			xName = apstrMeisaiData(6, xDataIdx) & "【 " & apstrMeisaiData(7, xDataIdx)  & " 】" 
		else
			xName = apstrMeisaiData(6, xDataIdx) 
		end if
				
		'■■■　現情報　■■■
		xValSetteiKbn_Now	 = apstrMeisaiData(8, xDataIdx)
		xValKakakuSettei_Now = apstrMeisaiData(9, xDataIdx)
		'--- 設定区分、価格設定
		if isnull(xValSetteiKbn_Now) or isnull(xValKakakuSettei_Now) then 
			xValSetteiKbn_Now	 = CON_NULL
			xValKakakuSettei_Now = CON_NULL
		else
		end if
		xWK_SetteiKbn_Now		= afGetValSetteiKbn(xSelSetteiFlg, apstrMeisaiData(8, xDataIdx), apstrMeisaiData(9, xDataIdx))
		xWK_KakakuSettei_Now	= afGetValKakakuSettei(xSelSetteiFlg, apstrMeisaiData(8, xDataIdx), apstrMeisaiData(9, xDataIdx))
		xParcent_Now			= afGetValParcent(xSelSetteiFlg, apstrMeisaiData(8, xDataIdx), apstrMeisaiData(9, xDataIdx))
	
		'--- 適用後単価
		if xSelSetteiFlg = 5 and xValSetteiKbn_Now <> "" and xValKakakuSettei_Now <> "" then 
			if IsNull(apstrMeisaiData(10, xDataIdx)) then
				xAfterTanka_Now = CON_NULL
			else
				xAfterTanka_Now = apstrMeisaiData(10, xDataIdx)
			end if
		else
			xAfterTanka_Now = CON_NULL
		end if
		
		'■■■　新情報　■■■
		'--- 適用開始日
		xStartDay_New	 = apstrMeisaiData(11, xDataIdx)
		if IsNull(xStartDay_New) then xStartDay_New = "" end if

		'--- 設定区分、価格設定
		xValSetteiKbn_New	 = apstrMeisaiData(12, xDataIdx)
		xValKakakuSettei_New = apstrMeisaiData(13, xDataIdx)
		if isnull(xValSetteiKbn_New) or isnull(xValKakakuSettei_New) then 
			xValSetteiKbn_New	 = CON_NULL
			xValKakakuSettei_New = CON_NULL
		end if
		xWK_SetteiKbn_New		= afGetValSetteiKbn(xSelSetteiFlg, apstrMeisaiData(12, xDataIdx), apstrMeisaiData(13, xDataIdx))
		xWK_KakakuSettei_New	= afGetValKakakuSettei(xSelSetteiFlg, apstrMeisaiData(12, xDataIdx), apstrMeisaiData(13, xDataIdx))
		xParcent_New			= afGetValParcent(xSelSetteiFlg, apstrMeisaiData(12, xDataIdx), apstrMeisaiData(13, xDataIdx))
		
		'--- 適用後単価
		if xSelSetteiFlg = 5 and xValSetteiKbn_New <> "" and xValKakakuSettei_New <> "" then 
			if IsNull(apstrMeisaiData(14, xDataIdx)) then
				xAfterTanka_New = CON_NULL
			else
				xAfterTanka_New = apstrMeisaiData(14, xDataIdx)
			end if
		else
			xAfterTanka_New = CON_NULL
		end if

		'■ﾘﾝｸ用の引継ぎﾃﾞｰﾀ作成
		xTopCode = afGetTopCode(xKeyBreakCnt, apstrMeisaiData(2, xDataIdx), apstrMeisaiData(3, xDataIdx), apstrMeisaiData(4, xDataIdx), xDataIdx)
	
		xItems = afGetLinkItem(xSelSetteiFlg, apstrMeisaiData(1, xDataIdx), xCode, xName, apstrTaniCount, xTopCode, xKeyBreakCnt, xMeisaiRowIdx)
		
		'■背景色設定
		xBGColor = afGetBGColor(xSelSetteiFlg)        
%>		
		<tr id="divKakaku_<%= xMeisaiRowIdx %>">
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xSetteiNm %></td>
		  <td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText" onclick="asjOpenTouroku(<% = xItems %>);"><%= xCode %></span></td>
		  <td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText" onclick="asjOpenTouroku(<% = xItems %>);"><%= xName %></span></td>
		<%'■■■現情報■■■ %>
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xWK_SetteiKbn_Now %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xWK_KakakuSettei_Now) %><%= xParcent_Now %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xAfterTanka_Now) %></td>
		<%'■■■新情報■■■ %>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= xStartDay_New %></td>
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xWK_SetteiKbn_New %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xWK_KakakuSettei_New) %><%= xParcent_New %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xAfterTanka_New) %></td>
		</tr>
<%				
		xDataIdx = xDataIdx + 1
		xMeisaiRowIdx = xMeisaiRowIdx + 1
	Loop
%>
	</table>
<%  '共通隠し項目作成
	Call asMakeCommonHidden_MeisaiHTML() %>
  </form>

<%
End Sub 

Sub asMakeAppendHeader(ByRef xSelSetteiFlg, ByRef xDataIdx, ByRef xMeisaiRowIdx)
'************************************************************************
'*  関数名　　: Sub asMakeAppendHeader() 
'*  機能概要　: ﾍｯﾀﾞの追加出力
'*  引数　　　: ByRef xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*		　　　: ByRef xDataIdx ﾃﾞｰﾀのｲﾝﾃﾞｯｸｽ
'*		　　　: ByRef xMeisaiRowIdx 明細表示行のｲﾝﾃﾞｯｸｽ
'*  備考　　　:
'*  更新履歴　: Rev 11.10.27 新規作成 by 高木
'************************************************************************
Dim xIdx	'捜索用IDX
Dim xSetteiNm
Dim xItems
Dim xCode
Dim xName
Dim xKeyBreakCnt
Dim xWK_SetteiKbn_Now
Dim xWK_KakakuSettei_Now
Dim xParcent_Now
Dim xAfterTanka_Now
Dim xStartDay_New
Dim xWK_SetteiKbn_New
Dim xWK_KakakuSettei_New
Dim xParcent_New
Dim xAfterTanka_New

Dim xBGColor    '--- 明細背景色

	xIdx = xDataIdx -1
	Do until xIdx < 0
		If CInt(apstrMeisaiData(0, xIdx)) = CInt(xSelSetteiFlg) Then
			Select Case xSelSetteiFlg
			Case 1
				If CLng(apstrMeisaiData(2, xIdx)) <> CLng(apstrMeisaiData(2, xDataIdx)) Then
					xIdx = -1
				End IF
			Case 2
				If CLng(apstrMeisaiData(2, xIdx)) <> CLng(apstrMeisaiData(2, xDataIdx)) Then
					xIdx = -1
				End IF
			Case 3
				If CLng(apstrMeisaiData(3, xIdx)) <> CLng(apstrMeisaiData(3, xDataIdx)) Then
					xIdx = -1
				End IF
			Case 4
				If CLng(apstrMeisaiData(4, xIdx)) <> CLng(apstrMeisaiData(4, xDataIdx)) Then
					xIdx = -1
				End IF
			Case Else
				Exit Sub
			End Select		
			Exit Do
		End If
		xIdx = xIdx - 1
	Loop
	
	If xIdx < 0 Then
		Select Case xSelSetteiFlg
		Case 1
			xCode				= apstrMeisaiData(2, xDataIdx)
			xName				= apstrMeisaiData(15, xDataIdx)
		Case 2
			xCode				= apstrMeisaiData(2, xDataIdx)
			xName				= apstrMeisaiData(15, xDataIdx)
		Case 3
			xCode				= apstrMeisaiData(3, xDataIdx)
			xName				= apstrMeisaiData(16, xDataIdx)
		Case 4
			xCode				= apstrMeisaiData(4, xDataIdx)
			xName				= apstrMeisaiData(17, xDataIdx)
		Case Else
			Exit Sub
		End Select
		xSetteiNm				= afGetSetteiNm(xSelSetteiFlg)
		xBGColor = afGetBGColor(xSelSetteiFlg)
%>		
		<tr id="divKakaku_<%= xMeisaiRowIdx %>">
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xSetteiNm %></td>
		  <td class="cell_field cell_left <%=xBGColor%>"><%= xCode %></td>
		  <td class="cell_field cell_left <%=xBGColor%>"><%= xName %></td>
		<%'■■■現情報新情報は出力対象外なので抹消■■■ %>
		  <td class="cell_field cell_center <%=xBGColor%>">&nbsp;</td>
		  <td class="cell_field cell_right  <%=xBGColor%>">&nbsp;</td>
		  <td class="cell_field cell_right  <%=xBGColor%>">&nbsp;</td>
		  <td class="cell_field cell_right  <%=xBGColor%>">&nbsp;</td>
		  <td class="cell_field cell_center <%=xBGColor%>">&nbsp;</td>
		  <td class="cell_field cell_right  <%=xBGColor%>">&nbsp;</td>
		  <td class="cell_field cell_right  <%=xBGColor%>">&nbsp;</td>
		</tr>
<%		
	Else
		xSetteiNm				= afGetSetteiNm(xSelSetteiFlg)
		xCode					= afGetCode(xSelSetteiFlg, xIdx)
		xName					= apstrMeisaiData(6, xIdx)
		xKeyBreakCnt			= afGetKeyBreakCnt(xSelSetteiFlg)
		xWK_SetteiKbn_Now		= afGetValSetteiKbn(xSelSetteiFlg, apstrMeisaiData(8, xIdx), apstrMeisaiData(9, xIdx))
		xWK_KakakuSettei_Now	= afGetValKakakuSettei(xSelSetteiFlg, apstrMeisaiData(8, xIdx), apstrMeisaiData(9, xIdx))
		xParcent_Now			= afGetValParcent(xSelSetteiFlg, apstrMeisaiData(8, xIdx), apstrMeisaiData(9, xIdx))
		xAfterTanka_Now			= ""
		xStartDay_New			= apstrMeisaiData(11, xIdx)
		xWK_SetteiKbn_New		= afGetValSetteiKbn(xSelSetteiFlg, apstrMeisaiData(12, xIdx), apstrMeisaiData(13, xIdx))
		xWK_KakakuSettei_New	= afGetValKakakuSettei(xSelSetteiFlg, apstrMeisaiData(12, xIdx), apstrMeisaiData(13, xIdx))
		xParcent_New			= afGetValParcent(xSelSetteiFlg, apstrMeisaiData(12, xIdx), apstrMeisaiData(13, xIdx))
		xAfterTanka_New			= ""
		
		xTopCode				= afGetTopCode(xKeyBreakCnt, apstrMeisaiData(2, xIdx), apstrMeisaiData(3, xIdx), apstrMeisaiData(4, xIdx), xIdx)
		xItems					= afGetLinkItem(xSelSetteiFlg, apstrMeisaiData(1, xIdx), xCode, xName, apstrTaniCount, xTopCode, xKeyBreakCnt, xMeisaiRowIdx)
	
		xBGColor = afGetBGColor(xSelSetteiFlg)
%>		
		<tr id="divKakaku_<%= xMeisaiRowIdx %>">
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xSetteiNm %></td>
		  <td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText" onclick="asjOpenTouroku(<% = xItems %>);"><%= xCode %></span></td>
		  <td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText" onclick="asjOpenTouroku(<% = xItems %>);"><%= xName %></span></td>
		<%'■■■現情報■■■ %>
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xWK_SetteiKbn_Now %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xWK_KakakuSettei_Now) %><%= xParcent_Now %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xAfterTanka_Now) %></td>
		<%'■■■新情報■■■ %>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= xStartDay_New %></td>
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xWK_SetteiKbn_New %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xWK_KakakuSettei_New) %><%= xParcent_New %></td>
		  <td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xAfterTanka_New) %></td>
		</tr>
<%		
	End If
	
	xMeisaiRowIdx = xMeisaiRowIdx + 1	'--- 明細表示行ｲﾝﾃﾞｯｸｽ ｶｳﾝﾄUP
End Sub 

Function afGetSetteiNm(xSelSetteiFlg)
'************************************************************************
'*  関数名　　: Sub afGetSetteiNm() 
'*  機能概要　: 明細画面「設定単位」の表示取得
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*  備考　　　:
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************

	Select Case xSelSetteiFlg
	Case 1
		afGetSetteiNm = "FCｵｰﾅｰ"
	Case 2
		afGetSetteiNm = "店舗"
	Case 3
		afGetSetteiNm = "仕入先"
	Case 4
		afGetSetteiNm = "大分類"
	Case 5
		afGetSetteiNm = "食材"
	Case Else
		afGetSetteiNm = ""
	End Select
End Function

Function afGetCode(xSelSetteiFlg, xDataIdx)
'************************************************************************
'*  関数名　　: Sub afGetCode() 
'*  機能概要　: 明細画面「ｺｰﾄﾞ」の表示取得
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*		　　　: xDataIdx ﾃﾞｰﾀのｲﾝﾃﾞｯｸｽ
'*  備考　　　:
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************

	Select Case xSelSetteiFlg
	Case 1
		afGetCode = apstrMeisaiData(2, xDataIdx)
	Case 2
		afGetCode = apstrMeisaiData(2, xDataIdx)
	Case 3
		afGetCode = apstrMeisaiData(3, xDataIdx)
	Case 4
		afGetCode = apstrMeisaiData(4, xDataIdx)
	Case 5
		afGetCode = apstrMeisaiData(5, xDataIdx)
	Case Else
		afGetCode = ""
	End Select
End Function

Function afGetKeyBreakCnt(xSelSetteiFlg)
'************************************************************************
'*  関数名　　: Sub afGetKeyBreakCnt() 
'*  機能概要　: 対象行データの単位階層を取得（ｷｰﾌﾞﾚｲｸ判断用）
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*  備考　　　:
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************
Dim xKeyBreakCnt
	xKeyBreakCnt  = 0	'--- ｷｰﾌﾞﾚｲｸｺｰﾄﾞ
	Select Case xSelSetteiFlg
	Case 1
		xKeyBreakCnt = 1
	Case 2
		xKeyBreakCnt = 1
	Case 3
		xKeyBreakCnt = 2
	Case 4
		Select Case apintKakakuSetteiTaniFlg
		Case 5,6,13,14
			xKeyBreakCnt = 2
		Case 9,10,15,16
			xKeyBreakCnt = 3
		End Select
	Case 5
		Select Case apstrTaniCount
		Case 2
			xKeyBreakCnt = 2
		Case 3
			xKeyBreakCnt = 3
		Case 4
			xKeyBreakCnt = 4
		End Select
	End Select		
	afGetKeyBreakCnt = xKeyBreakCnt
End Function

Function afGetValSetteiKbn(xSelSetteiFlg, xValSetteiKbn, xValKakakuSettei)
'************************************************************************
'*  関数名　　: Sub afGetValSetteiKbn() 
'*  機能概要　: データ「UP率、UP額」より設定区分を判断
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*		　　　: xValSetteiKbn データUP率
'*		　　　: xValKakakuSettei データUP額
'*  備考　　　:
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************
Dim xResult
	'--- 設定区分、価格設定
	if isnull(xValSetteiKbn) or isnull(xValKakakuSettei) then 
		xResult	 = ""
	else
		if xValSetteiKbn <> 0 and xValKakakuSettei = 0 then		'--- UP率
			xResult = P_CON_SETTEI_KBN_1
		elseif xValSetteiKbn = 1 and xValKakakuSettei <> 0 then	'--- UP額
			xResult = P_CON_SETTEI_KBN_2
		elseif (xValSetteiKbn = 0) _
			or (xValSetteiKbn = 0 and xValKakakuSettei = 0) then	'--- 固定額
			xResult = P_CON_SETTEI_KBN_3
		else
			xResult	 = ""
		end if
	end if
	afGetValSetteiKbn = xResult
End Function

Function afGetValKakakuSettei(xSelSetteiFlg, xValSetteiKbn, xValKakakuSettei)
'************************************************************************
'*  関数名　　: Sub afGetValKakakuSettei() 
'*  機能概要　: データ「UP率、UP額」より価格設定を判断
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*		　　　: xValSetteiKbn データUP率
'*		　　　: xValKakakuSettei データUP額
'*  備考　　　: 区分「UP率」の場合画面表示とデータが異なる（例.画面5%、データ1.05）
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************
Dim xResult
	'--- 設定区分、価格設定
	if isnull(xValSetteiKbn) or isnull(xValKakakuSettei) then 
		xResult	 = ""
	else
		if xValSetteiKbn <> 0 and xValKakakuSettei = 0 then		'--- UP率
			xResult = (xValSetteiKbn -1) * 100		'--- 区分:UP率の画面表示仕様
		elseif xValSetteiKbn = 1 and xValKakakuSettei <> 0 then	'--- UP額
			xResult = xValKakakuSettei
		elseif (xValSetteiKbn = 0) _
			or (xValSetteiKbn = 0 and xValKakakuSettei = 0) then	'--- 固定額
			xResult = xValKakakuSettei
		else
			xResult	 = ""
		end if
	end if
	afGetValKakakuSettei = xResult
End Function

Function afGetValParcent(xSelSetteiFlg, xValSetteiKbn, xValKakakuSettei)
'************************************************************************
'*  関数名　　: Sub afGetValParcent() 
'*  機能概要　: 設定区分がUP率の場合表示「％」を画面に表示する
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*		　　　: xValSetteiKbn データUP率
'*		　　　: xValKakakuSettei データUP額
'*  備考　　　: 区分「UP率」の場合画面表示とデータが異なる（例.画面5%、データ1.05）
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************
Const CON_PARCENT = "%"
Dim xResult
	'--- 設定区分、価格設定
	if isnull(xValSetteiKbn) or isnull(xValKakakuSettei) then 
		xResult	 = ""
	else
		if xValSetteiKbn <> 0 and xValKakakuSettei = 0 then		'--- UP率
			xResult = CON_PARCENT
		elseif xValSetteiKbn = 1 and xValKakakuSettei <> 0 then	'--- UP額
			xResult = ""
		elseif (xValSetteiKbn = 0) _
			or (xValSetteiKbn = 0 and xValKakakuSettei = 0) then	'--- 固定額
			xResult = ""
		else
			xResult	 = ""
		end if
	end if
	afGetValParcent = xResult
End Function

Function afGetTopCode(xKeyBreakCnt, xTop1Code, xTop2Code, xTop3Code, DataIdx)
'************************************************************************
'*  関数名　　: Sub afGetTopCode() 
'*  機能概要　: 登録画面引渡しデータとして上位単位のｺｰﾄﾞを取得
'*  引数　　　: xKeyBreakCnt 対象行データの単位階層
'*		　　　: xTop1Code, xTop2Code, xTop3Code 上位単位のｺｰﾄﾞ
'*		　　　: DataIdx データｲﾝﾃﾞｯｸｽ
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************
Dim xTopCode

	xTopCode = ""
	
	select case apstrTaniCount
	case 1
	case 2
		if xKeyBreakCnt >= 2 then
			xTopCode = xTop1Code		'--- FC/店舗
		end if
	case 3
		if xKeyBreakCnt >= 2 then
			xTopCode = xTop1Code		'--- FC/店舗
			if xKeyBreakCnt >= 3 then
				select case apintKakakuSetteiTaniFlg
				case 13,14
					xTopCode = xTopCode & "," & xTop3Code	'--- 大分類
				case else
					xTopCode = xTopCode & "," & xTop2Code	'--- 仕入先
				end select
			end if
		end if	
	case 4
		if xKeyBreakCnt >= 2 then
			xTopCode = xTop1Code
			if xKeyBreakCnt >= 3 then
				xTopCode = xTopCode & "," & xTop2Code
				if xKeyBreakCnt >= 4 then
					xTopCode = xTopCode & "," & xTop3Code	'--- 大分類
				end if
			end if
		end if
	end select
	afGetTopCode = xTopCode
End Function

Function afGetLinkItem(xSelSetteiFlg, xKigyoCd, xCode, xName, xTaniCount, xTopCode, xKeyBreakCnt, xMeisaiRowIdx)
'************************************************************************
'*  関数名　　: Sub afGetLinkItem() 
'*  機能概要　: リンク引数項目の設定
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*		　　　: xKigyoCd 
'*		　　　: xCode
'*		　　　: xName			
'*		　　　: xTaniCount 
'*		　　　: xTopCode
'*		　　　: xKeyBreakCnt
'*		　　　: xMeisaiRowIdx
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************
Dim xItems
	xItems = ""
	xItems = xItems & "'"	& xSelSetteiFlg					'--- 選択設定単位NO (1:FC、2:店舗、3:仕入先、4:大分類、5:食材)
	xItems = xItems & "','"	& apstrMeisaiData(1, xDataIdx)	'--- 企業ｺｰﾄﾞ
	xItems = xItems & "','" & xCode							'--- 選択ｺｰﾄﾞ 
	xItems = xItems & "','" & xName							'--- 選択名称 
	xItems = xItems & "','" & xTaniCount					'--- 上位項目数 
	xItems = xItems & "','" & xTopCode						'--- 上位項目ｺｰﾄﾞ　
	xItems = xItems & "','" & xKeyBreakCnt					'--- 選択ﾚｺｰﾄﾞの単位階層
	xItems = xItems & "','" & xMeisaiRowIdx					'--- 明細行Index
	xItems = xItems & "'"
	afGetLinkItem = xItems
End Function

Function afGetBGColor(xSelSetteiFlg)
'************************************************************************
'*  関数名　　: Sub afGetBGColor() 
'*  機能概要　: 対象行の背景色を設定
'*  引数　　　: xSelSetteiFlg 選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.28 新規作成 by 高木
'************************************************************************
Dim xBGColor
	'■背景色設定
	xBGColor = "cell_field"
	If xSelSetteiFlg < 3 Then
		xBGColor = "cell_field2"
	elseif xSelSetteiFlg < 4 then
		xBGColor = "cell_field4"
	elseif xSelSetteiFlg < 5 then
		xBGColor = "cell_field3"
	End If
	afGetBGColor = xBGColor
End Function
 
%>

<%
Sub asMakeMeisai_HusuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisai_HusuHTML() 
'*  機能概要　: 明細HTML作成（価格設定）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.7 新規作成 by 高木
'************************************************************************
	Dim xSetteiNm
	Dim xHasuKeta
	Dim xHasuKbn

	Dim xBGColor    '--- 明細背景色
	Dim xIdx		'--- ﾙｰﾌﾟｶｳﾝﾀ
	Dim xIdx2		'--- ﾙｰﾌﾟｶｳﾝﾀ2		
	Dim xItems


	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
  <form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML(0) %>

<!-- 明細部 -->
	<br>
	<table width="535px" class="tbl_radius tbl_shadow tbl_border">
	  <colgroup>
	    <col width="70px">
	    <col width="250px">
	    <col width="100px">
	    <col width="100px">
	  </colgroup>
	  <tr>
	    <td class="cell_header cell_center">設定単位</td>
	    <td class="cell_header cell_center">名　称</td>
	    <td class="cell_header cell_center">端数桁数</td>
	    <td class="cell_header cell_center">端数処理区分</td>
	  </tr>
<%
	'--- 最終ﾍﾟｰｼﾞの場合の末尾ﾃﾞｰﾀIndexの調整
	if apintMeisaiDataCnt <= apintP_End_DataIdx then
		apintP_End_DataIdx = apintMeisaiDataCnt -1
	end if 
	
	xIdx = apintP_Start_DataIdx
	Do until xIdx > apintP_End_DataIdx
	  
		'--- 背景色設定
		xBGColor = "cell_field"

		select case apintSetteiTaniFlg
		case 1
			xSetteiNm = "FCｵｰﾅｰ"
		case 3
			xSetteiNm = "企業"
		end select
		
		'--- 端数桁数
		xHasuKeta = apstrMeisaiData(3, xIdx)
		xHasuKeta = ""
		if isnull(apstrMeisaiData(3, xIdx)) = false then 
			select case cstr(apstrMeisaiData(3, xIdx))
			case 1
				xHasuKeta = P_CON_HASUKETA_1
			case 2
				xHasuKeta = P_CON_HASUKETA_2
			case 3
				xHasuKeta = P_CON_HASUKETA_3
			end select
		end if
		
		'--- 端数処理区分	
		xHasuKbn = ""
		if isnull(apstrMeisaiData(4, xIdx)) = false then 
			select case cstr(apstrMeisaiData(4, xIdx))
			case 1
				xHasuKbn = P_CON_HASUKBN_1
			case 2
				xHasuKbn = P_CON_HASUKBN_2
			case 3
				xHasuKbn = P_CON_HASUKBN_3
			end select
		end if
		
		'■ﾘﾝｸ用の引継ぎﾃﾞｰﾀ作成
		xItems = "'" & apintDispMode & "','" & apintSetteiTaniFlg & "'"
		for xIdx2 = 0 to Ubound(apstrMeisaiData, 1) - 2	'--- 設定項目はﾘﾝｸ先でﾃﾞｰﾀ取得
			xItems = xItems & ",'" & apstrMeisaiData(xIdx2, xIdx) & "'"
		next
		xItems = xItems & ",'" & xIdx & "'"
		
%>		
		<tr id="idHasu_<%= xIdx %>">
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xSetteiNm %></td>
		  <td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText"
			  onclick="asjOpenTouroku_Hasu(<% = xItems %>);"><%= apstrMeisaiData(2, xIdx) %></span></td>
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xHasuKeta %></td>
		  <td class="cell_field cell_center <%=xBGColor%>"><%= xHasuKbn %></td>
		</tr>
<%		
		xIdx = xIdx +1
	Loop
%>
	</table>
<%  '■共通隠し項目作成
	Call asMakeCommonHidden_MeisaiHTML() 
	'--- 個別項目
%>	<input type="hidden" name="hidHasuKeta"		value="<%= apintHyojiKensu %>">
	
  </form>
<%
End Sub 
%>

<%
Sub asMakeKensakuInfoHTML(xErr)
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  戻り値　　: xErr: ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 11.10.14 新規作成  by 池松
'************************************************************************	
	Dim xIdx
	Dim xDivWidth
	Dim xDivHeight    
	Dim xBackBtn
	Dim xNextBtn
	Dim xDispBtnTbl
	Dim xTotalPage
	Dim xWidth_1
	Dim xWidth_2
	Dim xDataViewNm
	Dim xSetteiTani
	Dim xChkHyojiShitei
	Dim xChkToriatukai

	
	'■ﾍﾟｰｼﾞ、次へ/前へﾎﾞﾀﾝ表示制御
	'---初期化
	xBackBtn	= "hidden"
	xNextBtn	= "hidden"
	xDispBtnTbl = "display:none;"

	'--- 総ページ数
	xTotalPage = (Clng(apintMeisaiDataCnt) + Clng(apintHyojiKensu)-1) \ Clng(apintHyojiKensu)
	'--- 先頭ﾃﾞｰﾀIndex
	apintP_Start_DataIdx = apintHyojiKensu * apintPageIndex
	'--- 末尾ﾃﾞｰﾀIndex
	apintP_End_DataIdx	 = apintHyojiKensu * apintPageIndex + (apintHyojiKensu - 1)
	
	'--- 現在の選択位置が0よりも大きい場合は、「前へ」を表示
	If 0 < apintPageIndex Then
		xBackBtn = "visible"
	End If 
	
	'--- 現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
	If (apintPageIndex + 1) < xTotalPage then
		xNextBtn = "visible"
	End If
	
	If xBackBtn = "visible" or xNextBtn = "visible" Then
		xDispBtnTbl = "display:block;"
	End If
	
	
	xChkHyojiShitei = ""
	
	
	'--- 価格/端数設定
	Select Case apintDataViewFlg
	Case 1
		xDataViewNm = P_CON_SETTEIDATA_1
	Case 2
		xDataViewNm = P_CON_SETTEIDATA_2
	Case 3
		xDataViewNm = P_CON_SETTEIDATA_3
	Case Else
		xDataViewNm = ""
	End Select
	
	If apintDispMode = 0 Then
		'--- 検索情報設定		
		xDivWidth	= "810px"	
		xDivHeight	= "70px"'(35 + xHeight) & "px"
		xWidth_1	= "915px"
		xWidth_2	= "680px"

		'--- 設定単位
		select case apintSetteiTani			
		case 1
			xSetteiTani = P_CON_SETTEITANI_1
		case 2
			xSetteiTani = P_CON_SETTEITANI_2
		case 3
			xSetteiTani = P_CON_SETTEITANI_3
		case 4
			xSetteiTani = P_CON_SETTEITANI_4
		end select
		
		'--- 検索表示指定
		if apintChkDaibunrui = 1 and apintChkSyokuzai = 0 then
			xChkHyojiShitei = P_CON_HYOJISHITEI_1
		elseif apintChkDaibunrui = 0 and apintChkSyokuzai = 1 then
			xChkHyojiShitei = P_CON_HYOJISHITEI_2
		elseif apintChkDaibunrui = 1 and apintChkSyokuzai = 1 then
			xChkHyojiShitei = P_CON_HYOJISHITEI_3
		end if
		
		'--- 取引終了
		if apintChkToriatukai = 1 then
			xChkToriatukai = "含む"
		else
			xChkToriatukai = "含まない"
		end if

	Else
		'--- 検索情報設定
		xDivWidth	= "510px"	
		xDivHeight	= "40px"
		xWidth_1	= "535px"
		xWidth_2	= "295px"

		'--- 設定単位
		if apintSetteiTani = 1 then				
			xSetteiTani = P_CON_SETTEITANI_5
		else
			xSetteiTani = P_CON_SETTEITANI_1
		end if
	End If
	
	%>
	<!-- ■検索条件表示部 -->
	<div class="divKensakuFrame" style="width:<%= xDivWidth %>;height:<%=xDivHeight%>;">
		<table style="width:<%= xDivWidth %>;height:<%= xDivHeight %>;">
		<%If apintDispMode = 0 Then%>
		<colgroup>
			<col style="width: 10px">
			<col style="width: 82px">
			<col style="width: 300px">
			<col style="width: 82px">
			<col >
		</colgroup>
		<tr>
			<td></td>
			<td>価格設定単位</td>
			<td>　：　<%= xSetteiTani %></td>
			<td>価格設定</td>
			<td>　：　<%= xDataViewNm %></std>
		</tr>
		<tr>
			<td></td>
			<%If apintSetteiTaniFlg = 1 Then%>
			<td>FCｵｰﾅｰ</td>
			<td>　：　<%= apstrSelFCOwnerNm %></td>
			<%Else %>
			<td>店舗</td>
			<td>　：　<%= apstrSelTenpoNm %></td>
			<%End if %>
			<td>検索表示指定</td>
			<td>　：　<%= xChkHyojiShitei %></td>
		</tr>
		<tr>
			<td></td>
			<td>仕入先</td>
			<td>　：　<%= apstrSelShiireNm %></td>
			<td>取引終了</td>
			<td>　：　<%= xChkToriatukai %></td>
		</tr>
		<tr>
			<td></td>
			<td>大分類</td>
			<td>　：　<%= apstrSelDaiBunruiNm %></td>
		</tr>
		<%Else%>
		<colgroup>
			<col style="width: 10px">
			<col style="width: 82px">
			<%If apintSetteiTaniFlg = 1 Then%>
			<col style="width: 90px">
			<col style="width: 54px">
			<%End If%>
			<col >
		</colgroup>
		<tr>
			<td></td>
			<td>端数設定単位</td>
			<td>　：　<%= xSetteiTani %></td>
			<%If apintSetteiTaniFlg = 1 Then%>
			<td>FCｵｰﾅｰ</td>
			<td>　：　<%= apstrSelFCOwnerNm %></td>
			<%End If%>
		</tr>
		<tr>
			<td></td>
			<td>端数設定</td>
			<td>　：　<%= xDataViewNm %></td>
		</tr>
		<%End If%>
		</table>
	</div>
	<br>

	<%If apintDispMode = 0 Then%>
	<div>
		<div class="font_red">　※「適用後単価」は目安です。食材設定によっては、実際の単価と異なる場合があります。</div>
	</div>
	<br>
	<%End If%>

	<!-- ■明細ヘッダ部 -->	
	<table width="<%= xWidth_1 %>">
	<tr>
		<td class="cell_left" width="120px">
			<img src="<%= G_CON_IMG_BTN_SUB_PREV_DATA %>" class="img_button" id="btnPrevData" alt="前のデータ" onclick="asjBtnMovePage('0');" style="visibility:<%= xBackBtn %>">
		</td>
		<td width="<%= xWidth_2 %>">
			<table width="<%= xWidth_2 %>">
			<tr>
				<td class="cell_header cell_center" nowrap>
					件数：<%= apintMeisaiDataCnt %>件 (
					<select id="selPage" name="selPage" onchange="asjselPageChange(this.value);">
						<%For xIdx = 1 to xTotalPage%><option value="<%= xIdx %>" <%If xIdx = apintPageIndex + 1 Then%>selected<%End If%>><%= xIdx %></option>
						<%Next%>
					</select>
					/ <% = xTotalPage %>ページ）
				</td>
			</tr>
			</table>
		</td>
		<td class="cell_right" width="120px">
			<img src="<%= G_CON_IMG_BTN_SUB_NEXT_DATA %>" class="img_button" id="btnNextData" alt="次のデータ" onclick="asjBtnMovePage('1');" style="visibility:<%= xNextBtn %>">
		</td>
	</tr>
	</table>
	
<%
End Sub


Sub asMakeCommonHidden_MeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHidden_MeisaiHTML() 
'*  機能概要　: HTML文作成(価格設定/端数設定 明細画面共通隠し項目)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.11 新規作成 by 高木
'************************************************************************
	%>
	<input type="hidden" name="hidDispMode"            value="<%= apintDispMode %>">
	<input type="hidden" name="hidSetteiTaniFlg"       value="<%= apintSetteiTaniFlg %>">
	<input type="hidden" name="hidKakakuSetteiTaniFlg" value="<%= apintKakakuSetteiTaniFlg %>">
	<input type="hidden" name="hidErrorCd"             value="<%=apintErrorCd%>">
	<!-- ■検索条件項目 -->
	<input type="hidden" name="hidHyojiKensu"          value="<%= apintHyojiKensu %>">
	<input type="hidden" name="hidSetteiTani"          value="<%= apintSetteiTani %>">
	<!-- ■ページ遷移用hidden -->
	<input type="hidden" name="hidPageIndex"           value="<%= apintPageIndex %>">
	<%
	'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
End Sub
%>

<%
Function afCommaEditing(rValue)
'************************************************************************
'*  関数名　　: Function afCommaEditing() 
'*  機能概要　: カンマ編集処理
'*  引数　　　: rValue:編集対象値
'*  戻り値　　: カンマ編集後の値
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.24 新規作成 by 高木
'************************************************************************
Dim xValue
Dim xStrTmp
Dim xCurTmp
Dim xIntTmp

	xStrTmp = CStr(rValue)
	
	If xStrTmp = "" then
		afCommaEditing = xStrTmp
	Else
		xValue = Split(xStrTmp,".")
	
		If Ubound(xValue) = 1 Then
			xCurTmp = CCur(xStrTmp)
			xIntTmp = Fix(xCurTmp)
			'整数部
			afCommaEditing = cfChgKingaku(xIntTmp) & "." & xValue(1)
			
		Else
			afCommaEditing = cfChgKingaku(xValue(0))
		End If
	End If

End Function
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: xErrCd(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  備考　　　:
'*  更新履歴　: Rev 11.10.14 新規作成 by 高木
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
	'エラー分別
	Select Case xErrCd
		Case SQL_DATA_NONE
			'「検索データはありませんでした」
			xMsg = MSG_INF007
		Case SQL_DATA_DEL
			'「"ユーザによりデータが削除されています<br>検索をやり直してください"」
			xMsg = MSG_ERR002
		Case 11
			'「検索データが【P_CON_MEISAI_MAX_COUNT】件を超えました<br>　検索条件を絞って検索実行してください」
			xMsg = "検索データが " & P_CON_MEISAI_MAX_COUNT & "件 を超えました。<br>条件を絞って検索してください。"
		Case ELSE
			'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xMsg = MSG_ERR001
	End Select
	
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'HTML作成
%>
<form name="frmMeisaiErr">
	<table width="100%" height="200px">
	<tr align="center" valign="center">
		<td nowrap align="center">
			<span style="color: red; font-weight: bold;"><% = xMsg %></span>
		</td>
	</tr>
	</table>
</form>  
<%
End Sub
%>