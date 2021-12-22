<!-- touroku.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="touroku_js.asp"-->
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : touroku.asp
'*  機能概要    : 登録画面
'*  備考        :
'*  更新履歴    : Rev11.10.7 新規作成 by 高木
'*              : Rev 12.4.2  価格登録時の初期予約日修正対応 by 土井
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

'************************************************************************
' ■定数定義 
'************************************************************************
Const P_CON_IMG_BTN_SUB_UPDATE_MODE		= "images/SubDataUpDateMode.gif"		'--- データ修正ﾓｰﾄﾞボタン
Const P_CON_IMG_BTN_SUB_NEWKAKAKU_MODE	= "images/SubNewKakakuTourokuMode.gif"	'--- 新価格登録ﾓｰﾄﾞボタン

Const P_CON_SUBTITLE	  = "店舗価格登録"
Const P_CON_SUBTITLE_HASU = "端数登録"

Const P_CON_SETTEI_KBN_1  = "UP率(%)"
Const P_CON_SETTEI_KBN_2  = "UP額"
Const P_CON_SETTEI_KBN_3  = "金額"

Const P_CON_PHASE_DISPLAY	= 0	'--- 登録画面表示
CONST P_CON_PHASE_INSERT	= 1 '--- 登録処理
CONST P_CON_PHASE_UPDATE	= 2 '--- 更新処理
CONST P_CON_PHASE_DELETE	= 3 '--- 削除処理
CONST P_CON_PHASE_SELECT	= 4 '--- 検索処理

CONST P_CON_INS_UPD_DEL = 1 '登録・更新・削除

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apintPhase				'--- ﾌｪｰｽﾞ
Dim apintDispMode			'--- 画面ﾓｰﾄﾞ（0：価格設定、1：端数設定）
Dim apintSetteiFlg			'--- 設定単位（1:FC単位、2:店舗単位、3:企業単位）

Dim apstrSysDate

Dim apstrKigyoCd            '--- 企業CD
Dim apstrFCOwnerCd          '--- FCｵｰﾅｰ企業CD

Dim apintRowIndex			'--- 選択行のindex

'--- ﾏｽﾀﾃﾞｰﾀ取得用
Dim apstrMstData()		'--- 登録ﾏｽﾀﾃﾞｰﾀ
Dim apintMstDataCnt		'--- ﾏｽﾀﾃﾞｰﾀ件数


'--- 価格登録用
Dim apintKakakuSetteiTaniFlg'--- 設定単位（1:FC、2:店舗、3:FC＋仕入先、4:店舗＋仕入先、
							'---		   5:FC＋大分類、6:FC＋大分類、7:店舗＋食材、8:店舗＋食材、
							'---		   9:FC＋仕入先＋大分類、10:店舗＋仕入先＋大分類、
							'---		   11:FC＋仕入先＋食材、12:店舗＋仕入先＋食材、
							'---		   13:FC＋大分類＋食材、14:店舗＋大分類＋食材、
							'---		   15:FC＋仕入先＋大分類＋食材、16:店舗＋仕入先＋大分類＋食材）

Dim apstrTenpoCd			'--- 店舗CD
Dim apstrShiireCd			'--- 仕入先CD
Dim apstrDaibunruiCd		'--- 大分類CD
Dim apstrSyokuzaiCd			'--- 食材CD

Dim apintNew_SetteiKbn_Now	'--- （新・現）価格設定区分（1：UP率、2：UP額、3：固定金額）
Dim apstrNew_Kakaku_Now		'--- （新・現）価格設定
Dim apintNew_SetteiKbn_New	'--- （新・新）価格設定区分（1：UP率、2：UP額、3：固定金額）
Dim apstrNew_Kakaku_New		'--- （新・新）価格設定
Dim apstrNew_YoyakuDay		'--- （新）予約日（適用開始日）

Dim apintSetteiKbn_Now		'--- （現・現）価格設定区分（1：UP率、2：UP額、3：固定金額）
Dim apstrKakaku_Now			'--- （現・現）価格設定
Dim apintSetteiKbn_New		'--- （現・新）価格設定区分（1：UP率、2：UP額、3：固定金額）
Dim apstrKakaku_New			'--- （現・新）価格設定
Dim apstrStartDay			'--- 開始日
Dim apstrEndDay				'--- 終了日
Dim apstrYoyakuDay			'--- （現）予約日（適用開始日）
Dim apstrYear				'--- 予約日（年）
Dim apstrMonth				'--- 予約日（月）
Dim apstrDay				'--- 予約日（日）

Dim apstrSelSetteiFlg		'--- ﾘﾝｸ選択設定単位（1:FC、2:店舗、3:仕入先、4:大分類、5:食材）
Dim apstrSelCode			'--- ﾘﾝｸ選択ｺｰﾄﾞ
Dim apstrSelName			'--- ﾘﾝｸ選択名称
Dim apstrSelTopCnt			'--- ﾘﾝｸ選択単位階層
Dim apstrSelTopCode			'--- ﾘﾝｸ選択上位ｺｰﾄﾞ
Dim apstrSelTopName			'--- ﾘﾝｸ選択上位名称
Dim apstrSelTopTaniName()	'--- ﾘﾝｸ選択設定単位名称
Dim apintSelLevel			'--- ﾘﾝｸ選択ﾚｺｰﾄﾞの単位階層
Dim apstrSelTopDataName()	'--- ﾘﾝｸ選択設定データ名称


Dim apintUpdateMode			'--- 更新ﾓｰﾄﾞ（0：新価格登録、1：データ修正）
Dim apintDataFlg			'--- 登録ﾃﾞｰﾀの判断（0：ﾃﾞｰﾀなし、1：現情報のみ、2：現/新情報あり）
Dim apintDataModeFlg		'--- 更新ﾓｰﾄﾞと設定ﾃﾞｰﾀの判断（0：現情報の新規登録(新価格登録)
							'---						   1：新情報の新規登録(新価格登録)
							'---						   2：現情報の修正	　(データ修正)
							'---						   3：現/新情報の修正 (データ修正)

'--- 端数登録用
Dim apstrTargetNm			'--- FCｵｰﾅｰ企業名/店舗名/企業名
Dim apintHasuKeta			'--- 端数桁数
Dim apintHasuKbn			'--- 端数処理区分


'■個別JavaScript関数呼出
call asCreateJavascriptForTouroku()

Call cfChgStrToNum()
Call cfChgNumToStr()


	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain
	
	Select Case Cint(apintPhase)
	Case P_CON_PHASE_INSERT
	Case P_CON_PHASE_UPDATE
	Case P_CON_PHASE_DELETE
	Case P_CON_PHASE_DISPLAY
		'--- ﾃﾞｰﾀ取得
		If Not asGetMstData() then
			Response.End()
		End If
	
		if apintDispMode = 0 then
			call asMakehtml_Touroku
		else
			call asMakehtml_Touroku_Hasu
		end if
	End Select
	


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
Dim xArray
Dim xArray2

	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	
	apintPhase		= Request("hidPhase")
	if apintPhase = "" then apintPhase = P_CON_PHASE_DISPLAY end if
	
	apintDispMode	= Request("hidDispMode")
	apintSetteiFlg	= Request("hidSetteiTaniFlg")
	
	apstrSysDate    = cfSetDatetime()	'--- システム日付
	
	apstrKigyoCd		= Request("hidKigyoCd")
	apstrFCOwnerCd		= Request("hidFCOwnerCd")
	
	apintRowIndex		= Request("hidRowIndex")
	
	if apintDispMode = 0 then
	'--- 価格登録

		apstrTenpoCd		= Request("hidTenpoCd")
		apstrShiireCd		= Request("hidShiireCd")
		apstrDaibunruiCd	= Request("hidDaibunruiCd")
		apstrSyokuzaiCd		= Request("hidSyokuzaiCd")
		
		apintKakakuSetteiTaniFlg = Request("hidKakakuSetteiTaniFlg")
		
		apstrSelSetteiFlg	= Request("hidSelSetteiFlg")
		apstrSelCode		= Request("hidSelCode")
		apstrSelName		= objBASP.Base64(Trim(CStr(Request("hidName"))), 5)
		apstrSelTopCnt		= Request("hidTopCnt")
		apstrSelTopCode		= Split(Request("hidTopCode"), ",")
		apintSelLevel		= Request("hidSelLev")
		
		apintSetteiKbn_Now	= Request("hidSetteiKbn_Now")
		apintSetteiKbn_New	= Request("hidSetteiKbn_New")
		apstrKakaku_Now		= Request("hidKakaku_Now")
		apstrKakaku_New		= Request("hidKakaku_New")
		apstrYoyakuDay		= Request("hidYoyakuDay")

		if apintSetteiKbn_Now	= "" then apintSetteiKbn_Now = ""	end if
		if apintSetteiKbn_New	= "" then apintSetteiKbn_New = ""	end if
		if apstrKakaku_Now		= "" then apstrKakaku_Now = ""		end if
		if apstrKakaku_New		= "" then apstrKakaku_New = ""		end if
		
		'Rev 12.4.2　価格登録時はｼｽﾃﾑ日付をｾｯﾄするように修
		'if apstrYoyakuDay = "" or apstrYoyakuDay = "9999/99/99" then
		if apstrYoyakuDay = "" or apstrYoyakuDay = "9999/99/99" or apintUpdateMode = 0 then
			apstrYear		= Cint(DatePart("yyyy",apstrSysDate))
			apstrMonth		= Cint(DatePart("m",apstrSysDate))
			apstrDay		= Cint(DatePart("d",apstrSysDate))
		else
			apstrYear	= cint(left(apstrYoyakuDay,4))
			apstrMonth	= cint(mid(apstrYoyakuDay,6,2))
			apstrDay	= cint(right(apstrYoyakuDay,2))
		end if
				
		apintUpdateMode	 = Request("hidUpdateMode")
		apintDataFlg	 = Request("hidDataFlg")
		apintDataModeFlg = Request("hidDataModeFlg")
		'◆ﾌﾗｸﾞの設定をﾏｽﾀﾃﾞｰﾀ取得SQL処理後に移動

		'■ﾃﾞｰﾀ更新時用変数ｾｯﾄ
		select case cint(apintPhase)
		case P_CON_PHASE_UPDATE, P_CON_PHASE_DELETE			
			
			apintNew_SetteiKbn_Now	= Request("hidNew_SetteiKbn_Now")
			apstrNew_Kakaku_Now		= Request("hidNew_Kakaku_Now")
			if isNumeric(apintNew_SetteiKbn_Now) and isNumeric(apstrNew_Kakaku_Now) then
				'--- 画面入力値から作成ﾃﾞｰﾀ「UP率、UP額」の値を設定
				call afSetKakakuSetteiKbn(apintNew_SetteiKbn_Now,apstrNew_Kakaku_Now)
			end if
			
			apintNew_SetteiKbn_New	= Request("hidNew_SetteiKbn_New")
			apstrNew_Kakaku_New		= Request("hidNew_Kakaku_New")
			if isNumeric(apintNew_SetteiKbn_New) and isNumeric(apstrNew_Kakaku_New) then
				'--- 画面入力値から作成ﾃﾞｰﾀ「UP率、UP額」の値を設定
				call afSetKakakuSetteiKbn(apintNew_SetteiKbn_New,apstrNew_Kakaku_New)
			end if
						
			apstrNew_YoyakuDay		= Request("hidNew_YoyakuDay")
						
			apstrStartDay = "0000/00/00"
			apstrEndDay	  = "9999/99/99"
			if apstrYoyakuDay = "" then
				apstrYoyakuDay	= right("0000" & apstrYear, 4) & "/" & right("00" & apstrMonth, 2) & "/" & right("00" & apstrDay, 2)
			end if
			
		case P_CON_PHASE_DISPLAY
			'■引継ぎﾃﾞｰﾀから各情報を取得
			For xIdx = 0 to Ubound(apstrSelTopCode) +1
				select case xIdx
				case 0
					redim preserve apstrSelTopTaniName(xIdx)
					redim preserve apstrSelTopDataName(xIdx)
					if apintKakakuSetteiTaniFlg <= 2 then
						if (apintKakakuSetteiTaniFlg Mod  2) = 0 then
							apstrTenpoCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
							apstrSelTopTaniName(xIdx) = "店舗"
						else
							apstrFCOwnerCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
							apstrSelTopTaniName(xIdx) = "FC"
						end if
					else
						if (apintKakakuSetteiTaniFlg Mod  2) = 0 then
						
							apstrSelTopTaniName(xIdx) = "店舗"
														
							if xIdx = (apintSelLevel - 1) then
								apstrTenpoCd = apstrSelCode
								apstrSelTopDataName(xIdx) = apstrSelName
							else
								apstrTenpoCd = apstrSelTopCode(xIdx)
								apstrSelTopDataName(xIdx) = asGetTourokuItemName(2)
							end if
						else
							apstrSelTopTaniName(xIdx) = "FC"
							
							if xIdx = (apintSelLevel - 1) then
								apstrFCOwnerCd = apstrSelCode
								apstrSelTopDataName(xIdx) = apstrSelName
							else
								apstrFCOwnerCd = apstrSelTopCode(xIdx)
								apstrSelTopDataName(xIdx) = asGetTourokuItemName(1)	
							end if
						end if
					end if
				case 1
					redim preserve apstrSelTopTaniName(xIdx)
					redim preserve apstrSelTopDataName(xIdx)
					select case apintKakakuSetteiTaniFlg
					case 3,4,9,10,11,12,15,16

						apstrSelTopTaniName(xIdx)  = "仕入先"

						if xIdx = (apintSelLevel - 1) then
							apstrShiireCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
						else
							apstrShiireCd = apstrSelTopCode(xIdx)
							apstrSelTopDataName(xIdx) = asGetTourokuItemName(3)	
						end if

					case 5,6
					
						apstrSelTopTaniName(xIdx)  = "大分類"

						if xIdx = (apintSelLevel - 1) then
							apstrDaibunruiCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
						else
							apstrDaibunruiCd = apstrSelTopCode(xIdx)
							apstrSelTopDataName(xIdx) = asGetTourokuItemName(4)	
						end if

					case 7,8

						apstrSelTopTaniName(xIdx)  = "食材"

						if xIdx = (apintSelLevel - 1) then
							apstrSyokuzaiCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
						else
							apstrSyokuzaiCd = apstrSelTopCode(xIdx)
							apstrSelTopDataName(xIdx) = asGetTourokuItemName(5)	
						end if
						
					case 13,14
					
						if apstrSelSetteiFlg = 4 then
							apstrSelTopTaniName(xIdx)  = "大分類"

							apstrDaibunruiCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
						else
							'--- 登録対象が食材のため大分類CDを0とする（ Not(大分類CD<>0、食材CD<>'')のため）
							apstrDaibunruiCd = apstrSelTopCode(xIdx)
							apstrSelTopDataName(xIdx) = asGetTourokuItemName(4)	
							apstrDaibunruiCd = 0
							
						end if					

					end select
				case 2
					redim preserve apstrSelTopTaniName(xIdx)
					redim preserve apstrSelTopDataName(xIdx)
					select case apintKakakuSetteiTaniFlg
					case 9,10

						apstrSelTopTaniName(xIdx)  = "大分類"

						if xIdx = (apintSelLevel - 1) then
							apstrDaibunruiCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
						else
							apstrDaibunruiCd = apstrSelTopCode(xIdx)
							apstrSelTopDataName(xIdx) = asGetTourokuItemName(4)
						end if

					case 11,12,13,14
						apstrSelTopTaniName(xIdx)  = "食材"

						if xIdx = (apintSelLevel - 1) then
							apstrSyokuzaiCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
						else
							apstrSyokuzaiCd = apstrSelTopCode(xIdx)
							apstrSelTopDataName(xIdx) = asGetTourokuItemName(5)	
						end if
					case 15,16
						if apstrSelSetteiFlg = 4 then
							apstrSelTopTaniName(xIdx)  = "大分類"

							apstrDaibunruiCd = apstrSelCode
							apstrSelTopDataName(xIdx) = apstrSelName
						else
							'--- 登録対象が食材のため大分類CDを0とする（ Not(大分類CD<>0、食材CD<>'')のため）
							apstrDaibunruiCd = apstrSelTopCode(xIdx)
							apstrSelTopDataName(xIdx) = asGetTourokuItemName(4)	
							apstrDaibunruiCd = 0
						end if
					end select
				case 3
					redim preserve apstrSelTopTaniName(xIdx)
					redim preserve apstrSelTopDataName(xIdx)
					apstrSelTopTaniName(xIdx) = "食材"

					if xIdx = (apintSelLevel - 1) then
						apstrSyokuzaiCd = apstrSelCode
						apstrSelTopDataName(xIdx) = apstrSelName
					end if

				end select				
			next
			
		end select
		
		'■更新ﾓｰﾄﾞ切替時にヘッダ項目取得
		if Request("hidSelTopTaniName") <> "" and Request("hidSelTopDataName") <> "" then 
		
			xArray = split(objBASP.Base64(Trim(CStr(Request("hidSelTopTaniName"))), 5),",")
			xArray2 = split(objBASP.Base64(Trim(CStr(Request("hidSelTopDataName"))), 5),",") 
		
			for xIdx = 0 to ubound(xArray)
				redim preserve apstrSelTopTaniName(xIdx)
				redim preserve apstrSelTopDataName(xIdx)
				apstrSelTopTaniName(xIdx) = xArray(xIdx)
				apstrSelTopDataName(xIdx) = xArray2(xIdx)
			next
		
		end if


		'■ﾃﾞｰﾀがない場合、0ｾｯﾄ
		if apstrFCOwnerCd	= "" then apstrFCOwnerCd = 0	end if
		if apstrTenpoCd		= "" then apstrTenpoCd = 0		end if
		if apstrShiireCd	= "" then apstrShiireCd = 0		end if
		if apstrDaibunruiCd	= "" then apstrDaibunruiCd = 0	end if
		if apstrSyokuzaiCd	= "" then apstrSyokuzaiCd = ""	end if 

		
	else
	'--- 端数登録
		apstrFCOwnerCd	= Request("hidFCOwnerCd")
		apstrTargetNm	= objBASP.Base64(Trim(CStr(Request("hidName"))), 5)
		apintHasuKeta	= Request("hidHasuKeta")
		apintHasuKbn	= Request("hidHasuKbn")
		
		if apintHasuKeta	= "" then apintHasuKeta = 1 end if
		if apintHasuKbn		= "" then apintHasuKbn	= 1 end if

	end if

	Set objBASP = Nothing
	
End Sub
%>

<%
Function asGetTourokuItemName(vFlg)
'************************************************************************
'*  関数名　　: Function asGetTourokuItemName() 
'*  機能概要　: ヘッダー項目の名称取得
'*  引数　　　: vFlg:項目取得対象ﾌﾗｸﾞ
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.10.27 新規作成  by 高木
'************************************************************************
Dim xSql
Dim xItemName
Dim xIdx
Dim xLoopCnt
Dim xStr
Dim xDataCnt

	asGetTourokuItemName = ""
	
	Select Case vFlg	'--- 1:FCｵｰﾅｰ、2:店舗、3:仕入先、4:大分類、5:
	Case 1	'--- 
		xSql = ""
		xSql = xSql & " SELECT 企業略称 FROM M_企業"
		xSql = xSql & " WHERE 企業CD = " & apstrFCOwnerCd
	case 2
		xSql = ""
		xSql = xSql & " SELECT 表示名称 FROM MT_店舗選択表示"
		xSql = xSql & " WHERE 表示企業CD = " & apstrKigyoCd
		xSql = xSql &   " and 表示店舗CD = " & apstrTenpoCd
	case 3
		xSql = ""
		xSql = xSql & " SELECT 仕入先略称 FROM M_企業仕入先"
		xSql = xSql & " WHERE 企業CD = " & apstrKigyoCd
		xSql = xSql &   " and 仕入先CD = " & apstrShiireCd
	case 4
		xSql = ""
		xSql = xSql & " SELECT 大分類名称 FROM M_大分類"
		xSql = xSql & " WHERE 企業CD = " & apstrKigyoCd
		xSql = xSql &   " and 大分類CD = " & apstrDaibunruiCd
	case 5
		xSql = ""
		xSql = xSql & " SELECT 企業食材名称 FROM M_企業食材"
		xSql = xSql & " WHERE 企業CD = " & apstrKigyoCd
		xSql = xSql &   " and 企業食材CD = '" & apstrSyokuzaiCd & "'"
	end select

	'--- SQL実行
	Select Case cfGetSearchData(xSql,xItemName,true)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetTourokuItemName(touroku.asp)" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	Case SQL_DATA_NONE
	End Select
	
	asGetTourokuItemName = xItemName
	
End Function
%>

<%
Function afSetKakakuSetteiKbn(ByRef rSetteiKbn, ByRef rKakaku)
'************************************************************************
'*	関数名			: Function afSetKakakuSetteiKbn
'*	機能概要		: 画面入力値から作成ﾃﾞｰﾀ「UP率、UP額」の値を設定
'*	引数			: rSetteiKbn:設定区分(1:UP率、2:UP額、3:固定額)、rKakaku:価格設定
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev11.10.21 新規作成 by 高木
'************************************************************************
Dim xSetteiKbn
Dim xKakaku

	afSetKakakuSetteiKbn = false

	select case rSetteiKbn
	case 1
		xSetteiKbn	= rKakaku
		xKakaku		= 0
	case 2
		xSetteiKbn	= 1
		xKakaku		= rKakaku
	case 3
		xSetteiKbn	= 0
		xKakaku		= rKakaku
	end select

	rSetteiKbn	= xSetteiKbn	'--- UP率
	rKakaku		= xKakaku		'--- UP額

	afSetKakakuSetteiKbn = true

end Function
%>

<%
Function asGetMstData()
'************************************************************************
'*  関数名　　: function asGetMstData() 
'*  機能概要　: 登録対象のﾏｽﾀﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.10.24 新規作成  by 高木
'************************************************************************
Dim xResult
Dim xSql
Dim xIdx
Dim xCnt	

	asGetMstData = False
	
	'■登録用ﾏｽﾀﾃﾞｰﾀ取得SQL文作成
	if apintDispMode = 0 then
	'--- 価格設定
		xSql = ""
		xSql = xSql & " SELECT"
		xSql = xSql & "     WK_NOW_MST.UP率"
		xSql = xSql & "     ,WK_NOW_MST.UP額"
		xSql = xSql & "     ,WK_NEW_MST.開始日"
		xSql = xSql & "     ,WK_NEW_MST.UP率"
		xSql = xSql & "     ,WK_NEW_MST.UP額"
		xSql = xSql & " FROM"
		xSql = xSql & "     ("
		xSql = xSql & "         SELECT"
		xSql = xSql & "             *"
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_店舗仕入単価設定"
		xSql = xSql & "         WHERE"
		xSql = xSql & "					企業CD = " & apstrKigyoCd
		xSql = xSql & "				AND 仕入先CD = " & apstrShiireCd
		xSql = xSql & "				AND FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
		xSql = xSql & "				AND 店舗CD = " & apstrTenpoCd
		xSql = xSql & "				AND 大分類CD = " & apstrDaibunruiCd
		xSql = xSql & "				AND 企業食材CD = '" & apstrSyokuzaiCd & "'"	
		xSql = xSql & "             AND 開始日 = '0000/00/00'"
		xSql = xSql & "     )"
		xSql = xSql & "     WK_NOW_MST"
		xSql = xSql & "     LEFT JOIN"
		xSql = xSql & "     ("
		xSql = xSql & "         SELECT"
		xSql = xSql & "             *"
		xSql = xSql & "         FROM"
		xSql = xSql & "             M_店舗仕入単価設定"
		xSql = xSql & "         WHERE"
		xSql = xSql & "					企業CD = " & apstrKigyoCd
		xSql = xSql & "				AND 仕入先CD = " & apstrShiireCd
		xSql = xSql & "				AND FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
		xSql = xSql & "				AND 店舗CD = " & apstrTenpoCd
		xSql = xSql & "				AND 大分類CD = " & apstrDaibunruiCd
		xSql = xSql & "				AND 企業食材CD = '" & apstrSyokuzaiCd & "'"	
		xSql = xSql & "             AND 開始日 <> '0000/00/00'"
		xSql = xSql & "     )"
		xSql = xSql & "     WK_NEW_MST"
		xSql = xSql & "     ON"
		xSql = xSql & "         WK_NOW_MST.企業CD = WK_NEW_MST.企業CD"
		xSql = xSql & "     AND WK_NOW_MST.仕入先CD = WK_NEW_MST.仕入先CD"
		xSql = xSql & "     AND WK_NOW_MST.FCｵｰﾅｰ企業CD = WK_NEW_MST.FCｵｰﾅｰ企業CD"
		xSql = xSql & "     AND WK_NOW_MST.店舗CD = WK_NEW_MST.店舗CD"
		xSql = xSql & "     AND WK_NOW_MST.大分類CD = WK_NEW_MST.大分類CD"
		xSql = xSql & "     AND WK_NOW_MST.企業食材CD = WK_NEW_MST.企業食材CD"

	else
	'--- 端数設定
		xSql = ""
		xSql = xSql & " SELECT"
		xSql = xSql & "     端数桁数"
		xSql = xSql & "     ,端数処理区分"
		xSql = xSql & " FROM"
		xSql = xSql & "     M_店舗仕入単価端数設定"
		xSql = xSql & " WHERE"
		xSql = xSql & "			企業CD = " & apstrKigyoCd
		xSql = xSql & "		AND FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
	end if

	'検索データの取得
	xResult = cfMkArraySearchData(xSql,apintMstDataCnt,apstrMstData,true)
	Select Case xResult	
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call asErrorHTML(SQL_DATA_DEL)
		Exit Function	
	Case SQL_DATA_NONE
	'該当データ無し
	
		'■初期値ｾｯﾄ
		if apintDispMode = 1 then
		'--- 端数設定	
			apintDataFlg  = 0
		end if
		
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "asGetData(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function	
	Case SQL_SUCCESS
	'--- 取得ﾃﾞｰﾀを変数にｾｯﾄ
	
		if apintDispMode = 0 then
		'--- 価格設定
			apintSetteiKbn_Now	= apstrMstData(0,0)		'--- （現）価格設定区分
			apstrKakaku_Now		= apstrMstData(1,0)		'--- （現）価格設定
			apintSetteiKbn_New	= apstrMstData(3,0)		'--- （新）価格設定区分
			apstrKakaku_New		= apstrMstData(4,0)		'--- （新）価格設定
			apstrYoyakuDay		= apstrMstData(2,0)		'--- （新）予約日
			
			if isnull(apintSetteiKbn_Now) then apintSetteiKbn_Now = "" end if
			if isnull(apstrKakaku_Now)	  then apstrKakaku_Now = ""	   end if
			if isnull(apintSetteiKbn_New) then apintSetteiKbn_New = "" end if
			if isnull(apstrKakaku_New)	  then apstrKakaku_New = ""	   end if
			if isnull(apstrYoyakuDay)	  then apstrYoyakuDay = ""	   end if

		'Rev 12.4.2　価格登録時はｼｽﾃﾑ日付をｾｯﾄするように修
			'if apstrYoyakuDay = "" or apstrYoyakuDay = "9999/99/99" then
			if apstrYoyakuDay = "" or apstrYoyakuDay = "9999/99/99" or apintUpdateMode = 0 then
				apstrYear		= Cint(DatePart("yyyy",apstrSysDate))
				apstrMonth		= Cint(DatePart("m",apstrSysDate))
				apstrDay		= Cint(DatePart("d",apstrSysDate))
			else
				apstrYear	= cint(left(apstrYoyakuDay,4))
				apstrMonth	= cint(mid(apstrYoyakuDay,6,2))
				apstrDay	= cint(right(apstrYoyakuDay,2))
			end if
		else
		'--- 端数設定
			apintHasuKeta = apstrMstData(0,0)		'--- 端数桁数
			apintHasuKbn  = apstrMstData(1,0)		'--- 端数処理区分

			apintDataFlg  = 1
		end if
	
	End Select

	if apintDispMode = 0 then
		if apintUpdateMode = "" then apintUpdateMode = 0 end if

		if apintDataFlg = "" then
			if apintSetteiKbn_Now = "" and apintSetteiKbn_New = "" then
				apintDataFlg	= 0
			elseif apintSetteiKbn_Now <> "" and apintSetteiKbn_New = "" then
				apintDataFlg	= 1
			elseif apintSetteiKbn_Now <> "" and apintSetteiKbn_New <> "" then
				apintDataFlg	= 2
			end if
		end if

		if apintDataModeFlg = "" then	
			'--- 更新ﾓｰﾄﾞと設定ﾃﾞｰﾀの判断
			if apintUpdateMode = 0 and apintDataFlg = 0 then
				apintDataModeFlg	= 0
			elseif (apintUpdateMode = 0 and apintDataFlg = 1) or (apintUpdateMode = 0 and apintDataFlg = 2) then
				apintDataModeFlg	= 1
			elseif apintUpdateMode = 1 and apintDataFlg = 1 then
				apintDataModeFlg	= 2
			elseif apintUpdateMode = 1 and apintDataFlg = 2 then
				apintDataModeFlg	= 3
			end if
		end if
	end if

'''--- デバッグ用
''Call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))

	asGetMstData = True

End Function
%>

<%
Sub asMakehtml_Touroku()
'************************************************************************
'*  関数名      : asMakehtml_Touroku_Hasu 
'*  機能概要    : Html作成（価格登録）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev11.10.12 新規作成 by 高木
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xIdx
Dim xName
Dim xModeName
Dim xCol_1
Dim xCol_2
Dim xTop
Dim xLeft
Dim xShowFlg

	if apintUpdateMode = 0 then
		xModeName = "新価格登録"
	else
		xModeName = "データ修正"
	end if
	
	select case apstrSelSetteiFlg
	case 1
		xName = "FCｵｰﾅｰ名"
	case 2
		xName = "店舗名"
	case 3
		xName = "仕入先"
	case 4
		xName = "大分類"
	case 5
		xName = "食材"
	end select
	
	Select Case apintDataModeFlg
	Case 0,2
		xCol_1 = "300px"
		xCol_2 = "0px"
	Case 1,3
		xCol_1 = "170px"
		xCol_2 = "260px"
	End Select
	
%>

</script>

  <form name="frmTouroku" onSubmit="return false;">
    <div class="common_search_div_title" style="height: 80px">
    	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
    	<div style="float:left;"><%= P_CON_SUBTITLE%></div>
    	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
    	<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgSubUpdate" alt="更新" class="img_right img_button">
    	<img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" id="imgSubDelete" alt="削除" class="img_right img_button">
    </div>    
<!-- メッセージ表示エリア -->
    <div style="width:600px; text-align: left">
        <table width="410px" style="margin: 0 auto">
        <tr>
            <td>更新ﾓｰﾄﾞ　：　<span id="idModeName" class="font_black" ><%= xModeName %></span></td>
            <td>
            <%  select case apintDataModeFlg
                case 0
                case 1 %>
                <img src="<% = P_CON_IMG_BTN_SUB_UPDATE_MODE %>" id="imgUpdateMode" alt="「データ修正」ﾓｰﾄﾞに切り替えます" class="img_right img_button">
            <%  case 2,3 %>
                <img src="<% = P_CON_IMG_BTN_SUB_NEWKAKAKU_MODE %>" id="imgUpdateMode" alt="「新価格登録」ﾓｰﾄﾞに切り替えます" class="img_right img_button">
            <%  end select %>
            </td>
        </tr>
        </table>
        <table class="tbl_radius tbl_shadow" style="margin: 0 auto">
        <colgroup>
		    <col width="80px">
		    <col width="<%= xCol_1 %>">
		    <col width="<%= xCol_2 %>">
		</colgroup>
		
<%	For xIdx = 0 to ubound(apstrSelTopTaniName)
		xShowFlg = 0
		
		'--- 大分類＋食材の場合大分類情報は表示しない
		Select Case apintKakakuSetteiTaniFlg
		Case 13,14
			If xIdx = 1 And apstrSelSetteiFlg = 5 Then xShowFlg = 1 End If
		Case 15,16
			If xIdx = 2 And apstrSelSetteiFlg = 5 Then xShowFlg = 1 End If
		End Select
		
		If xShowFlg = 0 Then
%>		<tr>
        	<td id="idTaniName<%= xIdx %>" class="sub_cell_header"><%= apstrSelTopTaniName(xIdx) %></td>
        	<td id="idDataName<%= xIdx %>" class="sub_cell_field"  colspan="2"><%= apstrSelTopDataName(xIdx) %></td>
        </tr>
<%		End If
	Next
		
	call asMakehtml_Kakaku
%>

        </table>
    </div>
<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<br>
	<table width="410px" style="margin: 0 auto">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="afOnclickReset();"><!--asjLoadCookie(1);-->
		</td></tr>
	</table>
	<br>
	
<%	'■Ajax待ち画像
	'--- 表示位置調整
	Select Case apintDataModeFlg
	Case 1
		xTop  = "250px"
		xLeft = "275px"
	Case else
		xTop  = "150px"
		xLeft = "275px"
	End Select
%>
	<div id="idAjaxWaitGif" style="position:absolute; top:<%= xTop %>; left:<%= xLeft %>; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>	

<%	'■共通隠し項目作成
	Call asMakeCommonHidden_TourokuHTML()
	 
	'--- 個別項目
%>	<input type="hidden" name="hidUpdateMode"			value="<% = apintUpdateMode %>">
	<input type="hidden" name="hidDataModeFlg"			value="<% = apintDataModeFlg %>">
	<input type="hidden" name="hidKakakuSetteiTaniFlg"	value="<% = apintKakakuSetteiTaniFlg %>">
	
		
	<input type="hidden" name="hidTenpoCd"			value="<% = apstrTenpoCd %>">
	<input type="hidden" name="hidShiireCd"			value="<% = apstrShiireCd %>">
	<input type="hidden" name="hidDaibunruiCd"		value="<% = apstrDaibunruiCd %>">
	<input type="hidden" name="hidSyokuzaiCd"		value="<% = apstrSyokuzaiCd %>">
	<input type="hidden" name="hidSetteiKbn_Now"	value="<% = apintSetteiKbn_Now %>">
	<input type="hidden" name="hidSetteiKbn_New"	value="<% = apintSetteiKbn_New %>">
	<input type="hidden" name="hidKakaku_Now"		value="<% = apstrKakaku_Now %>">
	<input type="hidden" name="hidKakaku_New"		value="<% = apstrKakaku_New %>">
	<input type="hidden" name="hidYoyakuDay"		value="<% = apstrYoyakuDay %>">
	
	
	<input type="hidden" name="hidSelSetteiFlg"		value="<% = apstrSelSetteiFlg %>">
	<input type="hidden" name="hidSelCode"			value="<% = apstrSelCode %>">
	<input type="hidden" name="hidName"				value="<% = apstrSelName %>">
	<input type="hidden" name="hidTopCnt"			value="<% = apstrSelTopCnt %>">
	<input type="hidden" name="hidSelTopTaniName"	value="<% = join(apstrSelTopTaniName,",") %>">
	<input type="hidden" name="hidSelTopDataName"	value="<% = join(apstrSelTopDataName,",") %>">

	<input type="hidden" name="hidTopCode"			value="<% = join(apstrSelTopCode,",") %>">
	<input type="hidden" name="hidSelLev"			value="<% = apintSelLevel %>">

</form>

<!-- 初期表示時の制御 -->
<script language="javascript">
<!--
	//--- 曜日取得
	if (frmTouroku.hidDataModeFlg.value == 1 || frmTouroku.hidDataModeFlg.value == 3){
		cfGetToYoubi();
	}
	//--- ﾎﾞﾀﾝ制御
	if (frmTouroku.hidDataModeFlg.value == 0){
		$("#imgUpdateMode").toggle(false);	//--- 更新ﾓｰﾄﾞﾎﾞﾀﾝ
		$("#imgSubDelete").toggle(false);	//--- 削除ﾎﾞﾀﾝ
	}
-->
</script>

<%
End Sub
%>

<%
Sub asMakehtml_Kakaku()
'************************************************************************
'*	関数名	  : asMakehtml_Kakaku 
'*	機能概要  : Html作成（価格登録設定部）
'*	引数	  : 無し
'*	備考	  :
'*  更新履歴　: Rev11.10.12 新規作成 by 高木
'************************************************************************
'/** 定数宣言 **/
Const CON_PARCENT = "%"

Dim xParcent_Now
Dim xParcent_New

Dim xIdx
Dim xSetteiKbn_Now
Dim xSetteiKbn_New
Dim xKakaku_Now
Dim xKakaku_New

Dim xWk_Kbn
Dim xWk_Kakaku
	
	xParcent_Now = ""
	xParcent_New = ""
	
	if apintDataModeFlg = 1 then
	'■ｾﾚｸﾄ、ﾃｷｽﾄ表示のための制御（ﾃﾞﾌｫﾙﾄ値）
		
		'--- 現設定区分
		if apintSetteiKbn_Now <> "" and apstrKakaku_Now <> "" then
			if apintSetteiKbn_Now <> 0 and apstrKakaku_Now = 0 then		 '--- UP率
				xSetteiKbn_Now = P_CON_SETTEI_KBN_1
				xKakaku_Now = (apintSetteiKbn_Now -1) * 100		'--- 区分:UP率の画面表示仕様
				xParcent_Now = CON_PARCENT
			elseif apintSetteiKbn_Now = 1 and apstrKakaku_Now <> 0 then	 '--- UP額
				xSetteiKbn_Now = P_CON_SETTEI_KBN_2
				xKakaku_Now = apstrKakaku_Now
			elseif (apintSetteiKbn_Now = 0) _
				or (apintSetteiKbn_Now = 0 and apstrKakaku_Now = 0) then '--- 固定額
				xSetteiKbn_Now = P_CON_SETTEI_KBN_3
				xKakaku_Now = apstrKakaku_Now
			end if
		else
			apintSetteiKbn_Now = 1
			xSetteiKbn_Now = ""
			xKakaku_Now = ""
		end if
	
		'--- 新設定区分
		if apintSetteiKbn_New <> "" and apstrKakaku_New <> "" then
			if apintSetteiKbn_New <> 0 and apstrKakaku_New = 0 then		 '--- UP率
				xSetteiKbn_New = P_CON_SETTEI_KBN_1
				xKakaku_New = (apintSetteiKbn_New -1) * 100		'--- 区分:UP率の画面表示仕様
				xParcent_New = CON_PARCENT
			elseif apintSetteiKbn_New = 1 and apstrKakaku_New <> 0 then	 '--- UP額
				xSetteiKbn_New = P_CON_SETTEI_KBN_2
				xKakaku_New = apstrKakaku_New
			elseif (apintSetteiKbn_New = 0) _
				or (apintSetteiKbn_New = 0 and apstrKakaku_New = 0) then '--- 固定額
				xSetteiKbn_New = P_CON_SETTEI_KBN_3
				xKakaku_New = apstrKakaku_New
			end if
		else
			apintSetteiKbn_New = 1
			xSetteiKbn_New = ""
			xKakaku_New = ""
		end if
	else
	'■設定値
		
		'--- 現設定区分
		if apintSetteiKbn_Now <> "" and apstrKakaku_Now <> "" then
			if apintSetteiKbn_Now <> 0 and apstrKakaku_Now = 0 then		 '--- UP率
				xSetteiKbn_Now = 1
				xKakaku_Now = (apintSetteiKbn_Now -1) * 100		'--- 区分:UP率の画面表示仕様
				xParcent_Now = CON_PARCENT
			elseif apintSetteiKbn_Now = 1 and apstrKakaku_Now <> 0 then	 '--- UP額
				xSetteiKbn_Now = 2
				xKakaku_Now = apstrKakaku_Now
			elseif (apintSetteiKbn_Now = 0) _
				or (apintSetteiKbn_Now = 0 and apstrKakaku_Now = 0) then '--- 固定額
				xSetteiKbn_Now = 3
				xKakaku_Now = apstrKakaku_Now
			end if
		else
			apintSetteiKbn_Now = 1
			xSetteiKbn_Now = 1
			xKakaku_Now = ""
		end if
	
		'--- 新設定区分
		if apintSetteiKbn_New <> "" and apstrKakaku_New <> "" then
			if apintSetteiKbn_New <> 0 and apstrKakaku_New = 0 then		 '--- UP率
				xSetteiKbn_New = 1
				xKakaku_New = (apintSetteiKbn_New -1) * 100		'--- 区分:UP率の画面表示仕様
				xParcent_New = CON_PARCENT
			elseif apintSetteiKbn_New = 1 and apstrKakaku_New <> 0 then	 '--- UP額
				xSetteiKbn_New = 2
				xKakaku_New = apstrKakaku_New
			elseif (apintSetteiKbn_New = 0) _
				or (apintSetteiKbn_New = 0 and apstrKakaku_New = 0) then '--- 固定額
				xSetteiKbn_New = 3
				xKakaku_New = apstrKakaku_New
			end if
		else
			apintSetteiKbn_New = 1
			xSetteiKbn_New = 1
			xKakaku_New = ""
		end if
	end if
	
	'■設定なしのﾃﾞｰﾀの場合、初期値をｾｯﾄ
	if apintSetteiKbn_New = "" then apintSetteiKbn_New = 1 end if
	
	'■更新ﾓｰﾄﾞと設定ﾃﾞｰﾀの判断による表示制御
	select case apintDataModeFlg
	case 0, 2
	
%>
	<tr>
		<td class="sub_cell_header"></td>
		<td class="sub_cell_header cell_center" colspan="2">現設定</td>
	</tr>
	<tr>
		<td class="sub_cell_header">設定区分</td>
		<td class="sub_cell_field"  colspan="2">
			<select name="selSetteiKbn_Now" id="selSetteiKbn_Now" class="selNum6" onchange="afOnChangeSetteiKbn_Now(false);">
				<option value="1" <% If xSetteiKbn_Now = 1 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_1 %></option>
				<option value="2" <% If xSetteiKbn_Now = 2 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_2 %></option>
				<option value="3" <% If xSetteiKbn_Now = 3 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_3 %></option>
			</select>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header">価格設定</td>
		<td class="sub_cell_field"  colspan="2">
			<input type="text" name="txtKakaku_Now" id="txtKakaku_Now" class="txtNum12" maxlength="10" onchange="ajCheckTxtKakaku(this);" value="<%= afCommaEditing(xKakaku_Now) %>">
			<%Select Case xSetteiKbn_Now%>
			<%Case 1%>
			<span id="spanKakakuExsample_Now">％UP　（例）10％UP</span>
			<%Case 2%>
			<span id="spanKakakuExsample_Now">円UP　（例）50円UP</span>
			<%Case 3%>
			<span id="spanKakakuExsample_Now">円　（例）9999.99円</span>
			<%End Select%>
		</td>
	</tr>
<%	case 1

%>	  <tr>
		<td class="sub_cell_header" rowspan="2"></td>
		<td class="sub_cell_header cell_center" colspan="2">現設定</td></tr>
	  <tr>
        <td class="sub_cell_header cell_center">旧</td>
        <td class="sub_cell_header cell_center">新</td></tr>        
	  <tr>
        <td class="sub_cell_header">予約日</td>
        <td class="sub_cell_field cell_center"></td>
        <td class="sub_cell_field cell_center"><%= apstrYoyakuDay %></td></tr>
	  <tr>
        <td class="sub_cell_header">設定区分</td>
        <td class="sub_cell_field cell_center"><%= xSetteiKbn_Now %></td>
        <td class="sub_cell_field cell_center"><%= xSetteiKbn_New %></td></tr>
	  <tr>
        <td class="sub_cell_header">価格設定</td>
        <td class="sub_cell_field cell_center"><%= afCommaEditing(xKakaku_Now) %><%= xParcent_Now %></td>
        <td class="sub_cell_field cell_center"><%= afCommaEditing(xKakaku_New) %><%= xParcent_New %></td></tr>
	  <tr>
		<td class="sub_cell_header" rowspan="2"></td>
		<td class="sub_cell_header cell_center" colspan="2">新設定</td></tr>
	  <tr>
        <td class="sub_cell_header cell_center">旧</td>
        <td class="sub_cell_header cell_center">新</td></tr>        
	  <tr>
        <td class="sub_cell_header">予約日</td>
        <td class="sub_cell_field cell_center"></td>
        <td class="sub_cell_field">

<%		call asMakehtml_DateToArea
%>
        </td></tr>
<%	if apintDataFlg = 2 then 
		xWk_Kbn	   = xSetteiKbn_New
		xWk_Kakaku = xKakaku_New
	else
		xWk_Kbn	   = xSetteiKbn_Now
		xWk_Kakaku = xKakaku_Now
	end if		
%>
	<tr>
		<td class="sub_cell_header">設定区分</td>
		<td class="sub_cell_field cell_center"><%= xWk_Kbn %> </td>
		<td class="sub_cell_field">
			<select name="selSetteiKbn_New" id="selSetteiKbn_New" class="selNum6" onchange="afOnChangeSetteiKbn_New(false);">
				<option value="1" selected><%= P_CON_SETTEI_KBN_1 %></option>
				<option value="2"><%= P_CON_SETTEI_KBN_2 %></option>
				<option value="3"><%= P_CON_SETTEI_KBN_3 %></option>
			</select>
		</td>
	</tr>
	<tr>
        <td class="sub_cell_header">価格設定</td>
        <td class="sub_cell_field cell_center"><%= afCommaEditing(xWk_Kakaku) %><%= xParcent_Now %></td>
        <td class="sub_cell_field">
			<input type="text" name="txtKakaku_New" id="txtKakaku_New" class="txtNum12" maxlength="10" onchange="ajCheckTxtKakaku(this);" value="">
			<span id="spanKakakuExsample_New">％UP　（例）10％UP</span>
		</td>
	</tr>
<%	case 3

%>	  <tr>
		<td class="sub_cell_header" rowspan="2"></td>
		<td class="sub_cell_header cell_center" colspan="2">現設定</td></tr>
	  <tr>
        <td class="sub_cell_header cell_center">旧</td>
        <td class="sub_cell_header cell_center">新</td></tr>        
	  <tr>
        <td class="sub_cell_header">予約日</td>
        <td class="sub_cell_field"></td>
        <td class="sub_cell_field">
		
<%		call asMakehtml_DateToArea
%>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header">設定区分</td>
		<td class="sub_cell_field">
			<select name="selSetteiKbn_Now" id="selSetteiKbn_Now" class="selNum6" onchange="afOnChangeSetteiKbn_Now(true);">
				<option value="1" <% If xSetteiKbn_Now = 1 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_1 %></option>
				<option value="2" <% If xSetteiKbn_Now = 2 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_2 %></option>
				<option value="3" <% If xSetteiKbn_Now = 3 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_3 %></option>
			</select>
		</td>
		<td class="sub_cell_field">
			<select name="selSetteiKbn_New" id="selSetteiKbn_New" class="selNum6" onchange="afOnChangeSetteiKbn_New(true);">
			<option value="1" <% If xSetteiKbn_New = 1 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_1 %></option>
			<option value="2" <% If xSetteiKbn_New = 2 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_2 %></option>
			<option value="3" <% If xSetteiKbn_New = 3 Then %> selected <% End If %>><%= P_CON_SETTEI_KBN_3 %></option>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header">価格設定</td>
		<td class="sub_cell_field">
			<input type="text" name="txtKakaku_Now" id="txtKakaku_Now" class="txtNum12" maxlength="10" onchange="ajCheckTxtKakaku(this);" value="<%= afCommaEditing(xKakaku_Now) %>">
			<%Select Case xSetteiKbn_Now%>
			<%Case 1%>
			<span id="spanKakakuExsample_Now">％UP<br>（例）10％UP</span>
			<%Case 2%>
			<span id="spanKakakuExsample_Now">円UP<br>（例）50円UP</span>
			<%Case 3%>
			<span id="spanKakakuExsample_Now">円<br>（例）9999.99円</span>
			<%End Select%>
			<!--
			<br>（例）99999.999
			-->
		</td>
		<td class="sub_cell_field">
			<input type="text" name="txtKakaku_New" id="txtKakaku_New" class="txtNum12" maxlength="10" onchange="ajCheckTxtKakaku(this);" value="<%= afCommaEditing(xKakaku_New) %>">
			<%Select Case xSetteiKbn_New%>
			<%Case 1%>
			<span id="spanKakakuExsample_New">％UP<br>（例）10％UP</span>
			<%Case 2%>
			<span id="spanKakakuExsample_New">円UP<br>（例）50円UP</span>
			<%Case 3%>
			<span id="spanKakakuExsample_New">円<br>（例）9999.99円</span>
			<%End Select%>
		</td>
	</tr>
<%	end select


End Sub
%>

<%
Sub asMakehtml_DateToArea()
'************************************************************************
'*	関数名	  : asMakehtml_DateToArea 
'*	機能概要  : Html部品作成（日付部）
'*	引数	  : 無し
'*	備考	  :
'*  更新履歴　: Rev11.10.20 新規作成 by 高木
'************************************************************************
Dim xIdx

%>
		<input type="text" name="txtToYear" id="idToYear" class="txtNum4" maxlength="4" value="<%= apstrYear%>"
			onchange="cfGetToYoubi();">		
			年
			
		<select name="selToMonth" id="idToMonth" size="1" class="selNum2" onchange="cfGetToYoubi();" style="margin-right:2px">
<%	for xIdx = 1 to 12
		if xIdx = apstrMonth then
%>			<option value="<% = right("00" & xIdx,2) %>" selected><%= xIdx%></option>
<%		else
%>			<option value="<% = right("00" & xIdx,2) %>"><%= xIdx%></option>
<%		end if
	next
%>		</select>月

		<select name="selToDay" id="idToDay" size="1" class="selNum2" onchange="cfGetToYoubi();" style="margin-right:2px">
<%	for xIdx = 1 to 31
		if xIdx = apstrDay then
%>			<option value="<% = right("00" & xIdx,2) %>" selected><%= xIdx%></option>
<%		else
%>			<option value="<% = right("00" & xIdx,2) %>"><%= xIdx%></option>
<%		end if
	next
%>		</select>日 <font id="idToYoubi"></font>

<%		'--- ｶﾚﾝﾀﾞｰ画像
%>		<img id="idCalender1" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" style="margin-left:2px"
		 onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '年月日', '', cfGetToYoubi, '<%= apstrYear - 1 %>', '<%= apstrYear + 2 %>', $(this).position().top+$(window).scrollTop()-200, 100);csSetPopupSizeSecond();">
		<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
	
<%
end sub
%>

<%
Sub asMakehtml_Touroku_Hasu()
'************************************************************************
'*  関数名      : asMakehtml_Touroku_Hasu 
'*  機能概要    : Html作成（端数登録）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev11.10.7 新規作成 by 高木
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

Dim xName

	
	select case apintSetteiFlg
	case 1
		xName = "FCｵｰﾅｰ名"
	case 3
		xName = "企業名"
	end select
	
%>

</script>

  <form name="frmTouroku">
  
    <div class="common_search_div_title" style="height:80px;">
    	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
    	<div style="float:left;"><%= P_CON_SUBTITLE_HASU%></div>
    	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
    	<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgSubUpdate" alt="更新" class="img_right img_button">
    	<img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" id="imgSubDelete" alt="削除" class="img_right img_button">
    </div>
    <div style="width:600px; text-align: left">
        <table class="tbl_radius tbl_shadow" style="margin: 0 auto">
        <colgroup>
		    <col width="120px">
		    <col >
		</colgroup>
        <tr>
        	<td class="sub_cell_header"><%= xName %></td>
        	<td id="idTargetNm" class="sub_cell_field" value="<%= apstrTargetNm %>"><%= apstrTargetNm %></td></tr>
        <tr>
        	<td class="sub_cell_header">端数桁数</td>
        	<td class="sub_cell_field" >
				<input type="radio" value="1" name="rdoHasuKeta" id="rdoHasuKeta_1"
			<% If apintHasuKeta = "1" Then %> checked <% End If %>>
				<label for="rdoHasuKeta_1">１円</label>
				<input type="radio" value="2" name="rdoHasuKeta" id="rdoHasuKeta_2"
			<% If apintHasuKeta = "2" Then %> checked <% End If %>>
				<label for="rdoHasuKeta_2">小数点第１位</label>
				<input type="radio" value="3" name="rdoHasuKeta" id="rdoHasuKeta_3"
			<% If apintHasuKeta = "3" Then %> checked <% End If %>>
				<label for="rdoHasuKeta_3">小数点第２位</label></td></tr>
        <tr>
        	<td class="sub_cell_header">端数処理区分</td>
        	<td class="sub_cell_field" >
				<input type="radio" value="1" name="rdoHasuKbn" id="rdoHasuKbn_1" <% If apintHasuKbn = "1" Then %> checked <% End If %>>
				<label for="rdoHasuKbn_1">切捨て</label>
				<input type="radio" value="2" name="rdoHasuKbn" id="rdoHasuKbn_2" <% If apintHasuKbn = "2" Then %> checked <% End If %>>
				<label for="rdoHasuKbn_2">四捨五入</label>
				<input type="radio" value="3" name="rdoHasuKbn" id="rdoHasuKbn_3" <% If apintHasuKbn = "3" Then %> checked <% End If %>>
				<label for="rdoHasuKbn_3">切上げ</label>
			</td>
		</tr>
        </table>
    </div>
<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<br>
	<table width="510px">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="frmTouroku.reset();"><!--asjLoadCookie(1);"-->
		</td></tr>
	</table>
	<br>

	<%'Ajax待ち画像%>
	<div id="idAjaxWaitGif" style="position:absolute; top:100px; left:175px; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>	

<%	'■共通隠し項目作成
	Call asMakeCommonHidden_TourokuHTML() 
	'--- 個別項目
%>	

</form>

<!-- 初期表示時の制御 -->
<script language="javascript">
<!--
	//--- ﾎﾞﾀﾝ制御
	if (frmTouroku.hidDataFlg.value == 0){
		$("#imgSubDelete").toggle(false);	//--- 削除ﾎﾞﾀﾝ
	}
-->
</script>

<%
End Sub
%>

<%
Sub asMakeCommonHidden_TourokuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHidden_TourokuHTML() 
'*  機能概要　: HTML文作成(価格設定/端数設定 登録画面共通隠し項目)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.25 新規作成 by 高木
'************************************************************************
%>
	<input type="hidden" name="hidDispMode"			value="<% = apintDispMode %>">
	<input type="hidden" name="hidSetteiTaniFlg"	value="<% = apintSetteiFlg %>">
	<input type="hidden" name="hidDataFlg"			value="<% = apintDataFlg %>">
	<input type="hidden" name="hidRowIndex"			value="<% = apintRowIndex %>">

	<input type="hidden" name="hidKigyoCd"			value="<% = apstrKigyoCd %>">
	<input type="hidden" name="hidFCOwnerCd"		value="<% = apstrFCOwnerCd %>">
		
<%	'セッションチェック用hidden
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

end function
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: xErrCd(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  備考　　　:
'*  更新履歴　: Rev 11.10.24 新規作成 by 高木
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
	
	'ErrHTML作成
%>  <form name="frmTourokuErr">

	<table width="100%" height="150px">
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
