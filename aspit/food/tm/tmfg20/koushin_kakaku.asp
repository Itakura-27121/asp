<!-- koushin_kakaku.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
Response.Clear()

'************************************************************************
'*  ファイル名  : koushin_kakaku.asp
'*  機能概要    : 登録画面
'*  備考        :
'*  更新履歴    : Rev 11.10.24 新規作成 by 高木
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No31 by 吉村
'*              : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************

'************************************************************************
' ■定数定義 
'************************************************************************
'--- 価格設定区分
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
Dim apstrSelTopTaniName()	'--- ﾘﾝｸ選択設定単位名称
Dim apintSelLevel			'--- ﾘﾝｸ選択ﾚｺｰﾄﾞの単位階層
Dim apstrSelTopDataName()	'--- ﾘﾝｸ選択設データ名称


Dim apintUpdateMode			'--- 更新ﾓｰﾄﾞ（0：新価格登録、1：データ修正）
Dim apintDataFlg			'--- 登録ﾃﾞｰﾀの判断（0：ﾃﾞｰﾀなし、1：現情報のみ、2：現/新情報あり）
Dim apintDataModeFlg		'--- 更新ﾓｰﾄﾞと設定ﾃﾞｰﾀの判断（0：現情報の新規登録(新価格登録)
							'---						   1：新情報の新規登録(新価格登録)
							'---						   2：現情報の修正	　(データ修正)
							'---						   3：現/新情報の修正 (データ修正)

'--- 登録、明細表示用
Dim apstrAfterTanka_Now		'--- （現）適用後単価
Dim apstrAfterTanka_New		'--- （新）適用後単価

Dim apintErrorCd			'--- ｴﾗｰｺｰﾄﾞ
apintErrorCd = 0
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain
	
	Select Case Cint(apintPhase)
		Case P_CON_PHASE_UPDATE
		    If Not asUpdate() Then
				Call asReturnErrorHtml(-99)
			End If
		Case P_CON_PHASE_DELETE
		    If Not asDelete() Then
				Call asReturnErrorHtml(-99)
			End If
	End Select
	
	'--- ﾃﾞｰﾀ更新分を反映
	Call asMakehtml_Koushin_Kakaku()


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

	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	
	apintPhase		= Request("hidPhase")
	if apintPhase = "" then apintPhase = P_CON_PHASE_DISPLAY end if
	
	apintDispMode	= Request("hidDispMode")
	apintSetteiFlg	= Request("hidSetteiTaniFlg")

	apstrSysDate    = cfSetDatetime()	'--- システム日付
	
	apstrKigyoCd	= Request("hidKigyoCd")
	apstrFCOwnerCd	= Request("hidFCOwnerCd")
	
	apintRowIndex	= Request("hidRowIndex")
	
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
		if apstrYoyakuDay		= "" then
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
			

		'■ﾃﾞｰﾀがない場合、0ｾｯﾄ
		if apstrFCOwnerCd	= "" then apstrFCOwnerCd = 0	end if
		if apstrTenpoCd		= "" then apstrTenpoCd = 0		end if
		if apstrShiireCd	= "" then apstrShiireCd = 0		end if
		if apstrDaibunruiCd	= "" then apstrDaibunruiCd = 0	end if
		if apstrSyokuzaiCd	= "" then apstrSyokuzaiCd = ""	end if 

		
	else
		'--- 端数登録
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
		xSetteiKbn	= 1 + rKakaku / 100		'--- 区分:UP率のﾃﾞｰﾀ登録仕様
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
Function afGetTanka(vNowTanka,vNewTanka,vKijunDay)
'************************************************************************
'*  関数名　　: function afGetTanka() 
'*  機能概要　: 登録対象の適用後単価を取得
'*  引数　　　: vNowTanka:現情報の適用後単価、vNewTanka:新情報の適用後単価、
'*			  : vKijunDay:単価取得基準日
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.10.25 新規作成  by 高木
'*            : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************
	Dim xResult
	Dim xSql
	Dim xIdx
	Dim xCnt	

	afGetTanka = False
	
	xSql = ""
	xSql = xSql & "SELECT CASE WHEN CASE WHEN WK_食材.開始日_新 Is Null"
	xSql = xSql & "                      THEN WK_食材.基準日"
	xSql = xSql & "                      ELSE CONVERT( VARCHAR , DATEADD ( d , - 1 , WK_食材.基準日 ))"
	xSql = xSql & "                  END < IsNull( WK_食材.新単価開始日 , '9999/99/99' )"
	xSql = xSql & "            THEN dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部旧売価"
	xSql = xSql & "                       , WK_食材.店舗旧売価"
	xSql = xSql & "                       , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                       , WK_食材.UP率_現"
	xSql = xSql & "                       , WK_食材.UP額_現"
	xSql = xSql & "                       , WK_食材.端数処理区分"
	xSql = xSql & "                       , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "            ELSE dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部新売価"
	xSql = xSql & "                       , WK_食材.店舗新売価"
	xSql = xSql & "                       , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                       , WK_食材.UP率_現"
	xSql = xSql & "                       , WK_食材.UP額_現"
	xSql = xSql & "                       , WK_食材.端数処理区分"
	xSql = xSql & "                       , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "        END AS 店舗売価_現"
	xSql = xSql & "     , CASE WHEN IsNull(WK_食材.新単価開始日, '9999/99/99') > WK_食材.基準日"
	xSql = xSql & "            THEN dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部旧売価"
	xSql = xSql & "                       , WK_食材.店舗旧売価"
	xSql = xSql & "                       , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                       , WK_食材.UP率_新"
	xSql = xSql & "                       , WK_食材.UP額_新"
	xSql = xSql & "                       , WK_食材.端数処理区分"
	xSql = xSql & "                       , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "            ELSE dbo.fn_GetTenpoShiireTanka"
	xSql = xSql & "                       (WK_食材.本部新売価"
	xSql = xSql & "                       , WK_食材.店舗新売価"
	xSql = xSql & "                       , WK_食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "                       , WK_食材.UP率_新"
	xSql = xSql & "                       , WK_食材.UP額_新"
	xSql = xSql & "                       , WK_食材.端数処理区分"
	xSql = xSql & "                       , WK_食材.端数桁数"
	xSql = xSql & "                       )"
	xSql = xSql & "        END AS 店舗売価_新"
	xSql = xSql & "  FROM (SELECT WK_マスタ.企業CD"
	xSql = xSql & "             , WK_マスタ.FCｵｰﾅｰ企業CD"
	'--- FC/店舗
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then 
		xSql = xSql & "             ,WK_マスタ.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "             , WK_マスタ.仕入先CD"
	End Select	
	'--- 大分類も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 5,6,9,10,13,14,15,16
		xSql = xSql & "             , WK_マスタ.大分類CD"
	End Select	
	xSql = xSql & "             , WK_マスタ.企業食材CD"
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
	xSql = xSql & "          FROM (SELECT VM_店舗使用食材一覧.企業CD"
	xSql = xSql & "                     , VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD"
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then 
		xSql = xSql & "                     , VM_店舗使用食材一覧.店舗CD"
	end if
	'--- 仕入先も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "                     , VM_店舗使用食材一覧.仕入先CD"
	End Select	
	Select Case apintKakakuSetteiTaniFlg
	Case 5,6,9,10,13,14,15,16
		xSql = xSql & "                     , VM_店舗使用食材一覧.大分類CD"
	End Select	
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
	xSql = xSql & "                  FROM  VM_店舗使用食材一覧 WITH(NOLOCK)"
	xSql = xSql & "                 WHERE VM_店舗使用食材一覧.企業CD = " & apstrKigyoCd
	xSql = xSql & "                   AND 店舗単価適用ﾌﾗｸﾞ = 1"
	'--- 仕入先の単位指定ではない場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
	Case Else
		'システム日時点の仕入先を表示
		xSql = xSql & "                   AND VM_店舗使用食材一覧.開始日 <= '" & apstrSysDate & "'"
		xSql = xSql & "                   AND VM_店舗使用食材一覧.終了日 > '" & apstrSysDate & "'"
	End Select	
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       VM_店舗使用食材一覧.企業CD"
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then 
		xSql = xSql & "                     , VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD"
		xSql = xSql & "                     , VM_店舗使用食材一覧.店舗CD"
	else
		xSql = xSql & "                     , VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD"
	end if
	'--- 仕入先も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "                     , VM_店舗使用食材一覧.仕入先CD"
	End Select
	Select Case apintKakakuSetteiTaniFlg
	Case 5,6,9,10,13,14,15,16
		xSql = xSql & "                     , VM_店舗使用食材一覧.大分類CD"
	End Select	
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
	xSql = xSql & "               ) WK_マスタ"
	'****** 現情報JOIN ******
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	'--- FC/店舗
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then 
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD <> 0"
	else
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD = 0"
	end if
	'--- 仕入先も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD <> 0"
	Case Else
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD = 0"
	End Select
	xSql = xSql & "                   AND M_店舗仕入単価設定.大分類CD = 0"
	xSql = xSql & "                   AND M_店舗仕入単価設定.企業食材CD <> ''"
	xSql = xSql & "                   AND M_店舗仕入単価設定.開始日 = '0000/00/00'"
	xSql = xSql & "               ) WK_店舗仕入単価設定_食材_現"
	xSql = xSql & "            ON WK_マスタ.企業CD = WK_店舗仕入単価設定_食材_現.企業CD"
	'--- FC/店舗
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then 
		xSql = xSql & "           AND WK_マスタ.店舗CD = WK_店舗仕入単価設定_食材_現.店舗CD"
	else
		xSql = xSql & "           AND WK_マスタ.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_食材_現.FCｵｰﾅｰ企業CD"
	end if
	'--- 仕入先も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "           AND WK_マスタ.仕入先CD = WK_店舗仕入単価設定_食材_現.仕入先CD"
	End Select
	xSql = xSql & "           AND WK_マスタ.企業食材CD = WK_店舗仕入単価設定_食材_現.企業食材CD"
	'****** 新情報JOIN ******
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	'--- FC/店舗
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then 
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD <> 0"
	else
		xSql = xSql & "                 WHERE M_店舗仕入単価設定.FCｵｰﾅｰ企業CD <> 0"
		xSql = xSql & "                   AND M_店舗仕入単価設定.店舗CD = 0"
	end if
	'--- 仕入先も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD <> 0"
	Case Else
		xSql = xSql & "                   AND M_店舗仕入単価設定.仕入先CD = 0"
	End Select
	xSql = xSql & "                   AND M_店舗仕入単価設定.大分類CD = 0"
	xSql = xSql & "                   AND M_店舗仕入単価設定.企業食材CD <> ''"
	xSql = xSql & "                   AND M_店舗仕入単価設定.開始日 <> '0000/00/00'"
	xSql = xSql & "               ) WK_店舗仕入単価設定_食材_新"
	xSql = xSql & "            ON WK_マスタ.企業CD = WK_店舗仕入単価設定_食材_新.企業CD"
	'--- FC/店舗
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then 
		xSql = xSql & "           AND WK_マスタ.店舗CD = WK_店舗仕入単価設定_食材_現.店舗CD"
	else
		xSql = xSql & "           AND WK_マスタ.FCｵｰﾅｰ企業CD = WK_店舗仕入単価設定_食材_新.FCｵｰﾅｰ企業CD"
	end if
	'--- 仕入先も単位指定の場合
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "           AND WK_マスタ.仕入先CD = WK_店舗仕入単価設定_食材_新.仕入先CD"
	End Select
	xSql = xSql & "           AND WK_マスタ.企業食材CD = WK_店舗仕入単価設定_食材_新.企業食材CD"
	'****** その他JOIN ******	
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗仕入単価端数設定 M_店舗仕入単価端数設定_FC WITH(NOLOCK)"
	xSql = xSql & "            ON WK_マスタ.企業CD = M_店舗仕入単価端数設定_FC.企業CD"
	xSql = xSql & "           AND WK_マスタ.FCｵｰﾅｰ企業CD = M_店舗仕入単価端数設定_FC.FCｵｰﾅｰ企業CD"
	xSql = xSql & "           AND M_店舗仕入単価端数設定_FC.FCｵｰﾅｰ企業CD <> 0"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗仕入単価端数設定 M_店舗仕入単価端数設定_企業 WITH(NOLOCK)"
	xSql = xSql & "            ON WK_マスタ.企業CD = M_店舗仕入単価端数設定_企業.企業CD"
	xSql = xSql & "           AND M_店舗仕入単価端数設定_企業.FCｵｰﾅｰ企業CD = 0"
	xSql = xSql & "       ) WK_食材"
	xSql = xSql & " WHERE WK_食材.企業CD = " & apstrKigyoCd
	if (apintKakakuSetteiTaniFlg Mod 2) = 0 then
		xSql = xSql & "   AND 店舗CD = " & apstrTenpoCd
	else
		xSql = xSql & "   AND FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
	end if
	Select Case apintKakakuSetteiTaniFlg
	Case 3,4,9,10,11,12,15,16
		xSql = xSql & "   AND 仕入先CD = " & apstrShiireCd
	End Select	
	xSql = xSql & "   AND 企業食材CD = '" & apstrSyokuzaiCd & "'"
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,apintMstDataCnt,apstrMstData,True)
	
	Select Case xResult
	Case SQL_SUCCESS
		apintErrorCd = 0

		'--- 取得ﾃﾞｰﾀを変数にｾｯﾄ
		vNowTanka = apstrMstData(0,0)
		if apintDataModeFlg = 1 or apintDataModeFlg = 3 then	
			vNewTanka = apstrMstData(1,0)
		end if
	Case Else
		Call csOutputLogTxt(err.number, "afGetTanka(koushin_kakaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		apintErrorCd = 98
		
		'--- 変数ｸﾘｱ
		vNowTanka = ""
		vNewTanka = ""
	
	End Select

	afGetTanka = True
	
End Function
%>

<%
Function asUpdate()
'************************************************************************
'*	関数名	  : asUpdate
'*	機能概要  : 更新処理（登録）
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.10.13 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xInsCnt

On Error Resume Next

	asUpdate = False
	
	'DB接続
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.number, "asUpdate(koushin_kakaku.asp):" & Err.Description, "Error", SESSION("PROCID"))
		Exit Function
	End If

    'トランザクション開始
    objConn.BeginTrans

	'--- データ削除
	xSql = ""
	xSql = xSql & " DELETE FROM"
	xSql = xSql & "     M_店舗仕入単価設定"
	xSql = xSql & " WHERE"
	xSql = xSql & "         企業CD = " & apstrKigyoCd
	xSql = xSql & "   AND"
	xSql = xSql & "         FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
	xSql = xSql & "   AND"
	xSql = xSql & "         店舗CD = " & apstrTenpoCd
	xSql = xSql & "   AND"
	xSql = xSql & "         仕入先CD = " & apstrShiireCd
	xSql = xSql & "   AND"
	xSql = xSql & "         大分類CD = " & apstrDaibunruiCd
	xSql = xSql & "   AND"
	xSql = xSql & "         企業食材CD = '" & apstrSyokuzaiCd & "'"
	    
	'SQL実行
	objConn.Execute xSql, xCnt
	
	If err <> 0 Then
	   Call csOutputLogTxt(Err.Number, "afUpdate(koushin_kakaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   'ロールバック
	   objConn.RollbackTrans
	   'L_ログ
	   Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
	   'DB切断
	   Call cfCloseDatabase
	   Exit Function
	End If	
	'L_ログ
	Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)

	'--- データ登録
	'--- 現・新情報のﾃﾞｰﾀ修正の場合SQLを2回実行
	select case apintDataModeFlg
	case 0,2
		xInsCnt = 1
	case 1,3
		xInsCnt = 2
	end select 
		
	for xIdx = 1 to xInsCnt
		
		xSql = asInsertSql(xIdx)
		
		'SQL実行
		objConn.Execute xSql, xCnt

		If err <> 0 Then
		   Call csOutputLogTxt(Err.Number, "afUpdate(koushin_kakaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		   'ロールバック
		   objConn.RollbackTrans
		   'L_ログ
		   Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
		   'DB切断
		   Call cfCloseDatabase
		   Exit Function
		End If	
		'L_ログ
		Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
	next
	    
    'コミット
	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
	asUpdate = True

End Function
%>

<%
Function asDelete()
'************************************************************************
'*	関数名	  : asDelete
'*	機能概要  : 削除処理
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.10.13 新規作成 by 高木
'************************************************************************
    dim xSql
    Dim xCnt

On Error Resume Next

	asDelete = False
	
	'DB接続
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.number, "asDelete(koushin_kakaku.asp):" & Err.Description, "Error", SESSION("PROCID"))
		Exit Function
	End If

	xSql = ""
	xSql = xSql & " DELETE FROM"
	xSql = xSql & "     M_店舗仕入単価設定"
	xSql = xSql & " WHERE"
	xSql = xSql & "         企業CD = " & apstrKigyoCd
	xSql = xSql & "   AND"
	xSql = xSql & "         FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
	xSql = xSql & "   AND"
	xSql = xSql & "         店舗CD = " & apstrTenpoCd
	xSql = xSql & "   AND"
	xSql = xSql & "         仕入先CD = " & apstrShiireCd
	xSql = xSql & "   AND"
	xSql = xSql & "         大分類CD = " & apstrDaibunruiCd
	xSql = xSql & "   AND"
	xSql = xSql & "         企業食材CD = '" & apstrSyokuzaiCd & "'"
	    
	'SQL実行
	objConn.Execute xSql, xCnt
	
	If err <> 0 Then
	   Call csOutputLogTxt(Err.Number, "asDelete(koushin_kakaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   'L_ログ
	   Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
	   'DB切断
	   Call cfCloseDatabase
	   Exit Function
	End If	

	'L_ログ
	Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
	
	'DB切断
	Call cfCloseDatabase
	
	asDelete = True
	
End Function
%>

<%
Function asInsertSql(rFlg)
'************************************************************************
'*  関数名　　: Function asInsertSql() 
'*  機能概要　: 登録処理用SQL作成
'*  引数　　　: rFlg SQL処理回数（価格登録時 1:現情報、2:新情報）
'*  戻り値　　: 登録処理用SQL
'*  備考　　　:
'*  更新履歴　: Rev 11.10.13 新規作成  by 高木
'************************************************************************
Dim xSql

Dim xStartDay
Dim xEndDay
Dim xSetteiKbn
Dim xKakaku

	asInsertSql = ""
	

	select case apintDataModeFlg
	case 0,2	'--- 現情報（新規、修正登録）
		xStartDay	= apstrStartDay
		xEndDay		= apstrEndDay
		xSetteiKbn	= apintNew_SetteiKbn_Now
		xKakaku		= apstrNew_Kakaku_Now

	case 1	'--- 新情報（新規登録）、現・新情報（修正登録）
			
		if rFlg = 1 then

			if apintDataFlg = 1 then	
			'--- 現情報のみ			
				xStartDay	= apstrStartDay
				xEndDay		= apstrNew_YoyakuDay
				xSetteiKbn	= apintSetteiKbn_Now
				xKakaku		= apstrKakaku_Now
			else
			'--- 現/新情報あり
				xStartDay	= apstrStartDay
				xEndDay		= apstrNew_YoyakuDay
				xSetteiKbn	= apintSetteiKbn_New
				xKakaku		= apstrKakaku_New
			end if
		else
			xStartDay	= apstrNew_YoyakuDay
			xEndDay		= apstrEndDay
			xSetteiKbn	= apintNew_SetteiKbn_New
			xKakaku		= apstrNew_Kakaku_New
		end if

	case 3		'--- 新情報（新規登録）、現・新情報（修正登録）
			
		if rFlg = 1 then
			xStartDay	= apstrStartDay
			xEndDay		= apstrNew_YoyakuDay
			xSetteiKbn	= apintNew_SetteiKbn_Now
			xKakaku		= apstrNew_Kakaku_Now
		else
			xStartDay	= apstrNew_YoyakuDay
			xEndDay		= apstrEndDay
			xSetteiKbn	= apintNew_SetteiKbn_New
			xKakaku		= apstrNew_Kakaku_New
		end if
	end select

	xSql = ""
 	xSql = xSql & " INSERT INTO M_店舗仕入単価設定"
	xSql = xSql & " ("
	xSql = xSql & "     企業CD"
	xSql = xSql & "     ,仕入先CD"
	xSql = xSql & "     ,FCｵｰﾅｰ企業CD"
	xSql = xSql & "     ,店舗CD"
	xSql = xSql & "     ,大分類CD"
	xSql = xSql & "     ,企業食材CD"
	xSql = xSql & "     ,開始日"
	xSql = xSql & "     ,終了日"
	xSql = xSql & "     ,UP率"
	xSql = xSql & "     ,UP額"
	xSql = xSql & "     ,ﾕｰｻﾞID"
	xSql = xSql & "     ,更新日付"
	xSql = xSql & " )"
	xSql = xSql & " VALUES"
 	xSql = xSql & " (   " &  apstrKigyoCd
	xSql = xSql & "     ," & apstrShiireCd
	xSql = xSql & "     ," & apstrFCOwnerCd
	xSql = xSql & "     ," & apstrTenpoCd
	xSql = xSql & "     ," & apstrDaibunruiCd
	xSql = xSql & "     ,'" & apstrSyokuzaiCd & "'"
	xSql = xSql & "     ,'" & xStartDay & "'"
	xSql = xSql & "     ,'" & xEndDay & "'"
	xSql = xSql & "     ," & xSetteiKbn
	xSql = xSql & "     ," & xKakaku
	xSql = xSql & "     ,'" & Session("LogonID") & "'"
	xSql = xSql & "     ,'" & cfSetDatetime() & "'"
	xSql = xSql & " )"

	
	'戻り値設定
	asInsertSql = xSql

End Function
%>

<%
Sub asMakehtml_Koushin_Kakaku()
'************************************************************************
'*  関数名      : asMakehtml_Koushin_Kakaku
'*  機能概要    : Html作成（価格設定変更後）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.10.25 新規作成 by 高木
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No31 by 吉村
'************************************************************************
'/** 定数宣言 **/
Const CON_PARCENT = "%"

Dim xBGColor    '--- 明細背景色
Dim xIdx		'--- ﾙｰﾌﾟｶｳﾝﾀ
Dim xItems
Dim xKijunday	'--- 基準日

'--- 現情報
Dim xValSetteiKbn_Now
Dim xValKakakuSettei_Now
Dim xWK_SetteiKbn_Now
Dim xWK_KakakuSettei_Now

'--- 新情報
Dim xStartDay_New
Dim xValSetteiKbn_New
Dim xValKakakuSettei_New
Dim xWK_SetteiKbn
Dim xWK_KakakuSettei

Dim xParcent_Now
Dim xParcent_New
	
	select case apstrSelSetteiFlg
	case 1
		xSetteiNm = "FCｵｰﾅｰ"
		xBGColor  = "cell_field2"
	case 2
		xSetteiNm = "店舗"
		xBGColor  = "cell_field2"
	case 3
		xSetteiNm = "仕入先"
		xBGColor  = "cell_field4"
	case 4
		xSetteiNm = "大分類"
		xBGColor  = "cell_field3"
	case 5
		xSetteiNm = "食材"
		xBGColor  = "cell_field"
	end select
	
	'--- 表示用変数初期化
	xValSetteiKbn_Now	 = ""
	xValKakakuSettei_Now = ""
	apstrAfterTanka_Now	 = ""
	xStartDay_New		 = ""
	xValSetteiKbn_New	 = ""
	xValKakakuSettei_New = ""
	apstrAfterTanka_Now	 = ""	
	
	'--- 登録ﾊﾟﾀｰﾝによる表示ﾃﾞｰﾀ
	select case apintDataModeFlg
	case 0,2	'--- 現情報（新規、修正登録）
		xValSetteiKbn_Now	 = apintNew_SetteiKbn_Now
		xValKakakuSettei_Now = apstrNew_Kakaku_Now

	case 1	'--- 新情報（新規登録）
			
		if apintDataFlg = 1 then	
		'--- 現情報のみ			
			xValSetteiKbn_Now	 = apintSetteiKbn_Now
			xValKakakuSettei_Now = apstrKakaku_Now
		else
		'--- 現/新情報あり
			xValSetteiKbn_Now	 = apintSetteiKbn_New
			xValKakakuSettei_Now = apstrKakaku_New
		end if
		xStartDay_New		 = apstrNew_YoyakuDay
		xValSetteiKbn_New	 = apintNew_SetteiKbn_New
		xValKakakuSettei_New = apstrNew_Kakaku_New
	case 3	'--- 現・新情報（修正登録）
		xValSetteiKbn_Now	 = apintNew_SetteiKbn_Now
		xValKakakuSettei_Now = apstrNew_Kakaku_Now
	
		xStartDay_New		 = apstrNew_YoyakuDay
		xValSetteiKbn_New	 = apintNew_SetteiKbn_New
		xValKakakuSettei_New = apstrNew_Kakaku_New
	end select

	'■■■　現情報　■■■
	xWK_SetteiKbn_Now	 = ""
	xWK_KakakuSettei_Now = ""
	xParcent_Now = ""

	'--- 設定区分、価格設定
	if xValSetteiKbn_Now <> "" and xValKakakuSettei_Now <> "" then
		if xValSetteiKbn_Now <> 0 and xValKakakuSettei_Now = 0 then			'--- UP率
			xWK_SetteiKbn_Now = P_CON_SETTEI_KBN_1
			'倍精度に変換されていたのを単精度に明示的に変換する
			'xWK_KakakuSettei_Now = (xValSetteiKbn_Now -1) * 100		'--- 区分:UP率の画面表示仕様
			xWK_KakakuSettei_Now = CCur((xValSetteiKbn_Now -1) * 100)	'--- 区分:UP率の画面表示仕様
			xParcent_Now = CON_PARCENT
		elseif xValSetteiKbn_Now = 1 and xValKakakuSettei_Now <> 0 then		'--- UP額
			xWK_SetteiKbn_Now = P_CON_SETTEI_KBN_2
			xWK_KakakuSettei_Now = xValKakakuSettei_Now
		elseif (xValSetteiKbn_Now = 0) _
			or (xValSetteiKbn_Now = 0 and xValKakakuSettei_Now = 0) then	'--- 固定額
			xWK_SetteiKbn_Now = P_CON_SETTEI_KBN_3
			xWK_KakakuSettei_Now = xValKakakuSettei_Now
		end if
	end if
	
	'■■■　新情報　■■■
	xWK_SetteiKbn_New	 = ""
	xWK_KakakuSettei_New = ""
	xParcent_New = ""

	'--- 設定区分、価格設定
	if xValSetteiKbn_New <> "" and xValKakakuSettei_New <> "" then
		if xValSetteiKbn_New <> 0 and xValKakakuSettei_New = 0 then		'--- UP率
			xWK_SetteiKbn_New = P_CON_SETTEI_KBN_1
			'倍精度に変換されていたのを単精度に明示的に変換する
			'xWK_KakakuSettei_New = (xValSetteiKbn_New -1) * 100		'--- 区分:UP率の画面表示仕様
			xWK_KakakuSettei_New = Ccur((xValSetteiKbn_New -1) * 100)	'--- 区分:UP率の画面表示仕様
			xParcent_New = CON_PARCENT
		elseif xValSetteiKbn_New = 1 and xValKakakuSettei_New <> 0 then	'--- UP額
			xWK_SetteiKbn_New = P_CON_SETTEI_KBN_2
			xWK_KakakuSettei_New = xValKakakuSettei_New
		elseif (xValSetteiKbn_New = 0) _
			or (xValSetteiKbn_New = 0 and xValKakakuSettei_New = 0) then	'--- 固定額
			xWK_SetteiKbn_New = P_CON_SETTEI_KBN_3
			xWK_KakakuSettei_New = xValKakakuSettei_New
		end if
	end if
	
	Select Case apintDataModeFlg
	Case 0,2
		xKijunday = cfSetDatetime()
	Case 1,3
		xKijunday = xStartDay_New
	End Select
	
	'--- 食材の場合表示単価を取得する
	if Cint(apintPhase) = P_CON_PHASE_UPDATE And apstrSelSetteiFlg = 5 then
		Call afGetTanka(apstrAfterTanka_Now, apstrAfterTanka_New, xKijunday)
	end if	
			
	'■ﾘﾝｸ用の引継ぎﾃﾞｰﾀ作成
	xItems = ""
	xItems = xItems & "'"	& apstrSelSetteiFlg			'--- 選択設定単位
	xItems = xItems & "','"	& apstrKigyoCd				'--- 企業ｺｰﾄﾞ
	xItems = xItems & "','" & apstrSelCode				'--- 選択ｺｰﾄﾞ
	xItems = xItems & "','" & apstrSelName				'--- 選択名称
	xItems = xItems & "','" & apstrSelTopCnt			'--- 上位項目数
	xItems = xItems & "','" & join(apstrSelTopCode,",")	'--- 上位項目ｺｰﾄﾞ
	xItems = xItems & "','" & apintSelLevel				'--- 選択ﾚｺｰﾄﾞの単位階層
	xItems = xItems & "','" & apintRowIndex				'--- ﾃﾞｰﾀ行Index
	xItems = xItems & "'"
	

	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<table class="nodisp">
<tr>
	<td class="cell_field cell_center <%=xBGColor%>"><%= xSetteiNm %></td>
	<td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText" onclick="asjOpenTouroku(<% = xItems %>);"><%= apstrSelCode %></span></td>
	<td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText" onclick="asjOpenTouroku(<% = xItems %>);"><%= apstrSelName %></span></td>
	<%'■■■現情報■■■ %>
	<td class="cell_field cell_center <%=xBGColor%>"><%= xWK_SetteiKbn_Now %></td>
	<td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xWK_KakakuSettei_Now) %><%= xParcent_Now %></td>
	<td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(apstrAfterTanka_Now) %></td>
	<%'■■■新情報■■■ %>
	<td class="cell_field cell_right  <%=xBGColor%>"><%= xStartDay_New %></td>
	<td class="cell_field cell_center <%=xBGColor%>"><%= xWK_SetteiKbn_New %></td>
	<td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(xWK_KakakuSettei_New) %><%= xParcent_New %></td>
	<td class="cell_field cell_right  <%=xBGColor%>"><%= afCommaEditing(apstrAfterTanka_New) %></td>
	
	<input type="hidden" id="hidReturnCode" value="<%= apintErrorCd %>" />
</tr>
</table>
<%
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
Sub asReturnErrorHtml(xReturnCode)
'************************************************************************
'*  関数名　　: Sub asReturnErrorHtml() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev11.10.31 新規作成 by 高木
'************************************************************************
		
	'HTMLレスポンスの生成
	If xReturnCode <> 0 Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
%>
		<div>
			  <input type="hidden" id="hidReturnCode" value="<% = xReturnCode %>" />
		</div>
<%
		Response.End
	End If
End Sub
%>