<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_ajax_search_js.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_ajax_search_html.asp"-->

<%
'************************************************************************
'*  ファイル名	: syokuzai_ajax_search.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: ★★★「Rev 17.1.11」よりメニューレシピ設定レイヤでは『tmf310RecipeLayer_shokuzai_search_ajax.asp』を使用しています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'*              : Rev 15.5.7   複数店舗指定での食材指定変更食材検索部の不具合修正 by tamura
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 22.11.21 V2A9-457【保守対応】【タイムアウトエラー】食材指定変更 暫定対応  help-8633 by 西野
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim apstrLogName			'ログ出力用名称
	Dim apintDefault_ShoriMode
	Dim apintHyojiKbn			'0:食材指定変更 1:ﾚｼﾋﾟ食材指定 2:初期検索食材指定
	Dim aplngKigyoCd			'所属企業ｺｰﾄﾞ
	Dim apStrTaisyoBi			'対象日(検索画面)
	Dim aplngRecNum
	Dim apintPageHoukou
	Dim aplngSelPage
	Dim xListCnt
	Dim xListTbl()
	Dim apintHyojiKensu
	Dim apSearchResult
	Dim apMenuSiyoFlg
	Dim apNewOldKbn
	Dim aplngGyotaiCd			'引継業態コード
	Dim aplngTenpoCd			'店舗ｺｰﾄﾞ
	Dim apStrSelZumiSyokuzaiCdComma
	Dim apintWindowKbn
	Dim apintMeisaiPhase	
	Dim apintRecipePhase
	Dim apintHanseihinRecipeTani
	Dim apstrMenuCd
	Dim apStrSyoriTime
	Dim apstrSessionId
	
	Dim aplngShiireCd
	Dim apstrDaibunruiCd
	Dim apstrChubunruiCd
	Dim apstrSyokuzaiSearchCdFrom
	Dim apstrSyokuzaiSearchCdTo
	Dim apstrSyokuzaiSearchCdMulti
	Dim apintSyokuzaiSearchCdSearchKbn
	Dim apstrSyokuzaiSearchNm
	Dim apintSyokuzaiSearchNameSearchKbn	'1:AND 2:OR 3:含まない
	Dim apintSyokuzaiSearchHandling
	
	Dim apStrEditSyokuzaiCd			'食材CD（レシピ画面食材検索テキストより）
	Dim apintGyotaiTenpoTransitionFlg '業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
	Dim apintZeiHyojiKbn            '税表示区分
	
	Dim objBASP
	Dim xstrPGID
	Dim xstrTest
	Dim xstrList
	Dim xstrListName
	Dim xstrKensaku
	
On Error Resume Next
	
	
	'■食材情報
	Const P_CON_SYOKUZAI_SYOKUZAICD = 0		'食材CD
	Const P_CON_SYOKUZAI_SYOKUZAINM = 1		'食材名称
	Const P_CON_SYOKUZAI_KIKAKU = 2			'規格
	Const P_CON_SYOKUZAI_TANINM = 3			'単位名称
	Const P_CON_SYOKUZAI_CALORIE = 4		'ｶﾛﾘｰ
	Const P_CON_SYOKUZAI_TANKA = 5			'単価
	Const P_CON_SYOKUZAI_TANICD = 6			'調理単位CD
	Const P_CON_SYOKUZAI_SHIIRESAKINM = 7	'SIIRESAKI MEI 
	
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	call asRequestSet
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'食材データ取得
	If Not(afGetSyokuzaiData()) Then
		Response.End
	End If

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	call asCreateJavascriptHtml_MeisaiSyokuzai
	
	select case apintDefault_ShoriMode
		case P_CON_SYOKUZAI_POP_MODE_TANITU_SEARCH
		'レシピ設定画面 単一検索
			call asRecipeDispSyokuzaiAdd
		case P_CON_SYOKUZAI_POP_MODE_SYOKUZAICHANGE_INITIAL
		'食材変更画面 初期 変更前食材情報セット
			call asSyokuzaiChangeDispSyokuzaiSet
		case else
		'通常検索
			call asMeisaiSyokuzaiDetailHtml
	end select
%>
<%
Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	
	on error resume next
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'フェーズフラグ取得
	apintDefault_ShoriMode 		= CInt(Trim(CStr(Request("hidPhase"))))
	apstrLogName 				= cfRequestToCStr("hidLogName")
	apintHyojiKbn 				= cfRequestToCInt("hidHyojiKbn",0)
	aplngKigyoCd 				= Trim(CStr(Session("wk_ComCD")))
	aplngGyotaiCd 				= cfRequestToCStr("hidSelGyotaiCd")
	aplngTenpoCd  				= cfRequestToCStr("hidSelTenpoCd")
	apMenuSiyoFlg 				= cfRequestToCInt("hidMenuSiyoFlg",0)
	apNewOldKbn 				= cfRequestToCInt("hidNewOldKbn",0)
	apStrTaisyoBi 				= cfRequestToCStr("hidTaisyobi")
	apStrSelZumiSyokuzaiCdComma = cfRequestToCStr("hidSelZumiSyokuzaiCdComma")
	apintMeisaiPhase 			= cfRequestToCInt("hidMeisaiPhase",0)

	apintHyojiKensu = cfRequestToCInt("selSyokuzaiSearchDispCount", P_CON_MAX_COUNT_DEFAULT)
	aplngRecNum      = Request("hidSyokuzaiSearchRecNum")		'ページのレコードナンバー
	aplngSelPage = Request("hidSyokuzaiSearchSelPage")
	If aplngSelPage  = "" Then
		aplngSelPage = 1
	End If
	apintPageHoukou = Request("hidSyokuzaiPageHoukou")
	if apintPageHoukou = "" then
		apintPageHoukou =0
	end if
	
	apStrEditSyokuzaiCd = cfRequestToCStr("hidEditSyokuzaiCd")
	
	aplngShiireCd 				= cfRequestToClng("hidSyokuzaiSearchShiireCd",0)
	apstrDaibunruiCd 			= cfRequestToCStr("hidSyokuzaiSearchDaibunruiCd")
	apstrChubunruiCd 			= cfRequestToCStr("hidSyokuzaiSearchChubunruiCd")
	apstrSyokuzaiSearchCdFrom 		= cfRequestToCStr("hidSyokuzaiSearchCdFrom")
	apstrSyokuzaiSearchCdTo 			= cfRequestToCStr("hidSyokuzaiSearchCdTo")
	apstrSyokuzaiSearchCdMulti		= cfRequestToCStr("hidSyokuzaiSearchCdMulti")
	apintSyokuzaiSearchCdSearchKbn 	= cfRequestToCInt("hidSyokuzaiSearchCdSearchKbn",0)	
	apstrSyokuzaiSearchNm 			= cfRequestToCStrWithBASP("hidSyokuzaiSearchNm", objBASP)
	apintSyokuzaiSearchNameSearchKbn 	= cfRequestToCInt("hidSyokuzaiSearchNameSearchKbn",0)
	apintSyokuzaiSearchHandling			= cfRequestToCInt("hidSyokuzaiHandling",0)
	apintWindowKbn 	= cfRequestToCInt("hidWindowKbn",1)
	apintRecipePhase   = cint(Request("hidMenuPhase"))
	apintHanseihinRecipeTani   = cfRequestToCInt("hidHanseihinRecipeTani",0)
	apstrMenuCd				   = cfRequestToCStr("hidSelMenuCd")
	apStrSyoriTime = request("hidStrSyoriTime")	
	apstrSessionId = Session.SessionID
	apintGyotaiTenpoTransitionFlg = cfRequestToCInt("hidGyotaiTenpoTransitionFlg",0)
	apintZeiHyojiKbn = cfRequestToCInt("hidZeiHyojiKbn", 0)
	
	Set objBASP = Nothing
	
end sub

function afGetSyokuzaiData()
'************************************************************************
'*	ファイル名	: function afGetSyokuzaiData
'*	版数		: 001
'*	機能概要	: 食材データ取得
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*          　　: Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'*          　　: Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xGyotaiList
Dim xTenpoList
Dim xGyotaiCnt
Dim xTenpoCnt
Dim xIdx
Dim xSqlPhase
Dim xAllSelectNoFlg
Dim xGyotaiSelectNoFlg
Dim xTenpoSelectNoFlg
Dim xJoinSu
Const P_CON_SQL_PHASE_TANITU = 0			'単一業態or単一店舗用
Const P_CON_SQL_PHASE_MULTI  = 1			'複数業態or複数店舗用
Const P_CON_SQL_PHASE_SYOKI  = 2			'初期画面用

	afGetSyokuzaiData = False

	on error resume next

	
	'SQLの処理分岐
	select case apintHyojiKbn 
		case P_CON_SYOKUZAI_POP_HYOJIKBN_RECIPE 
		'◆◆◆レシピ設定画面より遷移◆◆◆	
			xSqlPhase = P_CON_SQL_PHASE_TANITU
		
		case P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEBEFORE,P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEAFTER
		'◆◆◆複数業態or複数店舗用◆◆◆
			if apintMeisaiPhase = P_CON_SHORI_MODE_MEISAIPHASE_TANITU then
				xSqlPhase = P_CON_SQL_PHASE_TANITU
			else
				xSqlPhase = P_CON_SQL_PHASE_MULTI
			end if
		case else
		'◆◆◆初期画面・食材指定画面より遷移◆◆◆
			xSqlPhase = P_CON_SQL_PHASE_SYOKI
	end select
	
	if (apintHyojiKbn = P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEBEFORE or apintHyojiKbn = P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEAFTER) then
		'食材変更画面より遷移の場合 業態選択されたか店舗選択されたか判断
		
		xAllSelectNoFlg    = 1
		xGyotaiSelectNoFlg = 1
		xTenpoSelectNoFlg  = 1
		
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
				xGyotaiList = split(request("hidSelGyotaiList"),",")
				xTenpoList = split(request("hidSelTenpoList"),",")
				
				xAllSelectNoFlg = 0 '明細画面で業態・店舗を選択するので
				xJoinSu = 0
				for xIdx = 0 to 1
					if afGetWkGyotaiTenpoExistsData(xIdx) = false then
						exit function
					end if
					if xIdx = 0 then
						if xListCnt = 0 then
							xGyotaiSelectNoFlg = 1
						else
							xGyotaiSelectNoFlg = 0
							xJoinSu = xJoinSu + 1
						end if
					else
						if xListCnt = 0 then
							xTenpoSelectNoFlg = 1
						else
							xTenpoSelectNoFlg = 0
							xJoinSu = xJoinSu + 1
						end if
					end if
				next
				
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
				if apMenuSiyoFlg = P_CON_GYOTAIMENU then
					xGyotaiList = split(request("hidSelGyotaiList"),",")
					xTenpoList = ""
					
				else
					xGyotaiList = ""
					xTenpoList = split(request("hidSelTenpoList"),",")
					
				end if
		end select
		
		if xGyotaiList <> "" then
			if xGyotaiList(0) <> 0 then
				xAllSelectNoFlg = 0
				xGyotaiSelectNoFlg = 0
			end if
		end if
		if xTenpoList <> "" then
			if xTenpoList(0) <> 0 then
				xAllSelectNoFlg = 0
				xTenpoSelectNoFlg = 0
			end if
		end if
		
	end if
	
	Set xParameterList = New ParameterList
	
	xSql = " SELECT  "
	select case xSqlPhase 
		case P_CON_SQL_PHASE_TANITU 	
		'◆◆◆単一業態or単一店舗用◆◆◆
			xSql = xSql & "  ISNULL(WK_企業食材.企業食材CD,'') AS 企業食材CD "
			xSql = xSql & " ,ISNULL(WK_企業食材.企業食材名称,'') "
			xSql = xSql & " ,ISNULL(WK_企業食材.規格,'') AS 規格 "
			xSql = xSql & " ,ISNULL(単位名称,'') "
			xSql = xSql & " ,ISNULL(IsNull(M_ｶﾛﾘｰ.ｶﾛﾘｰ/M_ｶﾛﾘｰ.換算係数,0),0) AS ｶﾛﾘｰ "
			xSql = xSql & " ,ISNULL(CASE WHEN ? = 2 AND WK_企業食材.消費税区分 = 1"
			Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
			xSql = xSql & "              THEN CASE WHEN 調理倍率=0"
			xSql = xSql & "                        THEN 0"
			xSql = xSql & "                        ELSE ROUND(WK_企業食材.売価/調理倍率 * 100 / (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2) END"
			xSql = xSql & "              WHEN ? = 1 AND WK_企業食材.消費税区分 = 0"
			Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
			xSql = xSql & "              THEN CASE WHEN 調理倍率=0 "
			xSql = xSql & "                        THEN 0 "
			xSql = xSql & "                        ELSE ROUND(WK_企業食材.売価/調理倍率 * (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2) END"
			xSql = xSql & "              ELSE CASE WHEN 調理倍率=0 THEN 0 ELSE WK_企業食材.売価/調理倍率 END"
			xSql = xSql & "         END, 0) AS 単価"
			xSql = xSql & " ,調理単位CD "
			xSql = xSql & " ,M_企業仕入先.仕入先略称 AS 仕入先名称 "
			
			
		case P_CON_SQL_PHASE_MULTI
		'◆◆◆複数業態or複数店舗用◆◆◆
		
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
				xSql = xSql & "   WK_企業食材.企業食材CD "
				xSql = xSql & "   , WK_企業食材.企業食材名称 "
				xSql = xSql & "   , WK_企業食材.規格 "
				xSql = xSql & "   , 単位名称 "
				xSql = xSql & "   , '' AS ｶﾛﾘｰ "
				xSql = xSql & "   , ("
				xSql = xSql & "   CASE WHEN ? = 2 AND WK_企業食材.消費税区分 = 1"
				Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
				xSql = xSql & "          THEN ROUND("
				xSql = xSql & afGetBaikaSQL(xParameterList)
				xSql = xSql & "           * 100 / (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"

				xSql = xSql & "          WHEN ? = 1 AND WK_企業食材.消費税区分 = 0"
				Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
				xSql = xSql & "          THEN ROUND("
				xSql = xSql & afGetBaikaSQL(xParameterList)
				xSql = xSql & "           * (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
				xSql = xSql & "          ELSE "
				xSql = xSql & afGetBaikaSQL(xParameterList)
				xSql = xSql & "     END "
				xSql = xSql & "     ) AS 売価"
				xSql = xSql & "   , WK_企業食材.調理単位CD "
				xSql = xSql & "   , ISNULL(M_企業仕入先.仕入先略称,'') AS 仕入先名称  "
				
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
				xSql = xSql & "   WK_企業食材.企業食材CD "
				xSql = xSql & "   , WK_企業食材.企業食材名称 "
				xSql = xSql & "   , WK_企業食材.規格 "
				xSql = xSql & "   , 単位名称 "
				xSql = xSql & "   , '' AS ｶﾛﾘｰ "
				xSql = xSql & " , ( "
				xSql = xSql & "   CASE WHEN ? = 2 AND WK_企業食材.消費税区分 = 1"
				Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
				xSql = xSql & "          THEN ROUND("
				xSql = xSql & afGetBaikaSQL(xParameterList)
				xSql = xSql & "           * 100 / (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"

				xSql = xSql & "          WHEN ? = 1 AND WK_企業食材.消費税区分 = 0"
				Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
				xSql = xSql & "          THEN ROUND("
				xSql = xSql & afGetBaikaSQL(xParameterList)
				xSql = xSql & "           * (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
				xSql = xSql & "          ELSE "
				xSql = xSql & afGetBaikaSQL(xParameterList)
				xSql = xSql & "     END "
				xSql = xSql & " ) AS 売価  "
				
				xSql = xSql & "   , WK_企業食材.調理単位CD "
				xSql = xSql & "   , ISNULL(M_企業仕入先.仕入先略称,'') AS 仕入先名称  "

		end select
		case else
		'◆◆◆初期画面用◆◆◆
			xSql = xSql & "  ISNULL(WK_企業食材.企業食材CD,'') AS 企業食材CD "
			xSql = xSql & " ,ISNULL(WK_企業食材.企業食材名称,'') "
			xSql = xSql & " ,'' AS 規格 "
			xSql = xSql & " ,ISNULL(単位名称,'') "
			xSql = xSql & " ,''AS ｶﾛﾘｰ "
			xSql = xSql & " ,'' AS 単価 "
			xSql = xSql & " ,WK_企業食材.調理単位CD AS 調理単位CD "
			xSql = xSql & " ,'' AS 仕入先名称 "
	end select
	xSql = xSql & " FROM (SELECT CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
	xSql = xSql & "              END AS 軽減税率,"
	xSql = xSql & "              CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
	xSql = xSql & "              END AS 消費税率"
	xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率, ("

	select case xSqlPhase 
		case P_CON_SQL_PHASE_TANITU
		'◆◆◆単一業態or単一店舗用◆◆◆
			if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
			'■■■業態メニュー■■■
				xSql = xSql & "  SELECT 企業CD,企業食材CD,大分類CD,中分類CD,調理単位CD,調理倍率,企業食材名称,業者食材CD "
				xSql = xSql & "  ,CASE WHEN 新単価開始日 > ? THEN 旧売価 ELSE 新売価 END AS 売価 "
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "  ,規格 "
				xSql = xSql & "  ,仕入先CD "
				xSql = xSql & "  ,半製品区分 "
				xSql = xSql & "  ,取扱終了日 "
				xSql = xSql & "  ,消費税区分 "
				xSql = xSql & "  ,消費税率区分 "
				xSql = xSql & "  FROM "
				
				xSql = xSql & " (SELECT  "
				xSql = xSql & " M_企業食材.企業CD "
				if apintRecipePhase = P_CON_SHORI_MODE_MENU then
					xSql = xSql & " ,M_業態.業態CD "
				end if
				xSql = xSql & " ,M_企業食材.企業食材CD "
				xSql = xSql & " ,M_企業食材.企業食材名称 "
				xSql = xSql & " ,M_企業食材.大分類CD "
				xSql = xSql & " ,M_企業食材.中分類CD "
				xSql = xSql & " ,M_企業食材.調理単位CD "
				xSql = xSql & " ,M_企業食材.調理倍率 "
				xSql = xSql & " ,M_業者企業食材.業者食材CD "
				xSql = xSql & " ,M_業者企業食材.業者CD AS 仕入先CD "
				xSql = xSql & " ,M_業者企業食材.規格 "
				xSql = xSql & " ,CASE WHEN 半製品区分 = 1  "
				xSql = xSql & " THEN 半製品原価 ELSE "
				xSql = xSql & " CASE M_業者企業食材.店舗旧単価適用区分 "
				xSql = xSql & "           WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
				xSql = xSql & "           WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
				xSql = xSql & "                  ELSE M_業者企業食材.店舗旧売価 "
				xSql = xSql & "       END  "
				xSql = xSql & " END "
				xSql = xSql & " AS 旧売価 "
				xSql = xSql & " ,CASE WHEN 半製品区分 = 1 "
				xSql = xSql & " THEN 新半製品原価 ELSE  "
				xSql = xSql & " CASE M_業者企業食材.店舗新単価適用区分  "
				xSql = xSql & "           WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
				xSql = xSql & "           WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
				xSql = xSql & "                  ELSE M_業者企業食材.店舗新売価 "
				xSql = xSql & "       END  "
				xSql = xSql & " END "
				xSql = xSql & " AS 新売価 "
				xSql = xSql & " ,新単価開始日 "
				xSql = xSql & " ,新半製品開始日 "
				xSql = xSql & " ,半製品区分 "
				xSql = xSql & " ,CASE WHEN M_企業食材.半製品区分 = 1"
				xSql = xSql & "       THEN M_企業食材.半製品取扱終了日"
				xSql = xSql & "       ELSE M_業者企業食材.取扱終了日"
				xSql = xSql & "   END AS 取扱終了日"
				xSql = xSql & " ,CASE WHEN M_業者企業食材.新消費税区分開始日 <> '9999/99/99' THEN case when M_業者企業食材.新消費税区分開始日 <= ?"
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "  THEN M_業者企業食材.新消費税区分 ELSE M_業者企業食材.消費税区分 END ELSE M_業者企業食材.消費税区分 END AS 消費税区分 "
				xSql = xSql & " ,M_業者企業食材.消費税率区分"
				xSql = xSql & " FROM M_企業食材 "
				if apintRecipePhase = P_CON_SHORI_MODE_MENU then
					xSql = xSql & " LEFT JOIN M_業態 "
					xSql = xSql & " ON M_業態.企業CD = M_企業食材.企業CD "
				end if
				xSql = xSql & " LEFT JOIN M_業者企業食材 "
				xSql = xSql & " ON M_業者企業食材.企業CD = M_企業食材.企業CD "
				xSql = xSql & " AND M_業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				
				if apintRecipePhase = P_CON_SHORI_MODE_MENU then
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & "    (SELECT * FROM M_使用食材選択 WHERE 区分=0) WK_業態食材 "
					xSql = xSql & " ON M_企業食材.企業CD = WK_業態食材.企業CD "
					xSql = xSql & " AND M_業態.業態CD = WK_業態食材.KeyCD "
					xSql = xSql & " AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD "
					
					xSql = xSql & " WHERE WK_業態食材.企業CD IS NULL "
				else
				'レシピ設定する半製品を除く
					if apstrMenuCd <> "" then
						xSql = xSql & " WHERE M_企業食材.企業食材CD <> ?"
						Call xParameterList.AddVarchar(apstrMenuCd, 20)	'半製品食材CD
					end if
				end if
				
				xSql = xSql & " ) W_業態食材 "
				
				xSql = xSql & "   WHERE 企業CD= ? "
				Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
				if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU) then
					xSql = xSql & "   AND 業態CD= ? "
					Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
				end if
				
			else
			'■■■店舗メニュー■■■
				xSql = xSql & "  SELECT 企業CD,企業食材CD,大分類CD,中分類CD,調理単位CD,調理倍率,企業食材名称 "
				xSql = xSql & "  ,CASE WHEN 新単価開始日 > ? THEN 店舗旧売価 ELSE 店舗新売価 END 売価 "
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "  ,規格 "
				xSql = xSql & "  ,業者食材CD "
				xSql = xSql & "  ,仕入先CD "
				xSql = xSql & "  ,半製品区分 "
				xSql = xSql & "  ,取扱終了日"
				xSql = xSql & "  ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "   THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
				xSql = xSql & "  ,消費税率区分"
				xSql = xSql & "  FROM VM_店舗使用食材一覧 "

				if apintGyotaiTenpoTransitionFlg = 0 then
					xSql = xSql & " INNER JOIN MT_店舗選択表示 "
					xSql = xSql & " ON VM_店舗使用食材一覧.企業CD = MT_店舗選択表示.表示企業CD "
					xSql = xSql & " AND VM_店舗使用食材一覧.店舗CD = MT_店舗選択表示.表示店舗CD "
					xSql = xSql & " AND 表示店舗区分 = 0 "
					xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
					Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				end if
				xSql = xSql & "   WHERE 企業CD= ? "
				Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
				
				if apintGyotaiTenpoTransitionFlg = 1 then
					xSql = xSql & "   AND 店舗CD= ?"
				else
					xSql = xSql & "   AND MT_店舗選択表示.表示順 = ? "
				end if
				Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
				xSql = xSql & "   AND 開始日<= ?"
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "   AND 終了日> ?"
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "   AND 半製品区分 = 0"
				
				xSql = xSql & " UNION "
				xSql = xSql & "    SELECT DISTINCT "
				xSql = xSql & "       企業CD "
				xSql = xSql & "       , 企業食材CD "
				xSql = xSql & "       , 大分類CD "
				xSql = xSql & "       , 中分類CD "
				xSql = xSql & "       , 調理単位CD "
				xSql = xSql & "       , 調理倍率 "
				xSql = xSql & "       , 企業食材名称 "
				xSql = xSql & "       , CASE  "
				xSql = xSql & "         WHEN 新半製品開始日 > ?  "
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "         THEN 半製品原価  "
				xSql = xSql & "         ELSE 新半製品原価  "
				xSql = xSql & "         END 売価 "
				xSql = xSql & "       , 規格 "
				xSql = xSql & "       , 業者食材CD "
				xSql = xSql & "       , 0 AS 仕入先CD  "
				xSql = xSql & "       , 半製品区分 "
				xSql = xSql & "       , 半製品取扱終了日 AS 取扱終了日"
				xSql = xSql & "       ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "        THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
				xSql = xSql & "       , 消費税率区分"
				xSql = xSql & "     FROM "
				xSql = xSql & "       VM_店舗使用食材一覧 "
				if apintGyotaiTenpoTransitionFlg = 0 then
					xSql = xSql & " INNER JOIN MT_店舗選択表示 "
					xSql = xSql & " ON VM_店舗使用食材一覧.企業CD = MT_店舗選択表示.表示企業CD "
					xSql = xSql & " AND VM_店舗使用食材一覧.店舗CD = MT_店舗選択表示.表示店舗CD "
					xSql = xSql & " AND 表示店舗区分 = 0 "
					xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
					Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				end if
				xSql = xSql & "   WHERE 企業CD= ? "
				Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
				if apintGyotaiTenpoTransitionFlg = 1 then
					xSql = xSql & "   AND 店舗CD= ?"
				else
					xSql = xSql & "   AND MT_店舗選択表示.表示順 = ? "
				end if
				Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
				xSql = xSql & "   AND 半製品区分 = 1 "
				'レシピ設定する半製品を除く
				if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then
					if apstrMenuCd <> "" then
						xSql = xSql & " AND 企業食材CD <> ?"
						Call xParameterList.AddVarchar(apstrMenuCd, 20)	'半製品食材CD
					end if
				end if
				
			end if
		case P_CON_SQL_PHASE_MULTI
		'◆◆◆複数業態or複数店舗用◆◆◆
				
			select case apintMeisaiPhase
				case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
				'業態/店舗の場合
						xSql = xSql & " SELECT "
						xSql = xSql & "    企業CD  "
						xSql = xSql & "    , 企業食材CD  "
						xSql = xSql & "    , 企業食材名称  "
						xSql = xSql & "    , 大分類CD  "
						xSql = xSql & "    , 中分類CD  "
						xSql = xSql & "    , 調理単位CD  "
						xSql = xSql & "    , 調理倍率  "
			'			xSql = xSql & "    , 業者食材CD  "
						xSql = xSql & "    , 仕入先CD "
						xSql = xSql & "    , 規格  "
						xSql = xSql & "    , SUM(業態店舗食材数) AS SUM_業態店舗食材数 "
						xSql = xSql & "    , 取扱終了日  "
						xSql = xSql & "    , 消費税区分  "
						xSql = xSql & "    , 消費税率区分  "
						xSql = xSql & "   "
						xSql = xSql & " FROM "
						xSql = xSql & " ( "
						
						if xGyotaiSelectNoFlg = 0 then
						'業態食材
							xSql = xSql & afGetGyotaiSyokuzaiDataSQL(xParameterList ,xGyotaiList)
						
						end if
				
						if xGyotaiSelectNoFlg = 0 and xTenpoSelectNoFlg = 0 then
							xSql = xSql & " UNION ALL "
						end if
				
						if xTenpoSelectNoFlg = 0 then
							'店舗食材
								xSql = xSql & afGetTenpoSyokuzaiDataSQL(xParameterList ,xTenpoList)
						end if
					
						xSql = xSql & " ) AS W_業態店舗食材 "

						xSql = xSql & " GROUP BY "
						xSql = xSql & "    企業CD  "
						xSql = xSql & "    , 企業食材CD  "
						xSql = xSql & "    , 企業食材名称  "
						xSql = xSql & "    , 大分類CD  "
						xSql = xSql & "    , 中分類CD  "
						xSql = xSql & "    , 調理単位CD  "
						xSql = xSql & "    , 調理倍率  "
			'			xSql = xSql & "    , 業者食材CD  "
						xSql = xSql & "    , 仕入先CD  "
						xSql = xSql & "    , 規格  "
						xSql = xSql & "    , 取扱終了日  "
						xSql = xSql & "    , 消費税区分  "
						xSql = xSql & "    , 消費税率区分  "
				
				case P_CON_SHORI_MODE_MEISAIPHASE_MULTI 
				'業態ﾒﾆｭｰ or 店舗ﾒﾆｭｰ 複数選択時
					if apMenuSiyoFlg = P_CON_GYOTAIMENU then
					'業態ﾒﾆｭｰの場合
						xSql = xSql & afGetGyotaiSyokuzaiDataSQL(xParameterList ,xGyotaiList)
					else
					'店舗ﾒﾆｭｰの場合
						xSql = xSql & afGetTenpoSyokuzaiDataSQL(xParameterList ,xTenpoList)
					end if
				
			end select
		'◆◆◆初期画面用◆◆◆
		case else
				xSql = xSql & " select 企業CD,企業食材CD,企業食材名称,調理単位CD,半製品区分,調理倍率,大分類CD,中分類CD,仕入先CD  "
				xSql = xSql & "      , MAX(CASE WHEN 半製品区分 = 1 THEN 半製品取扱終了日 ELSE 取扱終了日 END) AS 取扱終了日 "
				xSql = xSql & " from VM_店舗使用食材 "
				xSql = xSql & " where 企業CD= ? "
				Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
				xSql = xSql & " group by 企業CD,企業食材CD,企業食材名称,調理単位CD,半製品区分,調理倍率,大分類CD,中分類CD,仕入先CD  "
	end select
	xSql = xSql & "  ) WK_企業食材 "		
	
	xSql = xSql & " LEFT JOIN M_単位 "
	xSql = xSql & " ON WK_企業食材.調理単位CD = M_単位.単位CD "
	
	select case xSqlPhase 
		case P_CON_SQL_PHASE_TANITU
		'◆◆◆単一業態or単一店舗用◆◆◆
			xSql = xSql & " LEFT JOIN M_ｶﾛﾘｰ "
			xSql = xSql & " ON WK_企業食材.企業CD=M_ｶﾛﾘｰ.企業CD "
			xSql = xSql & " AND WK_企業食材.企業食材CD=M_ｶﾛﾘｰ.企業食材CD "
			xSql = xSql & " AND IsNull(WK_企業食材.業者食材CD,'')=M_ｶﾛﾘｰ.業者食材CD "
			xSql = xSql & " AND IsNull(WK_企業食材.仕入先CD,0)=M_ｶﾛﾘｰ.業者CD "
			xSql = xSql & " LEFT JOIN M_企業仕入先 "
			xSql = xSql & " ON WK_企業食材.企業CD = M_企業仕入先.企業CD "
			xSql = xSql & " AND WK_企業食材.仕入先CD = M_企業仕入先.仕入先CD "
		case P_CON_SQL_PHASE_MULTI
		'◆◆◆複数業態or複数店舗用◆◆◆
			xSql = xSql & " LEFT JOIN M_企業仕入先 "
			xSql = xSql & " ON WK_企業食材.企業CD = M_企業仕入先.企業CD "
			xSql = xSql & " AND WK_企業食材.仕入先CD = M_企業仕入先.仕入先CD "
			
	'		select case apintMeisaiPhase
	'			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
					xSql = xSql & " LEFT JOIN M_企業食材 "
					xSql = xSql & " ON WK_企業食材.企業CD = M_企業食材.企業CD "
					xSql = xSql & " AND WK_企業食材.企業食材CD = M_企業食材.企業食材CD "
					xSql = xSql & " LEFT JOIN M_業者企業食材 "
					xSql = xSql & " ON WK_企業食材.企業CD = M_業者企業食材.企業CD "
					xSql = xSql & " AND WK_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
					xSql = xSql & " AND M_業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
					Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	'		end select
	    case else
			xSql = xSql & " LEFT JOIN M_企業仕入先 "
			xSql = xSql & "        ON WK_企業食材.企業CD   = M_企業仕入先.企業CD "
			xSql = xSql & "       AND WK_企業食材.仕入先CD = M_企業仕入先.仕入先CD "	    
	end select
	
	select case xSqlPhase
	case P_CON_SQL_PHASE_MULTI
	    xSql = xSql & "WHERE ((M_企業食材.半製品区分=0 AND NOT M_企業仕入先.仕入先CD IS NULL) OR M_企業食材.半製品区分=1)"
	case else
	    xSql = xSql & "WHERE ((WK_企業食材.半製品区分=0 AND NOT M_企業仕入先.仕入先CD IS NULL) OR WK_企業食材.半製品区分=1)"
	end select
	
	if (apintDefault_ShoriMode = P_CON_SYOKUZAI_POP_MODE_TANITU_SEARCH) or (apintDefault_ShoriMode = P_CON_SYOKUZAI_POP_MODE_SYOKUZAICHANGE_INITIAL) then
	'レシピ画面食材検索テキストの場合   初期検索画面で値指定後食材変更画面表示時
		xSql = xSql & " AND WK_企業食材.企業食材CD = ?"
		Call xParameterList.AddVarchar(apStrEditSyokuzaiCd, 20)	'食材CD
	else
		xSql = xSql & afSqlWhere(xParameterList)
	end if
	
	select case xSqlPhase 
		case P_CON_SQL_PHASE_TANITU
		'◆◆◆単一業態or単一店舗用◆◆◆
		case P_CON_SQL_PHASE_MULTI
		'◆◆◆複数業態or複数店舗用◆◆◆
			select case apintMeisaiPhase
				case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
					xSql = xSql & " AND SUM_業態店舗食材数 = "	& xJoinSu
			end select				
	
		'◆◆◆初期画面用◆◆◆
		case else
				xSql = xSql & " GROUP BY  "
				xSql = xSql & "  WK_企業食材.企業食材CD "
				xSql = xSql & " ,WK_企業食材.企業食材名称 "
				xSql = xSql & " ,単位名称 "
				xSql = xSql & " ,WK_企業食材.調理単位CD "
	end select
	
	xSql = xSql & " ORDER BY WK_企業食材.企業食材CD "
			
	
	if (apintDefault_ShoriMode = P_CON_SYOKUZAI_POP_MODE_TANITU_SEARCH) or (apintDefault_ShoriMode = P_CON_SYOKUZAI_POP_MODE_SYOKUZAICHANGE_INITIAL) then
	'レシピ画面食材検索テキストの場合   初期検索画面で値指定後食材変更画面表示時
		apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,xListCnt, xListTbl,"afGetSyokuzaiData(syokuzai_ajax_search.asp):Action1", apstrLogName, apblnConst_DebugMode)
	else
		apSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintHyojiKensu,aplngRecNum, xListCnt, xListTbl,"afGetSyokuzaiData(syokuzai_ajax_search.asp):Action2", apstrLogName, apblnConst_DebugMode)
	end if
	'タイムアウト時間を60に変更
    xParameterList.CommandTimeout = 60
	select case apSearchResult
	case SQL_NG
		Response.write("err")
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.write("data_none")
		Exit function
	case SQL_SUCCESS
	end select
		
	afGetSyokuzaiData = true
end function

function afSqlWhere(xParameterList)
'************************************************************************
'*	ファイル名	: Sub afSqlWhere
'*	版数		: 001
'*	機能概要	: 条件SQL作成
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xWhere
Dim xIdx
Dim xstrTemp
Dim xarrTemp

	on error resume next
	
	xWhere = " "
	
	'仕入先
	if clng(aplngShiireCd) <> 0 then
		xWhere = xWhere & " AND WK_企業食材.仕入先CD = ? "
		Call xParameterList.AddNumeric(aplngShiireCd, 8, 0)	'仕入先CD
	end if

	'大分類
	if cint(right(apstrDaibunruiCd,4)) <> 0 then
		xWhere = xWhere & " AND WK_企業食材.大分類CD = ? "
		Call xParameterList.AddNumeric(cint(right(apstrDaibunruiCd,4)), 4, 0)	'仕入先CD
	end if

	'中分類
	if cint(right(apstrChubunruiCd,4)) <> 0 then		
		xWhere = xWhere & " AND (WK_企業食材.大分類CD = ? AND WK_企業食材.中分類CD = ?)"
		Call xParameterList.AddNumeric(cint(left(right("00000000" & apstrChubunruiCd,8),4)), 4, 0)	'大分類CD
		Call xParameterList.AddNumeric(cint(right(apstrChubunruiCd,4)), 4, 0)	'中分類CD
	end if

	'食材ｺｰﾄﾞ指定
	select case apintSyokuzaiSearchCdSearchKbn
		case P_CON_SEARCH_KUBUN_CODE_SINGLE
		'値指定
			if apstrSyokuzaiSearchCdFrom <> "" then
				xWhere = xWhere & " AND WK_企業食材.企業食材CD = ?"
				Call xParameterList.AddVarchar(apstrSyokuzaiSearchCdFrom, 20)	'食材ｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_MULTI
		'複数指定
			if apstrSyokuzaiSearchCdMulti <> "" then
				Dim xMenuCodeMulti
				xMenuCodeMulti = split(apstrSyokuzaiSearchCdMulti,",")
				for xIdx = 0 to ubound(xMenuCodeMulti)
					if xIdx=0 then
						xWhere = xWhere & " AND WK_企業食材.企業食材CD in (?"
					else
						xWhere = xWhere & ",?"
					end if
					Call xParameterList.AddVarchar(trim(xMenuCodeMulti(xIdx)), 20)	'食材ｺｰﾄﾞMulti
				next
				xWhere = xWhere & ") "
			end if
		case P_CON_SEARCH_KUBUN_CODE_FORWARD
		'前方一致
			if apstrSyokuzaiSearchCdFrom <> "" then
				xWhere = xWhere & " AND WK_企業食材.企業食材CD like ?"
				Call xParameterList.AddVarchar(apstrSyokuzaiSearchCdFrom & "%", 20)	'食材ｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_RANGE
		'範囲指定
			if apstrSyokuzaiSearchCdFrom <> "" and apstrSyokuzaiSearchCdTo <> "" then
				xWhere = xWhere & " AND WK_企業食材.企業食材CD between ? and ?"
				Call xParameterList.AddVarchar(apstrSyokuzaiSearchCdFrom, 20)	'食材ｺｰﾄﾞFrom
				Call xParameterList.AddVarchar(apstrSyokuzaiSearchCdTo, 20)		'食材ｺｰﾄﾞTo
			else
				if apstrSyokuzaiSearchCdFrom <> "" then
					xWhere = xWhere & " AND WK_企業食材.企業食材CD >= ? "
					Call xParameterList.AddVarchar(apstrSyokuzaiSearchCdFrom, 20)		'食材ｺｰﾄﾞFrom
				else
					if apstrSyokuzaiSearchCdTo <> "" then
						xWhere = xWhere & " AND WK_企業食材.企業食材CD <= ? "
						Call xParameterList.AddVarchar(apstrSyokuzaiSearchCdTo, 20)		'食材ｺｰﾄﾞTo
					end if
				end if
			end if
	end select

	'食材名称指定
	if apstrSyokuzaiSearchNm <> "" then
		xWhere = xWhere & " AND ("
		xstrTemp = Replace(apstrSyokuzaiSearchNm, "　", " ")
		xarrTemp = Split(xstrTemp, " ")
		For xIdx = 0 To UBound(xarrTemp)
			Select Case apintSyokuzaiSearchNameSearchKbn
				Case P_CON_SEARCH_KUBUN_TEXT_AND
					If xIdx <> 0 Then
						xWhere = xWhere & " AND "
					End If
					xWhere = xWhere & "WK_企業食材.企業食材名称 Like '%" & xarrTemp(xIdx) & "%'"
				Case P_CON_SEARCH_KUBUN_TEXT_OR
					If xIdx <> 0 Then
						xWhere = xWhere & " OR "
					End If
					xWhere = xWhere & "WK_企業食材.企業食材名称 Like '%" & xarrTemp(xIdx) & "%'"
				Case P_CON_SEARCH_KUBUN_TEXT_NONE
					If xIdx <> 0 Then
						xWhere = xWhere & " AND "
					End If
					xWhere = xWhere & "WK_企業食材.企業食材名称 Not Like '%" & xarrTemp(xIdx) & "%'"
			End Select
		Next
		xWhere = xWhere & "     )"
	end if
	
	'取扱食材
	If apintSyokuzaiSearchHandling = P_CON_SEARCH_KUBUN_HANDLING_ON Then
		xWhere = xWhere & " AND WK_企業食材.取扱終了日 >= '" & apStrTaisyoBi & "'"
	End If
	If apintSyokuzaiSearchHandling = P_CON_SEARCH_KUBUN_HANDLING_OFF Then
		xWhere = xWhere & " AND WK_企業食材.取扱終了日 < '" & apStrTaisyoBi & "'"
	End If
	
	afSqlWhere = xWhere

end function


function afGetWkGyotaiTenpoExistsData(xPhase)
'************************************************************************
'*	ファイル名	: Sub afGetWkGyotaiTenpoExistsData
'*	版数		: 001
'*	機能概要	: 業態/店舗画面用ワークデータ取得
'*	備考		: xPhase 0 業態  1 店舗
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afGetWkGyotaiTenpoExistsData = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = "SELECT TOP 1 * "
	xSql = xSql & " FROM WTM_ﾚｼﾋﾟ業態店舗明細 "
	xSql = xSql & " WHERE SESSIONID = ?"	
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & " AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
	xSql = xSql & " AND 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD	
	xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
	if xPhase = 0 then
		xSql = xSql & " AND 店舗CD = 0"
	else
		xSql = xSql & " AND 店舗CD <> 0"
	end if
	
	xSql = xSql & " ORDER BY 企業CD,業態CD,店舗CD "

    apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,xListCnt, xListTbl,"afGetWkGyotaiTenpoExistsData(syokuzai_ajax_search.asp):", apstrLogName, apblnConst_DebugMode)
	
	select case apSearchResult
	case SQL_NG
		Response.Write("err")
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_SUCCESS
	end select
		
	afGetWkGyotaiTenpoExistsData = true
end function


function afGetGyotaiSyokuzaiDataSQL(xParameterList,xGyotaiList)
'************************************************************************
'*	ファイル名	: Sub afGetGyotaiSyokuzaiDataSQL
'*	版数		: 001
'*	機能概要	: 業態食材情報SQL
'*	備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*          　　: Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'*          　　: Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xJoinSql
Dim xIdx
	
	'SQL文	
	xJoinSql = "  "
	xJoinSql = xJoinSql & " SELECT  "
	xJoinSql = xJoinSql & "   W_業態食材情報TBL.企業CD "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.企業食材CD "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.企業食材名称 "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.大分類CD "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.中分類CD "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.調理単位CD "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.調理倍率 "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.仕入先CD "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.規格 "
	xJoinSql = xJoinSql & "   , 1 AS 業態店舗食材数 "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.取扱終了日 "
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.消費税区分"
	xJoinSql = xJoinSql & "   , W_業態食材情報TBL.消費税率区分"
	xJoinSql = xJoinSql & " FROM  "
	xJoinSql = xJoinSql & " ( "
	'食材情報
	
	'食材情報(半製品区分=0)
	xJoinSql = xJoinSql & " SELECT "
	xJoinSql = xJoinSql & "   M_企業食材.企業CD "
	xJoinSql = xJoinSql & "   , M_企業食材.企業食材CD "
	xJoinSql = xJoinSql & "   , M_企業食材.企業食材名称 "
	xJoinSql = xJoinSql & "   , M_企業食材.大分類CD "
	xJoinSql = xJoinSql & "   , M_企業食材.中分類CD "
	xJoinSql = xJoinSql & "   , M_企業食材.調理単位CD "
	xJoinSql = xJoinSql & "   , M_企業食材.調理倍率 "
	xJoinSql = xJoinSql & "   , M_業者企業食材.業者CD AS 仕入先CD "
	xJoinSql = xJoinSql & "   , M_業者企業食材.規格 "
	xJoinSql = xJoinSql & "   , M_業者企業食材.取扱終了日"
	xJoinSql = xJoinSql & "   ,CASE WHEN M_業者企業食材.新消費税区分開始日 <> '9999/99/99' THEN case when M_業者企業食材.新消費税区分開始日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xJoinSql = xJoinSql & "    THEN M_業者企業食材.新消費税区分 ELSE M_業者企業食材.消費税区分 END ELSE M_業者企業食材.消費税区分 END AS 消費税区分 "
	xJoinSql = xJoinSql & "   , M_業者企業食材.消費税率区分"
	xJoinSql = xJoinSql & " FROM "
	xJoinSql = xJoinSql & "   M_業態  "
	xJoinSql = xJoinSql & "   LEFT JOIN M_企業食材  "
	xJoinSql = xJoinSql & "     ON M_業態.企業CD = M_企業食材.企業CD  "
	xJoinSql = xJoinSql & " 	 "
	xJoinSql = xJoinSql & "   LEFT JOIN M_業者企業食材  "
	xJoinSql = xJoinSql & "     ON M_業者企業食材.企業CD = M_企業食材.企業CD  "
	xJoinSql = xJoinSql & "     AND M_業者企業食材.食材ID = (  "
	xJoinSql = xJoinSql & "       CASE  "
	xJoinSql = xJoinSql & "         WHEN 新仕入先開始日 >= ?  "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & "         THEN 旧食材ID  "
	xJoinSql = xJoinSql & "         ELSE 新食材ID  "
	xJoinSql = xJoinSql & "         END "
	xJoinSql = xJoinSql & "     ) "
	xJoinSql = xJoinSql & "  INNER JOIN M_企業仕入先 "
	xJoinSql = xJoinSql & "     ON      M_業者企業食材.企業CD = M_企業仕入先.企業CD"
	xJoinSql = xJoinSql & "    AND      M_業者企業食材.業者CD = M_企業仕入先.仕入先CD"
	xJoinSql = xJoinSql & " 	WHERE M_企業食材.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xJoinSql = xJoinSql & " 	AND M_企業食材.半製品区分 = 0 "

	xJoinSql = xJoinSql & " UNION "
	
	'半製品食材情報(半製品区分=1)
	xJoinSql = xJoinSql & " SELECT DISTINCT "
	xJoinSql = xJoinSql & " 	企業CD "
	xJoinSql = xJoinSql & " 	, 企業食材CD "
	xJoinSql = xJoinSql & " 	, 企業食材名称 "
	xJoinSql = xJoinSql & " 	, 大分類CD "
	xJoinSql = xJoinSql & " 	, 中分類CD "
	xJoinSql = xJoinSql & " 	, 調理単位CD "
	xJoinSql = xJoinSql & " 	, 調理倍率 "
	xJoinSql = xJoinSql & "   	, 0 AS 仕入先CD "
	xJoinSql = xJoinSql & "   	, '' AS 規格 "
	xJoinSql = xJoinSql & "     , 半製品取扱終了日 AS 取扱終了日"
	xJoinSql = xJoinSql & "     ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xJoinSql = xJoinSql & "      THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
	xJoinSql = xJoinSql & "     , VM_店舗使用食材一覧.消費税率区分"
	xJoinSql = xJoinSql & " 	FROM "
	xJoinSql = xJoinSql & " 	VM_店舗使用食材一覧  "
	xJoinSql = xJoinSql & " 	WHERE "
	xJoinSql = xJoinSql & " 	企業CD = ?  "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xJoinSql = xJoinSql & " 	AND 半製品区分 = 1 "
		
	
	xJoinSql = xJoinSql & " ) AS W_業態食材情報TBL "
	xJoinSql = xJoinSql & " LEFT JOIN "
	xJoinSql = xJoinSql & " ( "
	xJoinSql = xJoinSql & " SELECT "
	xJoinSql = xJoinSql & "   M_企業食材.企業CD "
	xJoinSql = xJoinSql & "   , COUNT(M_業態.業態CD) AS 業態数 "
	xJoinSql = xJoinSql & "   , M_企業食材.企業食材CD "
	xJoinSql = xJoinSql & " FROM "
	xJoinSql = xJoinSql & "   M_業態  "
	xJoinSql = xJoinSql & " LEFT JOIN M_企業食材  "
	xJoinSql = xJoinSql & " ON M_業態.企業CD = M_企業食材.企業CD  "
	xJoinSql = xJoinSql & " 	 "
	xJoinSql = xJoinSql & " LEFT JOIN M_業者企業食材  "
	xJoinSql = xJoinSql & " ON M_業者企業食材.企業CD = M_企業食材.企業CD  "
	xJoinSql = xJoinSql & " AND M_業者企業食材.食材ID = (  "
	xJoinSql = xJoinSql & "       CASE  "
	xJoinSql = xJoinSql & "         WHEN 新仕入先開始日 >= ?  "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & "         THEN 旧食材ID  "
	xJoinSql = xJoinSql & "         ELSE 新食材ID  "
	xJoinSql = xJoinSql & "         END "
	xJoinSql = xJoinSql & "     )  "
	xJoinSql = xJoinSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分 = 0) WK_業態食材  "
	xJoinSql = xJoinSql & " ON M_企業食材.企業CD = WK_業態食材.企業CD  "
	xJoinSql = xJoinSql & " AND M_業態.業態CD = WK_業態食材.KeyCD "
	xJoinSql = xJoinSql & " AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD "
	xJoinSql = xJoinSql & " 	 "
	xJoinSql = xJoinSql & " WHERE M_業態.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xJoinSql = xJoinSql & " AND WK_業態食材.企業CD IS NULL "
	
	select case apintMeisaiPhase
		case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			xJoinSql = xJoinSql & " AND EXISTS "
			xJoinSql = xJoinSql & " (SELECT *  "
			xJoinSql = xJoinSql & " FROM  WTM_ﾚｼﾋﾟ業態店舗明細  "
			xJoinSql = xJoinSql & "   WHERE SESSIONID = ? "
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xJoinSql = xJoinSql & "   AND 作成日時 = ?"	
			Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
			xJoinSql = xJoinSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_業態.企業CD "
			xJoinSql = xJoinSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = M_業態.業態CD "
			xJoinSql = xJoinSql & " AND 店舗CD = 0 "
			xJoinSql = xJoinSql & " AND 更新対象ﾌﾗｸﾞ = 1  "
			xJoinSql = xJoinSql & " ) "
		
		case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			if request("hidSelGyotaiList") <> "" then
				if xGyotaiList(0) <> 0 then
					for xIdx = 0 to ubound(xGyotaiList)
						if xIdx=0 then
							xJoinSql = xJoinSql & "   AND 業態CD in (?"
							Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
						else
							xJoinSql = xJoinSql & ",?"
							Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
						end if
					next
					xJoinSql = xJoinSql & ") "
				end if
			end if
	end select
	
	xJoinSql = xJoinSql & " GROUP BY  "
	xJoinSql = xJoinSql & "   M_企業食材.企業CD "
	xJoinSql = xJoinSql & "   , M_企業食材.企業食材CD "
	xJoinSql = xJoinSql & " ) AS W_業態食材数 "
	xJoinSql = xJoinSql & " ON W_業態食材情報TBL.企業CD = W_業態食材数.企業CD "
	xJoinSql = xJoinSql & " AND W_業態食材情報TBL.企業食材CD = W_業態食材数.企業食材CD "
	xJoinSql = xJoinSql & "  "
	xJoinSql = xJoinSql & " LEFT JOIN  "
	xJoinSql = xJoinSql & " ( "
	xJoinSql = xJoinSql & " SELECT 企業CD "
	xJoinSql = xJoinSql & " ,COUNT(業態CD) AS 業態数 "
	xJoinSql = xJoinSql & " FROM M_業態 "
	
	select case apintMeisaiPhase
		case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			xJoinSql = xJoinSql & " WHERE EXISTS "
			xJoinSql = xJoinSql & " (SELECT *  "
			xJoinSql = xJoinSql & " FROM  WTM_ﾚｼﾋﾟ業態店舗明細  "
			xJoinSql = xJoinSql & "   WHERE SESSIONID = ? "
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xJoinSql = xJoinSql & "   AND 作成日時 = ?"	
			Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
			xJoinSql = xJoinSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_業態.企業CD "
			xJoinSql = xJoinSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = M_業態.業態CD "
			xJoinSql = xJoinSql & " AND 店舗CD = 0 "
			xJoinSql = xJoinSql & " AND 更新対象ﾌﾗｸﾞ = 1  "
			xJoinSql = xJoinSql & " ) "
			
		case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			if request("hidSelGyotaiList") <> "" then
				if xGyotaiList(0) <> 0 then
					for xIdx = 0 to ubound(xGyotaiList)
						if xIdx=0 then
							xJoinSql = xJoinSql & "   WHERE M_業態.業態CD in (?"
							Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
						else
							xJoinSql = xJoinSql & ",?"
							Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
						end if
					next
					xJoinSql = xJoinSql & ") "
				end if
			end if
	end select
	xJoinSql = xJoinSql & " GROUP BY  "
	xJoinSql = xJoinSql & " 企業CD "
	xJoinSql = xJoinSql & " ) AS W_業態数 "
	xJoinSql = xJoinSql & " ON W_業態食材情報TBL.企業CD = W_業態数.企業CD "
	xJoinSql = xJoinSql & " AND W_業態食材数.業態数 =  W_業態数.業態数 "
	
	xJoinSql = xJoinSql & " WHERE W_業態食材数.企業CD IS NOT NULL "
	
	select case apintMeisaiPhase
		case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			xJoinSql = xJoinSql & " AND W_業態食材数.業態数 = W_業態数.業態数 "
	end select
	
	afGetGyotaiSyokuzaiDataSQL = xJoinSql
	
	
end function


function afGetTenpoSyokuzaiDataSQL(xParameterList,xTenpoList)
'************************************************************************
'*	ファイル名	: Sub afGetTenpoSyokuzaiDataSQL
'*	版数		: 001
'*	機能概要	: 店舗食材情報SQL
'*	備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'*              : Rev 15.5.7   複数店舗指定での食材指定変更食材検索部の不具合修正 by tamura
'************************************************************************
Dim xJoinSql	
Dim xIdx
	
	'SQL文	
	xJoinSql = "  "
	xJoinSql = xJoinSql & "      SELECT "
	xJoinSql = xJoinSql & " 		W_店舗食材情報TBL.企業CD "
	xJoinSql = xJoinSql & "       , W_店舗食材情報TBL.企業食材CD "
	xJoinSql = xJoinSql & "       , W_店舗食材情報TBL.企業食材名称 "
	xJoinSql = xJoinSql & "       , W_店舗食材情報TBL.大分類CD "
	xJoinSql = xJoinSql & "       , W_店舗食材情報TBL.中分類CD "
	xJoinSql = xJoinSql & "       , W_店舗食材情報TBL.調理単位CD "
	xJoinSql = xJoinSql & "       , W_店舗食材情報TBL.調理倍率 "
	xJoinSql = xJoinSql & " 	  , W_店舗食材情報TBL.仕入先CD "
	xJoinSql = xJoinSql & "       , W_店舗食材情報TBL.規格  "
	xJoinSql = xJoinSql & " 	  , 1 AS 業態店舗食材数 "
	xJoinSql = xJoinSql & " 	  , W_店舗食材情報TBL.取扱終了日 "
	xJoinSql = xJoinSql & " 	  , W_店舗食材情報TBL.消費税区分 "
	xJoinSql = xJoinSql & " 	  , W_店舗食材情報TBL.消費税率区分 "
	xJoinSql = xJoinSql & "     FROM "
	xJoinSql = xJoinSql & "       (SELECT "
	xJoinSql = xJoinSql & " 			VM_店舗使用食材一覧.企業CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材名称 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.大分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.中分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理単位CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理倍率 "
	xJoinSql = xJoinSql & " 		  , VM_店舗使用食材一覧.仕入先CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.規格  "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.取扱終了日  "
	xJoinSql = xJoinSql & "           ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xJoinSql = xJoinSql & "            THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.消費税率区分 "
	xJoinSql = xJoinSql & " 	  FROM VM_店舗使用食材一覧_2018 VM_店舗使用食材一覧 WITH(NOLOCK) "
	xJoinSql = xJoinSql & "  INNER JOIN M_企業仕入先 WITH(NOLOCK) "
	xJoinSql = xJoinSql & "     ON      VM_店舗使用食材一覧.企業CD = M_企業仕入先.企業CD"
	xJoinSql = xJoinSql & "    AND      VM_店舗使用食材一覧.仕入先CD = M_企業仕入先.仕入先CD"
	xJoinSql = xJoinSql & " 	  WHERE VM_店舗使用食材一覧.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xJoinSql = xJoinSql & " 		AND 開始日 <= ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 		AND 終了日 > ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 	  AND 半製品区分 = 0   "
	xJoinSql = xJoinSql & " 	UNION "
	xJoinSql = xJoinSql & " 		SELECT DISTINCT "
	xJoinSql = xJoinSql & " 			VM_店舗使用食材一覧.企業CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材名称 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.大分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.中分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理単位CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理倍率 "
	xJoinSql = xJoinSql & " 		  , 0 AS 仕入先CD	 "
	xJoinSql = xJoinSql & " 	      , ISNULL(VM_店舗使用食材一覧.規格,'') AS 規格  "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.半製品取扱終了日 AS 取扱終了日 "
	xJoinSql = xJoinSql & "           ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xJoinSql = xJoinSql & "            THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.消費税率区分 "
	xJoinSql = xJoinSql & " 	  FROM VM_店舗使用食材一覧_2018 VM_店舗使用食材一覧 WITH(NOLOCK) "
	xJoinSql = xJoinSql & " 	  WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xJoinSql = xJoinSql & " 		AND 開始日 <= ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 		AND 終了日 > ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 	  AND 半製品区分 = 1   "
	xJoinSql = xJoinSql & " 	   "
	xJoinSql = xJoinSql & " 	) AS W_店舗食材情報TBL "
	xJoinSql = xJoinSql & "       LEFT JOIN (  "
	xJoinSql = xJoinSql & "         SELECT "
	xJoinSql = xJoinSql & "           企業CD "
	xJoinSql = xJoinSql & "           , COUNT(店舗CD) AS 店舗数 "
	xJoinSql = xJoinSql & "           , 企業食材CD  "
	xJoinSql = xJoinSql & "         FROM  "
	xJoinSql = xJoinSql & " 		( "
	xJoinSql = xJoinSql & " SELECT "
	xJoinSql = xJoinSql & " 			VM_店舗使用食材一覧.企業CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.業態CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.店舗CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材名称 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.大分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.中分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理単位CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理倍率 "
	xJoinSql = xJoinSql & " 		  , 0 AS 仕入先CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.規格  "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.取扱終了日 "
	xJoinSql = xJoinSql & "           ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xJoinSql = xJoinSql & "            THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.消費税率区分 "
	xJoinSql = xJoinSql & " 	  FROM VM_店舗使用食材一覧_2018 VM_店舗使用食材一覧 WITH(NOLOCK) "
	xJoinSql = xJoinSql & "  INNER JOIN M_企業仕入先 WITH(NOLOCK) "
	xJoinSql = xJoinSql & "     ON      VM_店舗使用食材一覧.企業CD   = M_企業仕入先.企業CD"
	xJoinSql = xJoinSql & "    AND      VM_店舗使用食材一覧.仕入先CD = M_企業仕入先.仕入先CD"
	xJoinSql = xJoinSql & " 	  WHERE VM_店舗使用食材一覧.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xJoinSql = xJoinSql & " 		AND 開始日 <= ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 		AND 終了日 > ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 	  AND 半製品区分 = 0   "
	xJoinSql = xJoinSql & " 	UNION "
	xJoinSql = xJoinSql & " 		SELECT DISTINCT "
	xJoinSql = xJoinSql & " 			VM_店舗使用食材一覧.企業CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.業態CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.店舗CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.企業食材名称 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.大分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.中分類CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理単位CD "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.調理倍率 "
	xJoinSql = xJoinSql & " 		  , 0 AS 仕入先CD "
	xJoinSql = xJoinSql & " 	      , ISNULL(VM_店舗使用食材一覧.規格 ,'') AS 規格 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.半製品取扱終了日 AS 取扱終了日 "
	xJoinSql = xJoinSql & "           ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xJoinSql = xJoinSql & "            THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
	xJoinSql = xJoinSql & " 	      , VM_店舗使用食材一覧.消費税率区分 "
	xJoinSql = xJoinSql & " 	  FROM VM_店舗使用食材一覧_2018 VM_店舗使用食材一覧  WITH(NOLOCK) "
	xJoinSql = xJoinSql & " 	  WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xJoinSql = xJoinSql & " 		AND 開始日 <= ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 		AND 終了日 > ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)			'対象日
	xJoinSql = xJoinSql & " 	  AND 半製品区分 = 1   "
	xJoinSql = xJoinSql & " 	   "
	xJoinSql = xJoinSql & " 		) "
	xJoinSql = xJoinSql & " 		VM_店舗使用食材一覧 "
	if apintGyotaiTenpoTransitionFlg = 0 then
		xJoinSql = xJoinSql & " INNER JOIN MT_店舗選択表示 WITH(NOLOCK) "
		xJoinSql = xJoinSql & " ON VM_店舗使用食材一覧.企業CD = MT_店舗選択表示.表示企業CD "
		xJoinSql = xJoinSql & " AND VM_店舗使用食材一覧.店舗CD = MT_店舗選択表示.表示店舗CD "
		xJoinSql = xJoinSql & " AND 表示店舗区分 = 0 "
		xJoinSql = xJoinSql & " AND MT_店舗選択表示.表示切替日 >= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	end if
	xJoinSql = xJoinSql & " 		WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	
	select case apintMeisaiPhase
		case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			xJoinSql = xJoinSql & " 		AND EXISTS  "
			xJoinSql = xJoinSql & "           (SELECT "
			xJoinSql = xJoinSql & " 	          *  "
			xJoinSql = xJoinSql & " 	        FROM "
			xJoinSql = xJoinSql & " 	          WTM_ﾚｼﾋﾟ業態店舗明細  "
			xJoinSql = xJoinSql & " 	        WHERE "
			xJoinSql = xJoinSql & " 	          SESSIONID = ?  "
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xJoinSql = xJoinSql & " 	          AND 作成日時 = ?  "
			Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
			xJoinSql = xJoinSql & " 	          AND 更新対象ﾌﾗｸﾞ = 1  "
			xJoinSql = xJoinSql & " 	          AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD <> 0  "
			xJoinSql = xJoinSql & " 	          AND WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = VM_店舗使用食材一覧.企業CD  "
			xJoinSql = xJoinSql & " 	          AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = VM_店舗使用食材一覧.業態CD  "
			xJoinSql = xJoinSql & " 	          AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = VM_店舗使用食材一覧.店舗CD "
			xJoinSql = xJoinSql & " 	      )  "
			
		case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			if request("hidSelTenpoList") <> "" then
				if xTenpoList(0) <> 0 then
					for xIdx = 0 to ubound(xTenpoList)
						if xIdx=0 then
							if apintGyotaiTenpoTransitionFlg = 1 then
								xJoinSql = xJoinSql & "   AND 店舗CD in (?"
							else
								xJoinSql = xJoinSql & "   AND MT_店舗選択表示.表示順 in (?"
							end if
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						else
							xJoinSql = xJoinSql & ",?"
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						end if
					next
					xJoinSql = xJoinSql & ") "
				end if
			end if
	end select
	
	xJoinSql = xJoinSql & "  "
	xJoinSql = xJoinSql & "             GROUP BY "
	xJoinSql = xJoinSql & "               VM_店舗使用食材一覧.企業CD "
	xJoinSql = xJoinSql & "               , VM_店舗使用食材一覧.企業食材CD "
	xJoinSql = xJoinSql & "       ) AS W_店舗食材数  "
	xJoinSql = xJoinSql & "         ON W_店舗食材情報TBL.企業CD = W_店舗食材数.企業CD  "
	xJoinSql = xJoinSql & "         AND W_店舗食材情報TBL.企業食材CD = W_店舗食材数.企業食材CD  "
	xJoinSql = xJoinSql & "       LEFT JOIN (  "
	xJoinSql = xJoinSql & "         SELECT "
	xJoinSql = xJoinSql & "           企業CD "
	xJoinSql = xJoinSql & "           , COUNT(店舗CD) AS 店舗数 "
	xJoinSql = xJoinSql & "         FROM "
	xJoinSql = xJoinSql & "           M_店舗 WITH(NOLOCK) "	
	xJoinSql = xJoinSql & "          INNER JOIN MT_店舗選択表示 WITH(NOLOCK) "
	xJoinSql = xJoinSql & "           ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD "
	xJoinSql = xJoinSql & "           AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD  "
	xJoinSql = xJoinSql & "           AND MT_店舗選択表示.表示店舗区分 = 0  "
	xJoinSql = xJoinSql & "           AND MT_店舗選択表示.表示切替日 >= ?  "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xJoinSql = xJoinSql & "         WHERE "
	xJoinSql = xJoinSql & "           企業CD = ?  "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	
	select case apintMeisaiPhase
		case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			xJoinSql = xJoinSql & "           AND EXISTS (  "
			xJoinSql = xJoinSql & "             SELECT "
			xJoinSql = xJoinSql & "               *  "
			xJoinSql = xJoinSql & "             FROM "
			xJoinSql = xJoinSql & "               WTM_ﾚｼﾋﾟ業態店舗明細  "
			xJoinSql = xJoinSql & "             WHERE "
			xJoinSql = xJoinSql & "               SESSIONID = ?  "
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xJoinSql = xJoinSql & "               AND 作成日時 = ?  "
			Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
			xJoinSql = xJoinSql & "               AND 更新対象ﾌﾗｸﾞ = 1  "
			xJoinSql = xJoinSql & "               AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD <> 0  "
			xJoinSql = xJoinSql & "               AND WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_店舗.企業CD  "
			xJoinSql = xJoinSql & "               AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = M_店舗.業態CD  "
			xJoinSql = xJoinSql & "               AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = M_店舗.店舗CD "
			xJoinSql = xJoinSql & "           )  "
			
		case P_CON_SHORI_MODE_MEISAIPHASE_MULTI			
			if request("hidSelTenpoList") <> "" then
				if xTenpoList(0) <> 0 then
					for xIdx = 0 to ubound(xTenpoList)
						if xIdx=0 then
							if apintGyotaiTenpoTransitionFlg = 1 then
								xJoinSql = xJoinSql & "   AND 店舗CD in (?"
							else
								xJoinSql = xJoinSql & "   AND MT_店舗選択表示.表示順 in (?"
							end if
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						else
							xJoinSql = xJoinSql & ",?"
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						end if
					next
					xJoinSql = xJoinSql & ") "
				end if
			end if
	end select
	
	xJoinSql = xJoinSql & "         GROUP BY "
	xJoinSql = xJoinSql & "           企業CD "
	xJoinSql = xJoinSql & "       ) AS W_店舗数 "
	xJoinSql = xJoinSql & "         ON W_店舗食材情報TBL.企業CD = W_店舗数.企業CD  "
	xJoinSql = xJoinSql & "         AND W_店舗食材数.店舗数 = W_店舗数.店舗数  "
	xJoinSql = xJoinSql & "          "
	xJoinSql = xJoinSql & " 	WHERE W_店舗食材数.企業CD IS NOT NULL  "
	
	select case apintMeisaiPhase
		case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			xJoinSql = xJoinSql & " AND W_店舗食材数.店舗数 = W_店舗数.店舗数 "
	end select
	
	afGetTenpoSyokuzaiDataSQL = xJoinSql
	
end function

function afGetBaikaSQL(xParameterList)
'************************************************************************
'*	ファイル名	: Sub afGetBaikaSQL
'*	版数		: 001
'*	機能概要	: 売価情報SQL
'*	備考		: 
'*  更新履歴    : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xSqlBaika

	'SQL文	
	xSqlBaika = "  "
	xSqlBaika = xSqlBaika & "   CASE WHEN 半製品区分 = 1 THEN "
	xSqlBaika = xSqlBaika & "    CASE WHEN 新半製品開始日 > ? THEN 半製品原価 ELSE 新半製品原価 END "	'半製品
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)
	xSqlBaika = xSqlBaika & "   ELSE CASE  "
	xSqlBaika = xSqlBaika & "     WHEN 新単価開始日 > ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)
	xSqlBaika = xSqlBaika & "     THEN CASE M_業者企業食材.店舗旧単価適用区分  "
	xSqlBaika = xSqlBaika & "       WHEN 0 THEN ROUND(  "
	xSqlBaika = xSqlBaika & "         M_業者企業食材.本部旧売価 * (1 + M_業者企業食材.店舗旧売価 / 100) * 100 "
	xSqlBaika = xSqlBaika & "         , 0 "
	xSqlBaika = xSqlBaika & "       ) / 100  "
	xSqlBaika = xSqlBaika & "       WHEN 1 THEN M_業者企業食材.店舗旧売価 + M_業者企業食材.本部旧売価  "
	xSqlBaika = xSqlBaika & "       ELSE M_業者企業食材.店舗旧売価  "
	xSqlBaika = xSqlBaika & "       END  "
	xSqlBaika = xSqlBaika & "     ELSE CASE M_業者企業食材.店舗新単価適用区分  "
	xSqlBaika = xSqlBaika & "       WHEN 0 THEN ROUND(  "
	xSqlBaika = xSqlBaika & "         M_業者企業食材.本部新売価 * (1 + M_業者企業食材.店舗新売価 / 100) * 100 "
	xSqlBaika = xSqlBaika & "         , 0 "
	xSqlBaika = xSqlBaika & "       ) / 100  "
	xSqlBaika = xSqlBaika & "       WHEN 1 THEN M_業者企業食材.店舗新売価 + M_業者企業食材.本部新売価  "
	xSqlBaika = xSqlBaika & "       ELSE M_業者企業食材.店舗新売価  "
	xSqlBaika = xSqlBaika & "       END  "
	xSqlBaika = xSqlBaika & "     END "
	xSqlBaika = xSqlBaika & "   END "

	afGetBaikaSQL = xSqlBaika

end function
%>
