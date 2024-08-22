<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf310/recipe_ajax_search_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: recipe_ajax_search.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: ★★★「Rev 17.1.11」よりレシピマスタでは『tmf310RecipeLayer_ajax.asp』を使用していますが★★★
'*      		: ★★★このﾌｧｲﾙは半製品生産入力(tgf410)で使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*          　　: Rev 14.10.17 共通ﾚｼﾋﾟを複写する場合、削除済み食材は省く by 西野
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
    Dim apstrMenuCd                     '引継ﾒﾆｭｰｺｰﾄﾞ
    Dim apintDefaultRecipeSetteiTani    '初期表示レシピ設定単位
    Dim apMenuSiyoFlg                   'ﾒﾆｭｰ使用ﾌﾗｸﾞ(0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮))
    Dim xMenuTbl()                      'ﾒﾆｭｰ情報
    Dim xCommonRecipeTbl()              '共通ﾚｼﾋﾟ情報
    Dim xCommonRecipeCnt                '共通ﾚｼﾋﾟ情報ｶｳﾝﾄ
    Dim xNewRecipeTbl()                 '新ﾚｼﾋﾟ情報
    Dim xNewRecipeCnt                   '新ﾚｼﾋﾟ情報ｶｳﾝﾄ
    Dim apSearchResult
    Dim apReferenceFlg                  '参照ﾌﾗｸﾞ 0:通常 1:参照のみ
    Dim apintActiveRecipeTani           '更新対象となるレシピ設定単位
    Dim apstrNewReserveDay              '新予約日（画面）
    Dim apstrSelGyotaiTenpoNm           '選択した業態 or 店舗 の名称
    Dim apintMenuUpdFlg                 'メニューマスタ更新フラグ (0:しない 1:する)
    Dim apintHanseihinRecipeTani        '半製品レシピ単位(0:企業 1:店舗)
    Dim apstrMasterKousinTime           'マスタ更新時間
    Dim apMenuGenkaKoshinFlg            'ﾒﾆｭｰ原価更新ﾌﾗｸﾞ (true or false)
    Dim aplngSeiTenpoCd                 '正店舗CD(表示順より求めた店舗CD)
    Dim apstrKaisibi                    '開始日 (新開始日チェック用)
    Dim apstrSyoryobi                   '終了日 (新開始日チェック用)
    Dim apintGyotaiTenpoTransitionFlg   '業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
    Dim apintZeiHyojiKbn                '税表示区分 1:税込 2:税抜
    Dim apNewStartDate                  '新開始日
    
    '■ﾒﾆｭｰ情報
    Const P_CON_MENU_MEISYO = 0         'ﾒﾆｭｰ名称
    Const P_CON_MENU_BAIKA = 1          '売価
    Const P_CON_MENU_GENKA = 2          '原価
    Const P_CON_MENU_GENKARITU = 3      '原価率
    Const P_CON_MENU_NEW_YOYAKUBI = 4   '新予約日
    Const P_CON_MENU_NEW_MEISYO = 5     '新ﾒﾆｭｰ名称
    Const P_CON_MENU_NEW_BAIKA = 6      '新売価
    Const P_CON_MENU_NEW_GENKA = 7      '新原価
    Const P_CON_MENU_NEW_GENKARITU = 8  '新原価率
    Const P_CON_MENU_TANKATANI = 9      '単価単位 (半製品 在庫管理単位)
    Const P_CON_MENU_YOYAKUBI = 10      '予約日   (半製品 開始日)
    Const P_CON_MENU_SYURYOBI = 11      '終了日   
    
    '■半製品情報
    Const P_CON_HANSEIHIN_MEISYO = 0                '食材名称
    Const P_CON_HANSEIHIN_GENKA = 1                 '半製品原価
    Const P_CON_HANSEIHIN_NEW_KAISIBI = 2           '新半製品開始日
    Const P_CON_HANSEIHIN_NEW_GENKA = 3             '新半製品原価
    Const P_CON_HANSEIHIN_ZAIKOKANRITANI = 4        '在庫管理単位(単価単位)
    
    '■ﾚｼﾋﾟ情報
    Const P_CON_RECIPE_SYOKUZAICD = 0           '食材CD
    Const P_CON_RECIPE_SYOKUZAINM = 1           '食材名称
    Const P_CON_RECIPE_RECIPEKBN = 2            'ﾚｼﾋﾟ区分
    Const P_CON_RECIPE_NEWOLDKBN = 3            '新旧区分
    Const P_CON_RECIPE_KIKAKU = 4               '規格
    Const P_CON_RECIPE_SIYOSURYO = 5            '使用数量
    Const P_CON_RECIPE_TANINM = 6               '単位名称
    Const P_CON_RECIPE_CALORIE = 7              'ｶﾛﾘｰ
    Const P_CON_RECIPE_TANKA = 8                '単価
    Const P_CON_RECIPE_HATTYUCNTLKBN = 9        '発注制御区分
    Const P_CON_RECIPE_TOROKURYO = 10           'レシピ登録量
    Const P_CON_RECIPE_TENPOMISYOKUZAIFLG = 11  '店舗未設定食材ﾌﾗｸﾞ (0:設定済、1:未設定)
    Const P_CON_RECIPE_SYOKUZAIDELFLG = 12      '食材削除ﾌﾗｸﾞ       (0:通常食材、1:削除済)
	
    call asMain
	
	
Sub asMain
'************************************************************************
'*	ファイル名	: Sub asMain
'*	版数		: 001
'*	機能概要	: レシピ設定画面 メイン処理
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
On Error Resume Next
	
	'POSTされた値を取得
	call asRequestSet
	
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
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	select case apintPhase
		case P_CON_SHORI_MODE_RECIPE_SETTEI
		'■初期表示
			if not((apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO)) then
				'選択業態/店舗名称取得
				if afGetSelGyotaiTenpoNm() = false then
					exit sub
				end if
			end if
			
			'ﾒﾆｭｰ情報取得
			if afGetMenuData() = false then
				exit sub
			end if
			
			'共通ﾚｼﾋﾟ情報取得
			if afGetRecipeData(0) = false then
				exit sub
			end if
			
			'新ﾚｼﾋﾟ情報取得
			if afGetRecipeData(2) = false then
				exit sub
			end if
						
			' DB接続解除
			Call cfCloseDatabase
			
			'画面表示処理
			call asMeisaiMenuRecipeHtml

		case P_CON_SHORI_MODE_RECIPE_UPDATE
		'■更新処理
			'レシピ削除登録・メニュー更新処理
			if afRegistRecipe() = false then
				exit sub
			end if
			
			'ﾒﾆｭｰ登録がある場合
			if apMenuGenkaKoshinFlg = "true" then
				'原価更新処理指示
				if afGenkaKoshinCtrlRecipe() = false then
					exit sub
				end if
			end if
		
			' DB接続解除
			Call cfCloseDatabase
	end select

end sub
Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
    Dim xNewReserveDayYear
    Dim xNewReserveDayMonth
    Dim xNewReserveDayDay
    Dim xDefRecipeTani
    
    'フェーズフラグ取得
    
    apintPhase                      = cfRequestToCInt("hidPhase",P_CON_SHORI_MODE_RECIPE_SETTEI)
    apstrLogName                    = cfRequestToCStr("hidLogName")
    apstrSessionId                  = Session.SessionID
    aplngKigyoCd                    = Trim(CStr(Session("wk_ComCD")))
    apStrSyoriTime                  = request("hidStrSyoriTime")
    aplngGyotaiCd                   = cfRequestToCInt("hidSelGyotaiCd",0)
    aplngTenpoCd                    = cfRequestToCInt("hidSelTenpoCd",0)
    apintRecipePhase                = cint(Request("hidMenuPhase"))
    apMenuSiyoFlg                   = cfRequestToCInt("hidMenuSiyoFlg",0)
    apstrMenuCd                     = cfRequestToCStr("hidSelMenuCd")	
    apReferenceFlg                  = cfRequestToCInt("hidReferenceFlg",0)
    apintActiveRecipeTani           = cfRequestToCInt("hidActiveRecipeTani",9)
    apstrSysDate                    = left(cfSetDatetime(),10)
    apMenuGenkaKoshinFlg            = cfRequestToCStr("chkMenuGenkaKoshinFlg")
    apintGyotaiTenpoTransitionFlg   = cfRequestToCInt("hidGyotaiTenpoTransitionFlg",0)
    apintZeiHyojiKbn                = cfRequestToCInt("hidZeihyojiKbn",0)
	
    '半製品
    apintHanseihinRecipeTani        = cfRequestToCInt("hidHanseihinRecipeTani",0)
	
    '基点日
    if cfRequestToCStr("hidKitenbi") <> "" then
        apstrKiten = cfRequestToCStr("hidKitenbi")
    else
        '半製品生産入力より来た時用 セレクトボックス使用しないので、一応値を入れておく
        apstrKiten = apstrSysDate
    end if
    
    '終了日
    if cfRequestToCStr("hidGetsudoTo") <> "" then
        apstrDateGetsudoTo = request("hidGetsudoTo")
    else
        '半製品生産入力より来た時用 セレクトボックス使用しないので、一応値を入れておく
        apstrDateGetsudoTo = apstrSysDate
    end if
    
    apStrTaisyoBi           = request("hidTaisyobi")
    apintMenuUpdFlg         = 0	
    xNewReserveDayYear      = request("selNewStartYear")
    xNewReserveDayMonth     = request("selNewStartMonth")
    xNewReserveDayDay       = request("selNewStartDay")
    apstrNewReserveDay      = right("0000" & xNewReserveDayYear,4) & "/" & right("00" & xNewReserveDayMonth,2) & "/" & right("00" & xNewReserveDayDay,2)
	
    '◆◆◆半製品生産入力用(始)◆◆◆
    if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then
        if apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
            xDefRecipeTani = P_CON_RECIPEKBN_KIGYO
        else
            xDefRecipeTani = P_CON_RECIPEKBN_TENPO
        end if
    else
        xDefRecipeTani = 0
    end if
    '◆◆◆半製品生産入力用(終)◆◆◆
    apintDefaultRecipeSetteiTani    = cfRequestToCInt("hidDefRecipeTani",xDefRecipeTani)
    
end sub

function afGetSelGyotaiTenpoNm
'************************************************************************
'*	ファイル名	: Sub afGetSelGyotaiTenpoNm
'*	版数		: 001
'*	機能概要	: 選択業態/店舗名称取得
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTbl()

	afGetSelGyotaiTenpoNm = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = xSql & " SELECT "
	if aplngTenpoCd = 0 then
	'業態選択
		xSql = xSql & "  業態CD,業態名称 "
		xSql = xSql & "  FROM M_業態 "
	else
		xSql = xSql & "  表示店舗CD,表示名称 "
		xSql = xSql & "  FROM MT_店舗選択表示 "
	end if
	
	if aplngTenpoCd = 0 then	
		xSql = xSql & "  WHERE 企業CD=? "
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
		xSql = xSql & "  AND 業態CD=? "
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)			'業態CD
	else
		xSql = xSql & "  WHERE 表示企業CD=? "
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
		

		if apintGyotaiTenpoTransitionFlg = 1 then
			xSql = xSql & " AND 表示店舗CD = ?"
		else
			xSql = xSql & "  AND 表示順=? "
		end if		
		Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD
	end if
	
	'select case cfGetSearchData_Param(xSql,xParameterList,apstrSelGyotaiTenpoNm, "afGetSelGyotaiTenpoNm(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	select case cfMkArraySearchData_Param(xSql,xParameterList,xCnt, xTbl,"afGetSelGyotaiTenpoNm(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	case SQL_NG
		Response.Write("err")
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Write("data_none")
		Exit function
	case SQL_SUCCESS
		apstrSelGyotaiTenpoNm = xTbl(1,0)
		if aplngTenpoCd <> 0 then
		'店舗の場合
			aplngSeiTenpoCd   = xTbl(0,0)
		end if
	end select
		
	afGetSelGyotaiTenpoNm = true
end function

function afGetMenuData
'************************************************************************
'*	ファイル名	: Sub afGetMenuData
'*	版数		: 001
'*	機能概要	: メニューデータ取得
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

    afGetMenuData = False

    on error resume next

    Set xParameterList = New ParameterList

    'SQL文	
    xSql = xSql & " SELECT "
    if apintRecipePhase = P_CON_SHORI_MODE_MENU then
    '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        xSql = xSql & "  ﾒﾆｭｰ名称 "
        xSql = xSql & " ,売価 "
        xSql = xSql & " ,原価 "
        xSql = xSql & " ,原価率 "
        xSql = xSql & " ,新予約日 "
        xSql = xSql & " ,新ﾒﾆｭｰ名称 "
        xSql = xSql & " ,新売価 "
        xSql = xSql & " ,新原価 "
        xSql = xSql & " ,新原価率 "
        xSql = xSql & " ,'' AS 単価単位 "
        xSql = xSql & " ,ISNULL(予約日,'0000/00/00') AS 予約日"
        xSql = xSql & " ,ISNULL(終了日,'9999/99/99') AS 終了日"
        xSql = xSql & "  "

        if cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU then
        '■業態ﾒﾆｭｰ
            xSql = xSql & "  FROM M_ﾒﾆｭｰ "
        else
        '■店舗ﾒﾆｭｰ
            xSql = xSql & "  FROM M_店舗ﾒﾆｭｰ "
        end if
        xSql = xSql & "  WHERE 企業CD=? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
        if cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU then
        '■業態ﾒﾆｭｰ
            xSql = xSql & "  AND 業態CD=? "
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD
        else
        '■店舗ﾒﾆｭｰ
            xSql = xSql & " AND 店舗CD = ?"
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
        end if
        xSql = xSql & "  AND ﾒﾆｭｰCD=? "
        Call xParameterList.AddVarchar(apstrMenuCd, 20)             'ﾒﾆｭｰCD
    else
    '■■■半製品ﾚｼﾋﾟ■■■
        xSql = xSql & "  top 1 " 
        xSql = xSql & "  企業食材名称 "
        xSql = xSql & " ,半製品原価 "
        xSql = xSql & " ,新半製品開始日 "
        xSql = xSql & " ,新半製品原価 "
        xSql = xSql & " ,isnull(M_単位.単位名称,'') AS 単価単位 "
        
        xSql = xSql & "  FROM M_企業食材 "
        xSql = xSql & " LEFT JOIN M_単位 "
        xSql = xSql & " ON M_企業食材.本部在庫単位 = M_単位.単位CD "
        
        xSql = xSql & "  WHERE 企業CD=? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
        xSql = xSql & "   AND 企業食材CD = ?"
        Call xParameterList.AddVarchar(apstrMenuCd, 20)             '企業食材CD
    end if
    
    select case cfMkArraySearchData_Param(xSql,xParameterList,xCnt, xMenuTbl,"afGetMenuData(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    case SQL_NG
        Response.Write("err")
        Exit function
    case SQL_DATA_NONE,SQL_DATA_DEL
        Response.Write("data_none")
        Exit function
    case SQL_SUCCESS
        '新開始日チェック用 開始日終了日設定(ﾒﾆｭｰﾚｼﾋﾟのみ使用)
        if apintRecipePhase = P_CON_SHORI_MODE_MENU then
            apstrKaisibi    = replace(xMenuTbl(P_CON_MENU_YOYAKUBI,0),"/","")
            apstrSyoryobi   = replace(xMenuTbl(P_CON_MENU_SYURYOBI,0),"/","")
        end if
        '新開始日取得
        if cstr(xMenuTbl(P_CON_HANSEIHIN_NEW_KAISIBI,0)) = "9999/99/99" then
            apNewStartDate = Date()
        Else
            apNewStartDate = xMenuTbl(P_CON_HANSEIHIN_NEW_KAISIBI,0)
        End If
    end select

    afGetMenuData = true
end function

function afGetRecipeData(xNewOldKbn)
'************************************************************************
'*	ファイル名	: Sub afGetRecipeData
'*	版数		: 001
'*	機能概要	: レシピデータ取得
'*	備考		: xNewOldKbn 0:共通 2:新
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*          　　: Rev 14.10.17 共通ﾚｼﾋﾟを複写する場合、削除済み食材は省く by 西野
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xStartDate

    afGetRecipeData = False

    on error resume next

    Set xParameterList = New ParameterList

    'SQL文	
    xSql = " SELECT  "
    xSql = xSql & "  ISNULL(ﾚｼﾋﾟﾏｽﾀ.食材CD,'')  as 企業食材CD"
    if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
    '■■■業態メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：業態ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：企業単位
        xSql = xSql & " ,ISNULL(WK_企業食材.企業食材名称,'') "
    else
    '■■■店舗メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：店舗ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：店舗単位
        xSql = xSql & " ,ISNULL(M_企業食材.企業食材名称,'') "
    end if
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ区分,0) "
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.新旧区分,0) "
    xSql = xSql & " ,ISNULL(WK_企業食材.規格,'') AS 規格 "
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ登録数使用数量,0) "
    xSql = xSql & " ,ISNULL(単位名称,'') "
    xSql = xSql & " ,ISNULL(M_栄養成分計算.ｶﾛﾘｰ,0) / ISNULL(M_栄養成分計算.換算係数,1) AS ｶﾛﾘｰ "
    xSql = xSql & " ," & afGetTankaSQL(xParameterList) & " AS 単価 "
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.発注制御区分,0) "
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ登録数,0) "
    if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
    '■■■業態メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：業態ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：企業単位
        xSql = xSql & " ,0 AS 店舗未設定食材ﾌﾗｸﾞ "
    else
    '■■■店舗メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：店舗ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：店舗単位
        xSql = xSql & " ,CASE WHEN WK_企業食材.企業CD IS NULL THEN 1 ELSE 0 END AS 店舗未設定食材ﾌﾗｸﾞ "
    end if
    xSql = xSql & " ,食材削除ﾌﾗｸﾞ "
	
    '新旧区分が新の場合、新開始日を代入
    if xNewOldKbn = 2 Then
        xStartDate = "'" & apNewStartDate & "'"
    Else
        xStartDate = "CAST(GETDATE() as date)"
    End If
    xSql = xSql & " FROM (SELECT CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
    xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
    xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
    xSql = xSql & "              END AS 軽減税率,"
    xSql = xSql & "              CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
    xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
    xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
    xSql = xSql & "              END AS 消費税率"
    xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率, ("
    if apintRecipePhase = P_CON_SHORI_MODE_MENU then
    '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        if cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU then
        '■■■業態メニュー■■■
            xSql = xSql & " SELECT * "
            xSql = xSql & " FROM M_ﾚｼﾋﾟ "
            xSql = xSql & " WHERE M_ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD=? "
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
            xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)     'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND (ﾚｼﾋﾟ区分=0 OR ﾚｼﾋﾟ区分=1) "
            xSql = xSql & " AND 新旧区分 =" & xNewOldKbn

        else
        '■■■店舗メニュー■■■
            xSql = xSql & " SELECT M_ﾚｼﾋﾟ.企業CD,M_店舗.店舗CD,M_ﾚｼﾋﾟ.ﾒﾆｭｰCD,新旧区分,食材CD,ﾚｼﾋﾟ区分,ﾚｼﾋﾟ登録数使用数量,発注制御区分,ﾚｼﾋﾟ登録数 "
            xSql = xSql & "  FROM M_ﾚｼﾋﾟ "
            xSql = xSql & " LEFT JOIN M_店舗 "
            xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
            xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD "
            xSql = xSql & " WHERE M_ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
            xSql = xSql & " AND M_店舗.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = 1 "
            xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND 新旧区分 =" & xNewOldKbn
            xSql = xSql & " UNION  "
            xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,新旧区分,食材CD,2 AS ﾚｼﾋﾟ区分,ﾚｼﾋﾟ登録数使用数量,発注制御区分,ﾚｼﾋﾟ登録数 "
            xSql = xSql & "  FROM M_店舗ﾚｼﾋﾟ "
            xSql = xSql & " WHERE M_店舗ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND 新旧区分 =" & xNewOldKbn
        end if
    else
    '■■■半製品ﾚｼﾋﾟ■■■
        if apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
        '■■■企業単位■■■
            xSql = xSql & " SELECT * "
            xSql = xSql & " FROM M_ﾚｼﾋﾟ "
            xSql = xSql & " WHERE M_ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD=0 "
            xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)     'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = 3 "
            xSql = xSql & " AND 新旧区分 =" & xNewOldKbn
        else
       '■■■店舗単位■■■
            xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,新旧区分,食材CD,2 AS ﾚｼﾋﾟ区分,ﾚｼﾋﾟ登録数使用数量,発注制御区分,ﾚｼﾋﾟ登録数 "
            xSql = xSql & "  FROM M_店舗ﾚｼﾋﾟ "
            xSql = xSql & " WHERE M_店舗ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND 新旧区分 =" & xNewOldKbn
        end if
    end if
    xSql = xSql & " AND ﾒﾆｭｰ区分 = ? "
    Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分

    xSql = xSql & " ) AS ﾚｼﾋﾟﾏｽﾀ "	

    xSql = xSql & " LEFT JOIN  "
    if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
    '■■■業態メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：業態ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：企業単位
        xSql = xSql & " (SELECT W_業態食材.企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称,半製品区分 "
        xSql = xSql & "  ,CASE WHEN 新単価開始日 > ? THEN 旧売価 ELSE 新売価 END AS 売価 "
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '対象日
        xSql = xSql & "  ,規格 "
        xSql = xSql & "  ,業者食材CD "
        xSql = xSql & "  ,W_業態食材.仕入先CD "
        xSql = xSql & "  ,W_業態食材.消費税区分 "
        xSql = xSql & "  ,W_業態食材.消費税率区分 "
        xSql = xSql & "  ,CASE WHEN M_企業仕入先.企業CD IS NULL THEN 1 ELSE 0 END AS 食材削除ﾌﾗｸﾞ "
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
        '対象日が新消費税区分開始日以上の場合は新消費税区分、対象日が新消費税区分開始日未満の場合は消費税区分
        xSql = xSql & "         ,CASE WHEN M_業者企業食材.新消費税区分開始日 <> '9999/99/99' THEN case when M_業者企業食材.新消費税区分開始日 <= ?"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
        xSql = xSql & "          THEN M_業者企業食材.新消費税区分 ELSE M_業者企業食材.消費税区分 END ELSE M_業者企業食材.消費税区分 END AS 消費税区分 "
        xSql = xSql & "         ,M_業者企業食材.消費税率区分"
        xSql = xSql & " FROM M_企業食材 WITH(NOLOCK) "
        if apintRecipePhase = P_CON_SHORI_MODE_MENU then
            xSql = xSql & " LEFT JOIN M_業態 "
            xSql = xSql & " ON M_業態.企業CD = M_企業食材.企業CD "
        end if
        xSql = xSql & " LEFT JOIN M_業者企業食材 "
        xSql = xSql & " ON M_業者企業食材.企業CD = M_企業食材.企業CD "
        xSql = xSql & " AND M_業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '対象日

        if apintRecipePhase = P_CON_SHORI_MODE_MENU then
            xSql = xSql & " LEFT JOIN "
            xSql = xSql & "    (SELECT * FROM M_使用食材選択 WHERE 区分=0) WK_業態食材 "
            xSql = xSql & " ON M_企業食材.企業CD = WK_業態食材.企業CD "
            xSql = xSql & " AND M_業態.業態CD = WK_業態食材.KeyCD "
            xSql = xSql & " AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD "

            xSql = xSql & " WHERE WK_業態食材.企業CD IS NULL "
        end if
        xSql = xSql & " ) W_業態食材 "
        xSql = xSql & " LEFT JOIN M_企業仕入先 "
        xSql = xSql & "   ON W_業態食材.企業CD   = M_企業仕入先.企業CD "
        xSql = xSql & "  AND W_業態食材.仕入先CD = M_企業仕入先.仕入先CD "
        xSql = xSql & "WHERE W_業態食材.企業CD= ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
        if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU) then
            xSql = xSql & "   AND 業態CD= ? "
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
        end if
        xSql = xSql & "   AND 半製品区分=0   "

        xSql = xSql & "  UNION   "
        xSql = xSql & "  SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称,半製品区分 "
        xSql = xSql & "  ,CASE WHEN 新半製品開始日 > ? THEN 半製品原価 ELSE 新半製品原価 END  売価 "
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
        xSql = xSql & "  ,'' 規格,'',0 "
        xSql = xSql & "  ,0 AS 食材削除ﾌﾗｸﾞ "
        xSql = xSql & "  ,0 AS 消費税区分"
        xSql = xSql & "  ,0 AS 消費税率区分"
        xSql = xSql & "  FROM M_企業食材 WITH(NOLOCK) "
        xSql = xSql & "   WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)   '企業CD
        xSql = xSql & "   AND 半製品区分=1   "
    else
    '■■■店舗メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：店舗ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：店舗単位
        xSql = xSql & "  (SELECT VM_店舗使用食材一覧.企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称 "
        xSql = xSql & "  ,CASE WHEN 新単価開始日 > ? THEN 店舗旧売価 ELSE 店舗新売価 END 売価 "
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
        xSql = xSql & "  ,規格 "
        xSql = xSql & "  ,業者食材CD "
        xSql = xSql & "  ,VM_店舗使用食材一覧.仕入先CD "
        xSql = xSql & "  ,CASE WHEN M_企業仕入先.企業CD IS NULL THEN 1 ELSE 0 END AS 食材削除ﾌﾗｸﾞ "
        xSql = xSql & "  FROM VM_店舗使用食材一覧 "
        xSql = xSql & "  LEFT JOIN M_企業仕入先 "
        xSql = xSql & "         ON VM_店舗使用食材一覧.企業CD   = M_企業仕入先.企業CD "
        xSql = xSql & "        AND VM_店舗使用食材一覧.仕入先CD = M_企業仕入先.仕入先CD "
        xSql = xSql & " WHERE VM_店舗使用食材一覧.企業CD= ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
        xSql = xSql & "   AND 店舗CD = ? "
        Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
        xSql = xSql & "   AND 開始日<= ?"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)       '対象日
        xSql = xSql & "   AND 終了日> ?"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)       '対象日
        xSql = xSql & "   AND 半製品区分=0   "
        xSql = xSql & "  UNION   "
        xSql = xSql & "  SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称 "
        xSql = xSql & "  ,CASE WHEN 新半製品開始日 > ? THEN 半製品原価 ELSE 新半製品原価 END  売価 "
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '対象日
        xSql = xSql & "  ,'' 規格,'',0 "
        xSql = xSql & "  ,0 AS 食材削除ﾌﾗｸﾞ "
        xSql = xSql & "  FROM M_企業食材 "
        xSql = xSql & "   WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
        xSql = xSql & "   AND 半製品区分=1   "
    end if
    xSql = xSql & "  ) WK_企業食材 "		
    xSql = xSql & "   ON ﾚｼﾋﾟﾏｽﾀ.企業CD=WK_企業食材.企業CD "
    xSql = xSql & "  AND ﾚｼﾋﾟﾏｽﾀ.食材CD=WK_企業食材.企業食材CD "

    if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apMenuSiyoFlg) = P_CON_GYOTAIMENU) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
    '■■■業態メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：業態ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：企業単位
        xSql = xSql & " LEFT JOIN M_単位 "
        xSql = xSql & " ON WK_企業食材.調理単位CD = M_単位.単位CD "
    else
    '■■■店舗メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：店舗ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：店舗単位
        xSql = xSql & "  LEFT JOIN M_企業食材 "
        xSql = xSql & "  ON  ﾚｼﾋﾟﾏｽﾀ.企業CD = M_企業食材.企業CD "
        xSql = xSql & "  AND ﾚｼﾋﾟﾏｽﾀ.食材CD = M_企業食材.企業食材CD "
        xSql = xSql & " LEFT JOIN M_単位 "
        xSql = xSql & " ON M_企業食材.調理単位CD = M_単位.単位CD "
    end if	
    xSql = xSql & " LEFT JOIN M_栄養成分計算 "
    xSql = xSql & " ON WK_企業食材.企業CD=M_栄養成分計算.企業CD "
    xSql = xSql & " AND WK_企業食材.企業食材CD=M_栄養成分計算.企業食材CD "
    xSql = xSql & " AND IsNull(WK_企業食材.業者食材CD,'')=M_栄養成分計算.業者食材CD "
    xSql = xSql & " AND IsNull(WK_企業食材.仕入先CD,0)=M_栄養成分計算.業者CD "

    if apMenuSiyoFlg = P_CON_GYOTAIMENU then
        xSql = xSql & " ORDER BY レシピ区分,WK_企業食材.企業食材CD "
    else
        xSql = xSql & " ORDER BY レシピ区分 desc,企業食材CD "
    end if

    if xNewOldKbn = 0 then
        apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,xCommonRecipeCnt, xCommonRecipeTbl,"afGetRecipeData(0)(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    else
        apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,xNewRecipeCnt, xNewRecipeTbl,"afGetRecipeData(2)(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    end if

    select case apSearchResult
    case SQL_NG
        Response.Write("err")
        Exit function
    case SQL_DATA_NONE,SQL_DATA_DEL
    case SQL_SUCCESS
    end select

    afGetRecipeData = true
end function

function afRegistRecipe()
'************************************************************************
'*	ファイル名	: function afRegistRecipe
'*	版数		: 001
'*	機能概要	: レシピデータ登録
'*	備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx

	afRegistRecipe = False

	on error resume next
	
	if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apintActiveRecipeTani) = P_CON_RECIPEKBN_TENPO) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPETANI_TENPO) then
		'表示順より店舗CD取得
		if afGetTenpoIdx() = false then
			exit function
		end if
	else
		aplngSeiTenpoCd = 0
	end if
	'マスタ更新時間設定
	apstrMasterKousinTime = cfSetDatetime()
	
	'▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
	
		'ﾚｼﾋﾟﾏｽﾀ削除
		if afDelRecipeData() = false then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			exit function
		end if
		
		'ﾚｼﾋﾟﾏｽﾀ登録
		if afInsRecipeData() = false then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			exit function
		end if
		
		if apintMenuUpdFlg = 1 then
		'新ﾚｼﾋﾟのﾃﾞｰﾀ更新がある場合
			if apintRecipePhase = P_CON_SHORI_MODE_MENU then
			'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
				'ﾒﾆｭｰﾏｽﾀ更新
				if afUpdMenuData() = false then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					exit function
				end if
				
				if apMenuSiyoFlg = P_CON_GYOTAIMENU and cint(apintActiveRecipeTani) = P_CON_RECIPEKBN_GYOTAITENPO then
				'業態/店舗の場合、M_店舗ﾒﾆｭｰも更新
					if afUpdGyotaiTenpoTenpoMenuData() = false then
						'ﾛｰﾙﾊﾞｯｸ
						objConn.RollbackTrans
						exit function
					end if
				end if
			else
			'■■■半製品ﾚｼﾋﾟ■■■
			'ﾒﾆｭｰﾏｽﾀ更新
				if afUpdKigyoSyokuzaiData() = false then
					'ﾛｰﾙﾊﾞｯｸ
					objConn.RollbackTrans
					exit function
				end if
			end if
		end if
					
		'TMP_ﾚｼﾋﾟ展開 削除
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			if afDelTMPMenuRecipe()=false then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				exit function
			end if
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			if afDelTMPHanseihinRecipe() = false then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				exit function
			end if	
		end if

	'***** ｺﾐｯﾄ *****
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
	
	
	afRegistRecipe = true
end function


function afDelRecipeData()
'************************************************************************
'*	ファイル名	: function afDelRecipeData
'*	版数		: 001
'*	機能概要	: レシピデータ削除
'*	備考		: なし
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afDelRecipeData = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apintActiveRecipeTani) <> P_CON_RECIPEKBN_TENPO) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
		xSql = "DELETE FROM M_ﾚｼﾋﾟ "
	else
		xSql = "DELETE FROM M_店舗ﾚｼﾋﾟ "		
	end if

	xSql = xSql & " WHERE 企業CD=?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
	
	if (apintRecipePhase = P_CON_SHORI_MODE_MENU and cint(apintActiveRecipeTani) <> P_CON_RECIPEKBN_TENPO) then
		xSql = xSql & "   AND 業態CD = ?"
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)			'業態CD
		xSql = xSql & "   AND ﾚｼﾋﾟ区分 = ?"
		Call xParameterList.AddNumeric(apintActiveRecipeTani, 1, 0)	'ﾚｼﾋﾟ区分
	elseif apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
	'半製品レシピ で 企業単位
		xSql = xSql & "   AND 業態CD = 0"
	else
		xSql = xSql & "   AND 店舗CD = ?"
		Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)	'店舗CD
	end if
	
	xSql = xSql & "   AND ﾒﾆｭｰ区分 = ?"
	Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
	
	xSql = xSql & "   AND メニューCD = ?"
	Call xParameterList.AddVarchar(apstrMenuCd, 20)	'メニューCD
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelRecipeData(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit function
		End If
	End If
		
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
		
	afDelRecipeData = true
	
end function

function afInsRecipeData()
'************************************************************************
'*	ファイル名	: function afInsRecipeData
'*	版数		: 001
'*	機能概要	: レシピデータ登録
'*	備考		: なし
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

Dim xNewOldKbn
Dim xRow
Dim xInsRow
Dim xInsSyokuzaiCd
Dim xInsSuryo
Dim xInsHattyuCtrlKbn
Dim xDelFlg
Dim xInsFlg
Dim xHattyuCtrlKbn
Dim xRecipeTorokuryo

	afInsRecipeData = False

	on error resume next
	
	
	for xNewOldKbn = 0 to 2 step 2 
		xInsFlg = 0	

		if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then
		'■■■半製品ﾚｼﾋﾟ■■■
			if xNewOldKbn = 0 then
				xRecipeTorokuryo = cfRequestToCStr("hidCommonRecipeTorokuryo")
			else
				xRecipeTorokuryo = cfRequestToCStr("hidNewRecipeTorokuryo")
			end if
		end if
		
		if xNewOldKbn = 0 then
			if cfRequestToCStr("hidCommonRecipeSyokuzaiCdComma") <> "" then
				xInsSyokuzaiCd = split(request("hidCommonRecipeSyokuzaiCdComma"),",")
				xInsSuryo = split(request("hidCommonRecipeSuryoComma"),",")
				xInsHattyuCtrlKbn = split(request("hidCommonRecipeHattyuCtrlKbnComma"),",")
				xDelFlg = split(request("hidCommonRecipeDelFlgComma"),",")
				xInsFlg = 1
			end if
		else
			if cfRequestToCStr("hidNewRecipeSyokuzaiCdComma") <> "" then
				xInsSyokuzaiCd = split(cfRequestToCStr("hidNewRecipeSyokuzaiCdComma"),",")
				xInsSuryo = split(cfRequestToCStr("hidNewRecipeSuryoComma"),",")
				xInsHattyuCtrlKbn = split(cfRequestToCStr("hidNewRecipeHattyuCtrlKbnComma"),",")
				xDelFlg = split(request("hidNewRecipeDelFlgComma"),",")
				xInsFlg = 1
			end if
		end if
		
		if xInsFlg = 1 then
			xInsRow = ubound(xInsSyokuzaiCd)
			
			for xRow = 0 to xInsRow				
				if cint(xDelFlg(xRow)) = 0 then
				
					Set xParameterList = New ParameterList
	
					if cint(apintActiveRecipeTani) <> P_CON_RECIPEKBN_TENPO then
						xSql = "INSERT INTO M_ﾚｼﾋﾟ ("
					else
						xSql = "INSERT INTO M_店舗ﾚｼﾋﾟ ("
					end if
					
					xSql = xSql & " 企業CD"
					'if apMenuSiyoFlg = P_CON_GYOTAIMENU then
					if cint(apintActiveRecipeTani) <> P_CON_RECIPEKBN_TENPO then
					'業態メニュー
						xSql = xSql & ",業態CD"
						xSql = xSql & ",ﾚｼﾋﾟ区分"
					else
					'店舗メニュー
						xSql = xSql & ",店舗CD"
					end if
					xSql = xSql & ",ﾒﾆｭｰ区分"
					xSql = xSql & ",ﾒﾆｭｰCD"
					xSql = xSql & ",新旧区分"
					xSql = xSql & ",基本食材CD"
					xSql = xSql & ",食材CD"
					xSql = xSql & ",発注制御区分"
					xSql = xSql & ",使用数量"
					xSql = xSql & ",ﾚｼﾋﾟ登録数"
					xSql = xSql & ",ﾚｼﾋﾟ登録数使用数量"
					xSql = xSql & ",ﾕｰｻﾞID"
					xSql = xSql & ",更新日付)"
					
					xSql = xSql & " VALUES ("
					xSql = xSql & " ?"
					Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
					
					'if apMenuSiyoFlg = P_CON_GYOTAIMENU then
					if cint(apintActiveRecipeTani) <> P_CON_RECIPEKBN_TENPO then
					'業態メニュー
						xSql = xSql & ",?"
						xSql = xSql & ",?"
						Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
						Call xParameterList.AddNumeric(apintActiveRecipeTani, 1, 0)	'ﾚｼﾋﾟ区分
					else
					'店舗メニュー
						xSql = xSql & ",?"
						Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)	'店舗CD
					end if
					xSql = xSql & ",?"
					Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
					xSql = xSql & ",?"
					Call xParameterList.AddVarchar(apstrMenuCd, 20)	'ﾒﾆｭｰCD
					xSql = xSql & ",?"
					Call xParameterList.AddNumeric(xNewOldKbn, 1, 0)	'新旧区分
					xSql = xSql & ",''"	'基本食材 ''
					xSql = xSql & ",?"
					Call xParameterList.AddVarchar(xInsSyokuzaiCd(xRow), 13)	'食材CD
					xSql = xSql & ",?"
					if cstr(xInsHattyuCtrlKbn(xRow)) = "true" then
						xHattyuCtrlKbn = 1
					else
						xHattyuCtrlKbn = 0
					end if
					Call xParameterList.AddNumeric(xHattyuCtrlKbn, 1, 0)	'発注制御区分
					
					'ﾚｼﾋﾟ登録数・ﾚｼﾋﾟ登録数使用数量
					if apintRecipePhase = P_CON_SHORI_MODE_MENU then
					'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
						xSql = xSql & ",?"
						Call xParameterList.AddMoney(xInsSuryo(xRow))	'使用数量
						xSql = xSql & ",1"
						xSql = xSql & ",?"
						Call xParameterList.AddMoney(ccur(xInsSuryo(xRow)))
					else
					'■■■半製品ﾚｼﾋﾟ■■■
						xSql = xSql & ",?"
						Call xParameterList.AddMoney(cfRoundFormatNumber(ccur(xInsSuryo(xRow)) / ccur(xRecipeTorokuryo),3))	'使用数量
						xSql = xSql & ",?"
						Call xParameterList.AddMoney(ccur(xRecipeTorokuryo))
						xSql = xSql & ",?"
						Call xParameterList.AddMoney(ccur(xInsSuryo(xRow)))
					end if
					xSql = xSql & ",?"
					Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
					xSql = xSql & ",?"
					Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
					xSql = xSql & ")"
					
					
					'SQL実行
					If xSql <> "" Then
						If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsRecipeData(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
							call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
							Set xParameterList = Nothing
							Response.Write("err")
							Exit function
						End If
						
						call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
					End If
					
					
					'ﾒﾆｭｰﾃﾞｰﾀを更新するかのﾌﾗｸﾞ
					if xNewOldKbn = 2 then
						apintMenuUpdFlg = 1
					end if
				end if
			next
		end if
	next
	
	afInsRecipeData = true
end function

function afUpdMenuData()
'************************************************************************
'*	ファイル名	: function afUpdMenuData
'*	版数		: 001
'*	機能概要	: メニューデータの更新
'*	備考		: なし
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

Dim xNewReserveDay

	afUpdMenuData = False

	on error resume next

	'■■■新予約日取得■■■
	Set xParameterList = New ParameterList

	xSql = " SELECT 新予約日 "
	if apMenuSiyoFlg = P_CON_GYOTAIMENU then
	'業態メニュー
		xSql = xSql & " FROM M_ﾒﾆｭｰ "
	else
	'店舗メニュー
		xSql = xSql & " FROM M_店舗ﾒﾆｭｰ "
	end if
	
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
	if apMenuSiyoFlg = P_CON_GYOTAIMENU then
	'業態メニュー
		xSql = xSql & " AND 業態CD = ?"
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
	else
	'店舗メニュー
		xSql = xSql & " AND 店舗CD = ?"
		Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)	'店舗CD
	end if
	xSql = xSql & " AND ﾒﾆｭｰCD = ?"
	Call xParameterList.AddVarchar(apstrMenuCd, 20)	'ﾒﾆｭｰCD
	
	'SQL実行
	select case cfGetSearchData_Param(xSql, xParameterList, xNewReserveDay,"afUpdMenuData(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	case SQL_NG
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_SUCCESS
		if cstr(xNewReserveDay) = "9999/99/99" then
		'■■■新ﾒﾆｭｰﾃﾞｰﾀ登録■■■
			
			Set xParameterList = New ParameterList

			xSql = " UPDATE "
			
			if apMenuSiyoFlg = P_CON_GYOTAIMENU then
			'業態メニュー
				xSql = xSql & "M_ﾒﾆｭｰ"
			else
			'店舗メニュー
				xSql = xSql & "M_店舗ﾒﾆｭｰ"
			end if
			xSql = xSql & " SET "
			xSql = xSql & " 新予約日 = ?" 
			Call xParameterList.AddVarchar(apstrNewReserveDay, 10)	'新開始日
			xSql = xSql & ",新ﾒﾆｭｰ名称 = ﾒﾆｭｰ名称" 
			xSql = xSql & ",新ﾒﾆｭｰ部門CD = ﾒﾆｭｰ部門CD" 
			xSql = xSql & ",新売価 = 売価" 
			xSql = xSql & ",新発注ﾘｰﾄﾞﾀｲﾑ = 発注ﾘｰﾄﾞﾀｲﾑ" 
			xSql = xSql & ",新原価 = 原価" 
			xSql = xSql & ",新原価率 = 原価率" 
			if apMenuSiyoFlg = P_CON_GYOTAIMENU then
			'業態メニュー
				xSql = xSql & ",新ABC区分 = ABC区分" 
			end if
			xSql = xSql & ",新消費税区分 = 消費税区分" 
			xSql = xSql & ",ﾕｰｻﾞID=?"
			Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
			xSql = xSql & ",更新日付=?"
			Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
			
			xSql = xSql & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			
			if apMenuSiyoFlg = P_CON_GYOTAIMENU then
			'業態メニュー
				xSql = xSql & " AND 業態CD = ?"
				Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
			else
			'店舗メニュー
				xSql = xSql & " AND 店舗CD = ?"
				Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)	'店舗CD
			end if			
			xSql = xSql & " AND ﾒﾆｭｰCD = ?"
			Call xParameterList.AddVarchar(apstrMenuCd, 20)	'ﾒﾆｭｰCD
			
			If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdMenuData(recipe_ajax_search.asp):新ﾒﾆｭｰﾃﾞｰﾀ登録", apstrLogName, apblnConst_DebugMode)) Then	
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
				Set xParameterList = Nothing
				Response.Write("err")
				Exit function
			End If
			
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
			
		elseif cstr(apstrNewReserveDay) <> cstr(xNewReserveDay) then
		'■■■新予約日更新■■■

			Set xParameterList = New ParameterList

			xSql = " UPDATE "
			
			if apMenuSiyoFlg = P_CON_GYOTAIMENU then
			'業態メニュー
				xSql = xSql & "M_ﾒﾆｭｰ"
			else
			'店舗メニュー
				xSql = xSql & "M_店舗ﾒﾆｭｰ"
			end if
			xSql = xSql & " SET "
			xSql = xSql & " 新予約日 = ?" 
			Call xParameterList.AddVarchar(apstrNewReserveDay, 10)	'ﾒﾆｭｰCD
			xSql = xSql & ",ﾕｰｻﾞID=?"
			Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
			xSql = xSql & ",更新日付=?"
			Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
			
			xSql = xSql & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			
			if apMenuSiyoFlg = P_CON_GYOTAIMENU then
			'業態メニュー
				xSql = xSql & " AND 業態CD = ?"
				Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
			else
			'店舗メニュー
				xSql = xSql & " AND 店舗CD = ?"
				Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)	'店舗CD
			end if			
			xSql = xSql & " AND ﾒﾆｭｰCD = ?"
			Call xParameterList.AddVarchar(apstrMenuCd, 20)	'ﾒﾆｭｰCD
			
			If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdMenuData(recipe_ajax_search.asp):新予約日更新", apstrLogName, apblnConst_DebugMode)) Then	
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
				Set xParameterList = Nothing
				Response.Write("err")
				Exit function
			End If
			
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
			
		end if
	end select	
	
	afUpdMenuData = true
	
end function

function afUpdGyotaiTenpoTenpoMenuData()
'************************************************************************
'*	ファイル名	: function afUpdGyotaiTenpoTenpoMenuData
'*	版数		: 001
'*	機能概要	: 店舗メニューデータの更新
'*	備考		: 設定単位が業態/店舗の場合のみ 業態ﾒﾆｭｰ登録ﾃﾞｰﾀより反映
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx


	afUpdGyotaiTenpoTenpoMenuData = False

	on error resume next
	
	for xIdx = 0 to 1
	'0:新予約日の更新 1:新ﾒﾆｭｰﾃﾞｰﾀ登録

		Set xParameterList = New ParameterList

		xSql = " UPDATE "
		xSql = xSql & "M_店舗ﾒﾆｭｰ"		
		xSql = xSql & " SET "
		xSql = xSql & " 予約日   = M_ﾒﾆｭｰ.予約日" 
		xSql = xSql & ",新予約日 = ?" 
		Call xParameterList.AddVarchar(apstrNewReserveDay, 10)	'新予約日
		if xIdx = 1 then
			xSql = xSql & ",新ﾒﾆｭｰ名称    = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称" 
			xSql = xSql & ",新ﾒﾆｭｰ部門CD  = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD" 
			xSql = xSql & ",新売価        = M_店舗ﾒﾆｭｰ.売価" 
			xSql = xSql & ",新発注ﾘｰﾄﾞﾀｲﾑ = M_店舗ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ" 
			xSql = xSql & ",新原価        = M_店舗ﾒﾆｭｰ.原価" 
			xSql = xSql & ",新原価率      = M_店舗ﾒﾆｭｰ.原価率" 
			xSql = xSql & ",新消費税区分  = M_店舗ﾒﾆｭｰ.消費税区分" 
		end if
			
		xSql = xSql & ",ﾕｰｻﾞID=?"
		Call xParameterList.AddVarchar(Session("LogonID"), 8)		'ﾕｰｻﾞID
		xSql = xSql & ",更新日付=?"
		Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
		xSql = xSql & " FROM M_店舗ﾒﾆｭｰ"
		
		xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ "
		xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
		xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
		xSql = xSql & " LEFT JOIN M_店舗  "
		xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD=M_店舗.企業CD  "
		xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=M_店舗.業態CD  "
		xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD  "
		xSql = xSql & " WHERE M_ﾒﾆｭｰ.企業CD=? "
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
		xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=? "
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
		xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=? "
		Call xParameterList.AddVarchar(apstrMenuCd, 20)		'ﾒﾆｭｰCD
		xSql = xSql & " AND EXISTS  "
		xSql = xSql & "   (  "
		xSql = xSql & "   SELECT * FROM M_店舗ﾒﾆｭｰ  "
		xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾒﾆｭｰ.企業CD  "
		xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD  "
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD  "
		if xIdx = 0 then
			xSql = xSql & "   AND ISNULL(新予約日,'9999/99/99') <> '9999/99/99' "
		else
			xSql = xSql & "   AND ISNULL(新予約日,'9999/99/99') = '9999/99/99' "
		end if
		xSql = xSql & "   )  "
		xSql = xSql & " AND NOT EXISTS  "
		xSql = xSql & "   (  "
		xSql = xSql & "   SELECT * FROM M_店舗ﾚｼﾋﾟ  "
		xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾚｼﾋﾟ.企業CD  "
		xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾚｼﾋﾟ.店舗CD  "
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD    "
		xSql = xSql & "   )  "
		
		
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdGyotaiTenpoTenpoMenuData(recipe_ajax_search.asp):新予約日更新", apstrLogName, apblnConst_DebugMode)) Then	
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit function
		End If
		
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)

	next
	
	afUpdGyotaiTenpoTenpoMenuData = true
	
end function

function afUpdKigyoSyokuzaiData()
'************************************************************************
'*	ファイル名	: function afUpdKigyoSyokuzaiData
'*	版数		: 001
'*	機能概要	: 半製品データの更新
'*	備考		: なし
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

Dim xNewReserveDay

	afUpdKigyoSyokuzaiData = False

	on error resume next

	'■■■新半製品開始日取得■■■
	Set xParameterList = New ParameterList

	xSql = " SELECT 新半製品開始日 "
	xSql = xSql & " FROM M_企業食材 "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
	xSql = xSql & " AND 企業食材CD = ?"
	Call xParameterList.AddVarchar(apstrMenuCd, 20)	'企業食材CD
	
	'SQL実行
	select case cfGetSearchData_Param(xSql, xParameterList, xNewReserveDay,"afUpdMenuData(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	case SQL_NG
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_SUCCESS
		if cstr(xNewReserveDay) = "9999/99/99" then
		'■■■新企業食材ﾃﾞｰﾀ登録■■■
			
			Set xParameterList = New ParameterList

			xSql = " UPDATE "
			xSql = xSql & "M_企業食材"
			xSql = xSql & " SET "
			xSql = xSql & " 新半製品開始日 = ?" 
			Call xParameterList.AddVarchar(apstrNewReserveDay, 10)	'新開始日
			xSql = xSql & ",新半製品原価 = 半製品原価" 
			xSql = xSql & ",ﾕｰｻﾞID=?"
			Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
			xSql = xSql & ",更新日付=?"
			Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
			
			xSql = xSql & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			xSql = xSql & " AND 企業食材CD = ?"
			Call xParameterList.AddVarchar(apstrMenuCd, 20)	'半製品食材CD
			
			If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdMenuData(recipe_ajax_search.asp):新企業食材ﾃﾞｰﾀ登録", apstrLogName, apblnConst_DebugMode)) Then	
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
				Set xParameterList = Nothing
				Response.Write("err")
				Exit function
			End If
			
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
			
		elseif cstr(apstrNewReserveDay) <> cstr(xNewReserveDay) then
		'■■■新半製品開始日更新■■■

			Set xParameterList = New ParameterList

			xSql = " UPDATE "
			xSql = xSql & "M_企業食材"
			xSql = xSql & " SET "
			xSql = xSql & " 新半製品開始日 = ?" 
			Call xParameterList.AddVarchar(apstrNewReserveDay, 10)	'新開始日
			xSql = xSql & ",ﾕｰｻﾞID=?"
			Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
			xSql = xSql & ",更新日付=?"
			Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
			
			xSql = xSql & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			xSql = xSql & " AND 企業食材CD = ?"
			Call xParameterList.AddVarchar(apstrMenuCd, 20)	'半製品食材CD
			
			If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdKigyoSyokuzaiData(recipe_ajax_search.asp):新半製品開始日更新", apstrLogName, apblnConst_DebugMode)) Then	
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
				Set xParameterList = Nothing
				Response.Write("err")
				Exit function
			End If
			
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
			
		end if
	end select	
	
	afUpdKigyoSyokuzaiData = true
	
end function


function afCallRecipeDll_Recipe(vMenuPhase,vWkSiyoFlg)
'************************************************************************
'*	ファイル名	: Sub afCallRecipeDll_Recipe
'*	版数		: 001
'*	機能概要	: Recipe.dllの呼び出し
'*	備考		: vMenuPhase メニューフェーズ (0:業態ﾒﾆｭｰ   1:店舗ﾒﾆｭｰ)
'*				: vWkSiyoFlg ワーク使用フラグ (0:使用しない 1:使用する)
'*  更新履歴    : Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim obj
Dim xResult
Dim apstrErrMessage

	afCallRecipeDll_Recipe = False
	
	on error resume next

	Set obj = Server.CreateObject(P_CON_COM_NAME_RECIPE)
	
	Call obj.Initialize(DB_CONNECTSTRING_MSSQL)

	If err = 0 Then
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			if vMenuPhase = P_CON_GYOTAIMENU then
			'業態ﾒﾆｭｰ
				'業態ﾒﾆｭｰ
				apstrErrMessage = "obj.UpdateGenka_GyotaiMenu(" & apstrSessionId & ", " & apstrMasterKousinTime & ", " & aplngKigyoCd & "," & aplngGyotaiCd & "," & apstrMenuCd & ", 1," & Session("LogonID") & ")"
				apstrErrMessage = apstrErrMessage & "<br>"
				xResult = obj.UpdateGenka_GyotaiMenu(apstrSessionId,apstrMasterKousinTime, aplngKigyoCd, aplngGyotaiCd,apstrMenuCd, 1,Session("LogonID"))
			else
			'店舗ﾒﾆｭｰ
				if vWkSiyoFlg = 0 then
					'ﾒﾆｭｰCD指定
					apstrErrMessage = "obj.UpdateGenka_TenpoMenu(" & apstrSessionId & ", " & apstrMasterKousinTime & ", " & aplngKigyoCd & ", " & aplngSeiTenpoCd & "," & apstrMenuCd & ", 1," & Session("LogonID") & ")"
					apstrErrMessage = apstrErrMessage & "<br>"
					xResult = obj.UpdateGenka_TenpoMenu(apstrSessionId,apstrMasterKousinTime, aplngKigyoCd, aplngSeiTenpoCd,apstrMenuCd, 1,Session("LogonID"))
				else
					'WM_原価更新対象使用
					apstrErrMessage = "obj.UpdateGenka_TenpoMenu(" & apstrSessionId & ", " & apstrMasterKousinTime & ", " & aplngKigyoCd & ", , , 1," & Session("LogonID") & ")"
					apstrErrMessage = apstrErrMessage & "<br>"
					xResult = obj.UpdateGenka_TenpoMenu(apstrSessionId, apstrMasterKousinTime, aplngKigyoCd, "","", 1,Session("LogonID"))
				end if
			end if
			
			If err = 0 Then
				apstrErrMessage = apstrErrMessage & "Result=[" & xResult & "]"
			Else
				apstrErrMessage = apstrErrMessage & "呼出エラー：err.number=" & err.number & "<br>err.Description=" & err.Description
			End If	
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			apstrErrMessage = "obj.UpdateGenka_Hanseihin(" & apstrSessionId & ", " & apstrMasterKousinTime & ", " & aplngKigyoCd & "," & apstrMenuCd & ", 1," & Session("LogonID") & ")"
			apstrErrMessage = apstrErrMessage & "<br>"
			xResult = obj.UpdateGenka_Hanseihin(apstrSessionId, apstrMasterKousinTime, aplngKigyoCd, apstrMenuCd, 1,Session("LogonID"))
			If err = 0 Then
				apstrErrMessage = apstrErrMessage & "Result=[" & xResult & "]"
			Else
				apstrErrMessage = apstrErrMessage & "呼出エラー：err.number=" & err.number & "<br>err.Description=" & err.Description
			End If	
		end if					
	Else
		apstrErrMessage = "レシピDLLのCOMオブジェクト生成エラー：err.number=" & err.number & " : err.Description=" & err.Description
	End If
	
	Set obj = Nothing
	if err <> 0 or xResult <> 0 then
		call csOutputLogDebug("afCallRecipeDll_Recipe(recipe_ajax_search.asp)", apstrErrMessage, apblnConst_DebugMode)
		Response.Clear()
		Response.write("err_dll")
		exit function
	end if
		
	afCallRecipeDll_Recipe = true
end function
Function afGetTenpoIdx()
'************************************************************************
'*	関数名		: afGetTenpoIdx 
'*	機能概要	: 店舗CDを取得
'*	引数		: 
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTenpCd
	
	afGetTenpoIdx = false
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示店舗CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	if apintGyotaiTenpoTransitionFlg = 1 then
		xSql = xSql & " AND 表示店舗CD = ?"
	else
		xSql = xSql & " AND 表示順 = ?"
	end if
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD

	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, aplngSeiTenpoCd,"afGetTenpoIdx(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE,SQL_DATA_DEL
		Response.Write("err")
		Exit function
	End Select
	
	afGetTenpoIdx = true
	
End Function

function afDelTMPMenuRecipe
'************************************************************************
'*	ファイル名	: Sub afDelTMPMenuRecipe
'*	版数		: 001
'*	機能概要	: TMP_レシピ展開_メニュー削除
'*	備考		:
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afDelTMPMenuRecipe = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = "DELETE FROM TMP_レシピ展開_メニュー "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	if aplngGyotaiCd <> "0" then
	'◆業態選択
		xSql = xSql & "  AND 業態CD=? "
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)		'業態CD
	else
	'◆店舗選択
		xSql = xSql & "  AND 店舗CD=? "
		Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)		'店舗CD
	end if
	xSql = xSql & "  AND ﾒﾆｭｰCD=? "
	Call xParameterList.AddVarchar(apstrMenuCd, 20)			'ﾒﾆｭｰCD
	
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelTMPMenuRecipe(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		Response.Write("err")
		Exit function
	End If

	afDelTMPMenuRecipe = true
end function

function afDelTMPHanseihinRecipe
'************************************************************************
'*	ファイル名	: Sub afDelTMPHanseihinRecipe
'*	版数		: 001
'*	機能概要	: TMP_レシピ展開_半製品削除
'*	備考		:
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim ErrCd

	afDelTMPHanseihinRecipe = False

	on error resume next

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'TMP_レシピ展開_半製品削除処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_レシピ関連食材設定変更"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value",3,4)												'戻り値
		.Parameters.Append .CreateParameter("strSessionID",200,1,19,Session.SessionID)					'セッション
		.Parameters.Append .CreateParameter("numKigyoCd",3,1,,aplngKigyoCd)								'企業CD
		.Parameters.Append .CreateParameter("numTenpoCd",3,1,,aplngSeiTenpoCd)							'店舗CD
		.Parameters.Append .CreateParameter("strKigyoFoodCd",200,1,13,apstrMenuCd)						'半製品企業食材CD
		.Parameters.Append .CreateParameter("numHanseihinKubun",3,1,,1)									'半製品区分（0:食材 1:半製品）
		.Parameters.Append .CreateParameter("strMstChgDateTime",200,1,19,apstrMasterKousinTime)			'マスタ変更日時
		.Parameters.Append .CreateParameter("numChgKubun",3,1,,1)										'変更区分  （0:食材マスタ 1:レシピ）

		'実行
		.Execute
	end with
	'エラーｺｰﾄﾞｾｯﾄ
	ErrCd = apobjCommand.Parameters("R_value").value
	'エラーチェック
	If ErrCd=0 and ErrCd<>"" Then
		
	Else
		'エラー		
		Response.Write("err")
		call csOutputSqlLogError("afDelTMPHanseihinRecipe","afDelTMPHanseihinRecipe(recipe_ajax_search.asp) ErrCd:" & ErrCd)
		Exit function
	End if

	afDelTMPHanseihinRecipe = true
end function

function afGenkaKoshinCtrlRecipe()
'************************************************************************
'*	ファイル名	: function afGenkaKoshinCtrlRecipe
'*	版数		: 001
'*	機能概要	: 原価更新処理指示
'*	備考		:
'*  更新履歴    : Rev 13.5.30  新規作成 by tamura
'************************************************************************
	Dim xMenuPhase
	Dim xWkTorokuFlg	'WM_原価更新対象作成登録データ有無フラグ 0:登録データなし 1:登録データあり
	
	afGenkaKoshinCtrlRecipe = false
	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		if apMenuSiyoFlg = P_CON_GYOTAIMENU then
			'原価更新(dll呼出):業態ﾒﾆｭｰﾃﾞｰﾀ
			if afCallRecipeDll_Recipe(P_CON_GYOTAIMENU,0)=false then
				exit function
			end if
			'WM_原価更新対象削除
			if afDelWMGenkaRecipe() = false then
				exit function
			end if
			'WM_原価更新対象作成
			if afInsWMGenkaRecipe(xWkTorokuFlg)=false then
				exit function
			end if			
			'DLL呼出
			if xWkTorokuFlg > 0 then
			'WM_原価更新対象に登録あるデータのみDLL呼出:店舗ﾒﾆｭｰﾃﾞｰﾀ(設定単位:業態/店舗用)
				if afCallRecipeDll_Recipe(P_CON_TENPOMENU,1)=false then
					exit function
				end if
			end if
		else
			'原価更新(dll呼出)
			if afCallRecipeDll_Recipe(P_CON_TENPOMENU,0)=false then
				exit function
			end if
		end if
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		'原価更新(dll呼出)
		if afCallRecipeDll_Recipe(0,0)=false then
			exit function
		end if
	end if
	
	afGenkaKoshinCtrlRecipe = true

end function

function afDelWMGenkaRecipe()
'************************************************************************
'*	ファイル名	: Sub afDelWMGenkaRecipe
'*	版数		: 001
'*	機能概要	: WM_原価更新対象削除
'*	備考		: 明細単位:業態/店舗のみで使用
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afDelWMGenkaRecipe = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = " DELETE FROM WM_原価更新対象 "
	xSql = xSql & "  WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "  AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'作成日時	
	
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelWMGenkaRecipe(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing	
		Response.Write("err")	
		Exit Function
	End If
		
		
	afDelWMGenkaRecipe = true
end function

function afInsWMGenkaRecipe(rTorokuFlg)
'************************************************************************
'*	ファイル名	: Sub afInsWMGenkaRecipe
'*	版数		: 001
'*	機能概要	: WM_原価更新対象作成
'*	備考		: 業態ﾒﾆｭｰﾃﾞｰﾀの更新かつ設定単位が業態/店舗のみ使用
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx

	afInsWMGenkaRecipe = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = " INSERT INTO WM_原価更新対象 "
	xSql = xSql & " (SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,業態CD "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,メニューCD "
	xSql = xSql & " ,メニュー区分 "
	xSql = xSql & " ,事前登録フラグ "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT "
	xSql = xSql & "  ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & " ,? "	
	Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'作成日時
	xSql = xSql & " ,M_ﾒﾆｭｰ.企業CD "
	xSql = xSql & " ,0 AS 業態CD "
	xSql = xSql & " ,M_店舗.店舗CD "
	xSql = xSql & " ,? AS ﾒﾆｭｰCD "
	Call xParameterList.AddVarchar(apstrMenuCd, 20)				'ﾒﾆｭｰCD
	xSql = xSql & " ,0 AS ﾒﾆｭｰ区分 "
	xSql = xSql & " ,1 "
	xSql = xSql & "  "
	xSql = xSql & " FROM M_ﾒﾆｭｰ "
	xSql = xSql & " LEFT JOIN M_店舗  "
	xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD=M_店舗.企業CD  "
	xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=M_店舗.業態CD  "
	xSql = xSql & "  "
	xSql = xSql & " WHERE M_ﾒﾆｭｰ.企業CD=? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=? "
	Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)			'業態CD
	xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=? "
	Call xParameterList.AddVarchar(apstrMenuCd, 20)				'ﾒﾆｭｰCD
	xSql = xSql & " AND EXISTS  "
	xSql = xSql & "   (  "
	xSql = xSql & "   SELECT * FROM M_店舗ﾒﾆｭｰ  "
	xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾒﾆｭｰ.企業CD  "
	xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD  "
	xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD  "
	xSql = xSql & "   )  "
	xSql = xSql & " AND NOT EXISTS  "
	xSql = xSql & "   (  "
	xSql = xSql & "   SELECT * FROM M_店舗ﾚｼﾋﾟ  "
	xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾚｼﾋﾟ.企業CD  "
	xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾚｼﾋﾟ.店舗CD  "
	xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD    "
	xSql = xSql & "   )  "
	
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsWMGenkaRecipe(recipe_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing	
		Response.Write("err")	
		Exit Function
	End If
	
	'dll呼び出すためのフラグを立てる
	if xCnt > 0 then
		rTorokuFlg = 1
	end if
		
	afInsWMGenkaRecipe = true
end function

function afGetTankaSQL(ByVal xParameterList)
'************************************************************************
'*	ファイル名	: Sub afGetBaikaSQL
'*	版数		: 001
'*	機能概要	: 単価情報SQL
'*	備考		: 
'*  更新履歴    : Rev 24.8.7 V2A9-1064 新規作成 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************

Dim xSqlTanka

    'SQL文	
    xSqlTanka = "  "

    '税表示区分が税込 かつ 消費税区分が外税 かつ 半製品区分が0の場合
    xSqlTanka = xSqlTanka & " ISNULL(CASE WHEN ? = 1 AND WK_企業食材.消費税区分 = 0 AND WK_企業食材.半製品区分 = 0"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSqlTanka = xSqlTanka & "              THEN CASE WHEN WK_企業食材.調理倍率=0"
    xSqlTanka = xSqlTanka & "                        THEN 0"
    xSqlTanka = xSqlTanka & "                        ELSE ROUND(WK_企業食材.売価/WK_企業食材.調理倍率 * (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2) END"
    
    '税表示区分が税抜 かつ 消費税区分が内税 かつ 半製品区分が0の場合
    xSqlTanka = xSqlTanka & "              WHEN ? = 2 AND WK_企業食材.消費税区分 = 1 AND WK_企業食材.半製品区分 = 0"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSqlTanka = xSqlTanka & "              THEN CASE WHEN WK_企業食材.調理倍率=0 "
    xSqlTanka = xSqlTanka & "                        THEN 0 "
    xSqlTanka = xSqlTanka & "                        ELSE ROUND(WK_企業食材.売価/WK_企業食材.調理倍率 * 100 / (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2) END"
    
    'その他の場合
    xSqlTanka = xSqlTanka & "              ELSE CASE WHEN WK_企業食材.調理倍率=0 THEN 0 ELSE WK_企業食材.売価/WK_企業食材.調理倍率 END"
    xSqlTanka = xSqlTanka & "         END, 0)"

    afGetTankaSQL = xSqlTanka

end function
%>
