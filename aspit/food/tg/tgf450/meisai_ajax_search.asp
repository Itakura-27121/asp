<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../tgf450/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf450/const.asp"-->
<!--#INCLUDE FILE="../tgf450/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgf450/meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../tgf450/meisai_haiki_update_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->


<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*              : Rev 14.8.20 項目『取扱終了日_在庫』対応 by 末永
'*              : Rev 15.8.31 業態メニュー運用処理バグ修正 by tamura
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'*              : Rev 15.11.30  共通セレクト項目（店舗・部門）が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'*              : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 21.6.14  No.254 【保守対応】廃棄入力の検索時間（help-6798） by 鈴木
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 22.9.16  【保守対応】V2A9-434 廃棄入力でメニュー部門を指定すると出てこないメニューがある件（help-8398） by 松尾
'*              : Rev 23.2.20   V2A9-104 食材マスタ自動削除プログラム構築 削除予定食材を非表示とする by 川上
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
	Dim xlngKigyo				'企業
	Dim xstrGyotai				'業態
	Dim xstrShiiresaki			'仕入先
	Dim xblnIsHaisouTenpo		'配送店舗ﾌﾗｸﾞ

    '共通
	Dim xstrHaikiDate		    '廃棄日
	Dim xintHaikiTaisho		    '廃棄対象
	Dim xstrTenpoNm				'店舗名称
	Dim xintBumon		        '部門
	Dim xstrBumonNm				'部門名称
	Dim xintInputJisseki		'入力実績
	Dim xintInput		        '入力
	Dim xintKensu               '表示件数
	Dim xstrWorkDateTime	    'ワーク作成日時
    'メニュー
	Dim xstrMenuGroup		    'メニューグループ
	Dim xstrMenuBumon		    'メニュー部門
	Dim xstrMenuBunrui1		    'メニュー分類1
	Dim xstrMenuBunrui2		    'メニュー分類2
	Dim xstrMenuCd_From		    'メニューコード(From)
	Dim xstrMenuCd_To		    'メニューコード(To)
	Dim xintMenuKbn			    'メニューコード条件
	Dim xstrMenuNm		        'メニュー名称

    Dim xintProductionControlMenu   '生産管理ﾒﾆｭｰ

	'食材
	Dim xintDaiBunrui		    '大分類
	Dim xlngChuBunrui		    '中分類
	Dim xintHacchuBunrui		'発注分類
	Dim xintHBunruiKbn			'発注分類区分 0:選択なし、1:店舗発注分類、2:業態発注分類、3:いずれの発注分類にも含まれない食材 4:いずれかの発注分類に含まれる食材
	Dim xintTaishoShokuzai	    '対象食材
	Dim xstrShokuzaiCd_From	    '食材コード(From)
	Dim xstrShokuzaiCd_To	    '食材コード(To)
	Dim xintShokuzaiKbn			'食材コード条件
	Dim xstrShokuzaiNm          '食材名称
	Dim xintKeihiKamoku         '経費科目食材
    Dim xintInputTani           '入力単位

	Dim xlngRequest
	Dim xTenpoKbn               '1:本部　0:店舗

    Dim xShienSetteiCnt         'M_在庫入力支援設定件数
    Dim xShienSetteiList()      'M_在庫入力支援設定リスト
    Dim xHaikiWarningVal        '廃棄ﾜｰﾆﾝｸﾞ金額
    Dim apintHacchuBunruiBindBumonKubun '発注分類表示制御使用ﾌﾗｸﾞ_部門

	Dim aplngDispPage			'表示のページ数
	Dim aplngMeisaiDispCnt		'表示件数（明細セレクト）
	Dim aparrDisplayCount(6)	'表示件数セレクト

	Dim apintMeisaiAllCnt
	Dim apZaikoShimeShoriGatsudo
	Dim objBASP

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100

	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
	Call asRequestDataSet()

	If apintResult = "" Then

        '--------------------------------------------------
	    ' DB接続
	    '--------------------------------------------------
        If cfConnectDatabase = False Then
		    Response.End
	    End If
    
	
	    '--------------------------------------------------
	    ' メイン処理
	    '--------------------------------------------------
        Call asMeisai_Search_ajaxMain()

    End If

		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE'タイムアウト 
		Response.Write("timeout")
	Case P_CON_MEISAI_RESULT_ERROR		    'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_RESULT_DATA_NONE	    '検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_RESULT_ERROR_FOOD	    '処理未完
		Response.Write("err_food")
	Case P_CON_MEISAI_RESULT_TARGET_ERROR	'メニュー廃棄対象外
		Response.Write("haiki_target_err")
	Case P_CON_MEISAI_RESULT_ZAIKOSHIME		'在庫締処理中
		Response.Write("shime_processing")
	Case P_CON_MEISAI_RESULT_SUCCESS	    '検索成功
		Call asCreateHtml_Meisai_Search()
	Case Else
	    '更新処理成功
	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*              : ※共通セレクト項目が空の場合、後の処理を行わないようにする
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*              : Rev 15.11.30  共通セレクト項目（店舗・部門）が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'*              : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
    Dim xstrText
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apintFcMode			= G_CON_FC_MODE_NORMAL
	apintResult         = ""
	'----------------------------------------------
	'　リクエスト値の取得
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")

	apstrLogName                = cfRequestToCStr("strLogName")
	apintKessanDay              = cfRequestToCStr("hidKessanDay")
	apintGatsudoFlg             = cfRequestToCStr("hidGatsudoFlg")
	apstrKitenDay               = cfRequestToCStr("strKitenDay")
    apintOutputFlg              = cfRequestToCLng("intOutputFlg", 0)
	apstrZaikoShimeJyokyoYM     = cfRequestToCStr("hidZaikoShimeJyokyoYM")
	apstrZaikoShimeJyokyoStatus = cfRequestToCStr("hidZaikoShimeJyokyoStatus")
	
    If apstrwkComType <> CON_TENPO then
        If Not IsNumeric(cfRequestToCStr("intTenpo")) Then
            '共通セレクト項目の空白チェックエラー
            xstrText = "asRequestDataSet(meisai_ajax_search.asp):店舗CDが空白です" & err.Description _
                    & "intTenpo=" & cfRequestToCStr("intTenpo") _
                    & "intBumon=" & cfRequestToCStr("intBumon")
            Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
            apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Exit Sub
        Else
            aplngTenpoCd     = cfRequestToCLng("intTenpo", 0)
        End If
    End If
    If Not IsNumeric(cfRequestToCStr("intBumon")) Then
        '共通セレクト項目の空白チェックエラー
        xstrText = "asRequestDataSet(meisai_ajax_search.asp):部門CDが空白です" & err.Description _
                & "intTenpo=" & cfRequestToCStr("intTenpo") _
                & "intBumon=" & cfRequestToCStr("intBumon")
        Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
        apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Exit Sub
    Else
        xintBumon        = cfRequestToCLng("intBumon", 0)
    End If
    
	Select Case apintOutputFlg
	Case P_CON_SHORI_MODE_MEISAI, P_CON_SHORI_MODE_SEARCH
	'◆検索実行◆
	    xstrHaikiDate    = cfRequestToCStr("strHaikiDate")
        xintHaikiTaisho  = cfRequestToCLng("intHaikiTaisho", 0)
	    
	    If xintBumon = -1 Then xintBumon = 0

	    If xintHaikiTaisho = P_CON_HAIKI_TAISHO_MENU Then
	        '廃棄対象：メニュー
	        xstrMenuGroup    = cfRequestToCStr("strMenuGroup")
	        xstrMenuBumon    = cfRequestToCStr("strMenuBumon")
	        xstrMenuBunrui1  = cfRequestToCStr("strMenuBunrui1")
	        xstrMenuBunrui2  = cfRequestToCStr("strMenuBunrui2")
	        xstrMenuCd_From  = cfRequestToCStr("strMenuCd_From")
	        xstrMenuCd_To    = cfRequestToCStr("strMenuCd_To")
	        xintMenuKbn      = cfRequestToCLng("intMenuKbn", 0)
	        xstrMenuNm       = cfRequestToCStrWithBASP("strMenuNm", objBASP)
        Else
            '廃棄対象：食材・半製品
	        xintDaiBunrui       = cfRequestToCLng("intDaiBunrui", 0)
	        xlngChuBunrui       = cfRequestToCLng("intChuBunrui", 0)
    	    
	        xlngRequest         = cfRequestToCLng("lngHacchuBunrui", 0)    '-- 発注分類区分 + 発注分類CD(4)
            Select Case xlngRequest
            Case 0
	            xintHacchuBunrui = 0
	            xintHBunruiKbn = 0
            Case G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED
                'いずれの発注分類にも含まれない食材
                xintHacchuBunrui = 0
                xintHBunruiKbn = 3
            Case G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY
                'いずれかの発注分類に含まれる食材
                xintHacchuBunrui = 0
                xintHBunruiKbn = 4
            Case Else 
	            xintHacchuBunrui = CLng(Right(CStr(xlngRequest), 4))
	            If Len(CStr(xlngRequest)) < 5 then
	                '店舗発注分類
	                xintHBunruiKbn = 1
	            Else
	                '業態発注分類
	                xintHBunruiKbn = 2
	            End If
            End Select

    	    
	        xintTaishoShokuzai  = cfRequestToCLng("intTaishoShokuzai", 0)
	        xstrShokuzaiCd_From = cfRequestToCStr("strShokuzaiCd_From")
	        xstrShokuzaiCd_To   = cfRequestToCStr("strShokuzaiCd_To")
	        xintShokuzaiKbn     = cfRequestToCLng("intShokuzaiKbn", 0)
	        xstrShokuzaiNm      = cfRequestToCStrWithBASP("strShokuzaiNm", objBASP)
	        xintKeihiKamoku     = cfRequestToCLng("intKeihiKamoku", 0)
	        xintInputTani       = cfRequestToCLng("intTani", 0)
        End If
	    xintInputJisseki            = cfRequestToCLng("intInputJisseki", 0)
	    xintProductionControlMenu   = cfRequestToCLng("intProductionControlMenu", 0)
	    xintInput                   = cfRequestToCLng("intInput", 0)
	    xstrWorkDateTime            = cfRequestToCStr("strWorkDateTime")

	Case P_CON_SHORI_MODE_PAGEMOVE, P_CON_SHORI_MODE_UPDATE, P_CON_SHORI_MODE_WARNING
	'◆ページ遷移、更新処理、警告絞込◆
		apstrZaikoShimeYM	= cfRequestToCStr("hidZaikoShimeYM")
        apintZaikoKanriFlg  = cfRequestToCLng("intZaikoKanri", 0)

	    xstrHaikiDate    = cfRequestToCStr("strHaikiDate")
        xintHaikiTaisho  = cfRequestToCLng("intHaikiTaisho", 0)
	    xstrTenpoNm      = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
	    xstrBumonNm      = cfRequestToCStrWithBASP("strBumonNm", objBASP)
        xintInputTani    = cfRequestToCLng("intTani", 0)
        xHaikiWarningVal = cfRequestToCLng("lngHaikiWarningVal", 0)
        
	    xstrWorkDateTime = cfRequestToCStr("strWorkDateTime")
	    
		apstrDataList_Disp_Num	    = cfRequestToCStr("strDataList_Disp_Num")
		apstrDataList_Row_Num	    = cfRequestToCStr("strDataList_Row_Num")
		apstrDataList_Select_Riyu	= cfRequestToCStr("strDataList_Select_Riyu")
		apstrDataList_Input_Suryo	= cfRequestToCStr("strDataList_Input_Suryo")
		apstrDataList_Err_Warning   = cfRequestToCStr("strDataList_Err_Warning")

        If (apintOutputFlg = P_CON_SHORI_MODE_UPDATE) Then
		    aplngHaikiRiyuInit   = 0
        Else
		    aplngHaikiRiyuInit   = cfRequestToCLng("lngHaikiRiyuInit", 0)
        End If
		
		
	Case P_CON_SHORI_MODE_ROWADD
	'◆廃棄理由追加処理◆
		apstrZaikoShimeYM	= cfRequestToCStr("hidZaikoShimeYM")
        apintZaikoKanriFlg  = cfRequestToCLng("intZaikoKanri", 0)

	    xstrHaikiDate    = cfRequestToCStr("strHaikiDate")
        xintHaikiTaisho  = cfRequestToCLng("intHaikiTaisho", 0)
	    xstrTenpoNm      = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
	    xstrBumonNm      = cfRequestToCStrWithBASP("strBumonNm", objBASP)
        xintInputTani    = cfRequestToCLng("intTani", 0)
        xHaikiWarningVal = cfRequestToCLng("lngHaikiWarningVal", 0)

	    xstrWorkDateTime = cfRequestToCStr("strWorkDateTime")
	    
		apstrDataList_Disp_Num	    = cfRequestToCStr("strDataList_Disp_Num")
		apstrDataList_Row_Num	    = cfRequestToCStr("strDataList_Row_Num")
		apstrDataList_Select_Riyu	= cfRequestToCStr("strDataList_Select_Riyu")
		apstrDataList_Input_Suryo	= cfRequestToCStr("strDataList_Input_Suryo")
		apstrDataList_Err_Warning   = cfRequestToCStr("strDataList_Err_Warning")
		apstrDisp_Num	            = cfRequestToCStr("strDisp_Num")
		aplngHaikiRiyuInit          = cfRequestToCLng("lngHaikiRiyuInit", 0)
		
	End Select

	'-- ページ遷移による表示ページの制御用変数セット
	aplngDispPage			= cfRequestToCLng("lngDispPage", 0)			'-- 表示のページ数
	aplngMeisaiDispCnt		= cfRequestToCLng("lngMeisaiDispCnt", 0)	'-- 表示件数（明細セレクト）
	apintMeisaiAllCnt	    = cfRequestToCLng("intMeisaiAllCnt", 0)	    '-- 検索結果データ件数
    apstrShiborikomi        = cfRequestToCStr("strShiborikomi")         '-- 絞り込み条件
	
	Set objBASP = Nothing

End Sub

Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*	関数名		: Sub asMeisai_Search_ajaxMain
'*	機能概要	: データ取得、データ登録
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*			    : Rev 15.2.19 在庫締処理中チェックの追加 by 末永
'*              : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
    Dim xTemp
    Dim xRet
    Dim xstrZaikoShimeYM
    Dim xstrZaikoShimeYMNext2
	Dim xstrZaikoShimeJyokyoYM
	Dim xstrZaikoShimeJyokyoStatus

	'----------------------------------------------
	' 在庫締状況チェック ※明細表示または更新時のみ
	'----------------------------------------------
	If (apintOutputFlg = P_CON_SHORI_MODE_MEISAI) Or (apintOutputFlg = P_CON_SHORI_MODE_SEARCH) OR (apintOutputFlg = P_CON_SHORI_MODE_UPDATE) Then
		
		'在庫締状況を取得
		If Not(afGetZaikoShimeJyokyo(xstrZaikoShimeJyokyoYM, xstrZaikoShimeJyokyoStatus)) Then
			Exit Sub
		End If
		
		'明細表示時⇒変数に保持し、処理中の場合はエラーとする
		If (apintOutputFlg = P_CON_SHORI_MODE_MEISAI) Or (apintOutputFlg = P_CON_SHORI_MODE_SEARCH) Then
			apstrZaikoShimeJyokyoYM     = xstrZaikoShimeJyokyoYM
			apstrZaikoShimeJyokyoStatus = xstrZaikoShimeJyokyoStatus
			If (apstrZaikoShimeJyokyoStatus = "1") Then
				Call csOutputLogTxt(err.number, "asMeisai_Search_ajaxMain(meisai_ajax_search.asp):在庫締処理中のため検索結果を表示できません。", "Error", "tgf450")
				apintResult = P_CON_MEISAI_RESULT_ZAIKOSHIME
				Exit Sub
			End If
		End If
		
	End If

    '[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]を取得
    If Not(afGetHacchuBunruiBindBumonKubun(aplngLogonKigyoCd, apintHacchuBunruiBindBumonKubun)) Then
        Exit Sub
    End If
    '在庫締年月取得
    If Not afGetZaikoShimeGatsudo(aplngLogonKigyoCd, xstrZaikoShimeYM) Then
        Exit Sub
    End If
    xstrZaikoShimeYMNext2 = Left(cfFormatDateYMD(DateAdd("m", 2, xstrZaikoShimeYM & "/01")), 7)
    '・締年月の月度終了日・発注分類使用期間を取得
    Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, apdateHacchuBunruiUseDateFrom, xTemp)
    Call csGetGetudoDate(xstrZaikoShimeYMNext2, apintKessanDay, apintGatsudoFlg, xTemp, apdateHacchuBunruiUseDateTo)   
     		
	Select Case apintOutputFlg
	Case P_CON_SHORI_MODE_MEISAI, P_CON_SHORI_MODE_SEARCH
	'◆検索実行◆
        Call csCollectOperationLog("検索実行")
	    '----------------------------------------------
	    '　データ取得
	    '	- 在庫締チェック
	    '	- 店舗名称、部門名称
	    '   - 廃棄対象チェック
	    '   - 廃棄ﾜｰﾆﾝｸﾞ金額取得
	    '----------------------------------------------				
		If Not(afGetData_Meisai_Search()) Then 
			Exit Sub
		End If

		'----------------------------------------------
		'　ワークテーブルのデータ作成
		'----------------------------------------------				
		If Not(afCreateWK_Meisai_Search(aplngLogonKigyoCd,aplngTenpoCd)) Then 
			Exit Sub
		End If

	Case P_CON_SHORI_MODE_PAGEMOVE, P_CON_SHORI_MODE_ROWADD, P_CON_SHORI_MODE_UPDATE, P_CON_SHORI_MODE_WARNING
	'◆ページ遷移◆
		'--------------------------------------------------
		' ワークテーブル「廃棄入力」の更新
		'--------------------------------------------------
		If Not(afUpdateWK_HaikiNyuryoku(apstrSessionID, _
									xstrWorkDateTime, _
									apstrDataList_Disp_Num, _
									apstrDataList_Row_Num, _
									apstrDataList_Select_Riyu, _
									apstrDataList_Input_Suryo, _
									apstrDataList_Err_Warning, _
									apstrLogName)) Then
	
			Exit Sub
		End If


        If apintOutputFlg = P_CON_SHORI_MODE_ROWADD Then
	        '--------------------------------------------------
	        ' ワークテーブル「廃棄入力」の挿入
	        '--------------------------------------------------
	        If Not(afInsertWK_HaikiNyuryoku(apstrSessionID, _
								        xstrWorkDateTime, _
								        apstrDisp_Num, _
								        apstrLogName)) Then

		        Exit Sub
	        End If
        End If    

        If apintOutputFlg = P_CON_SHORI_MODE_UPDATE Then
	        '--------------------------------------------------
	        ' 更新処理
	        '--------------------------------------------------
	        xRet = afUpdateHaiki(apstrSessionID, _
							        xstrWorkDateTime, _
							        xstrHaikiDate, _
							        apintKessanDay, _
							        apintGatsudoFlg, _
							        apstrZaikoShimeYM, _
							        apblnConst_DebugMode)
            
            Select Case xRet
			Case "timeout"		'タイムアウト
		        apintResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		        Exit Sub
            Case "err"          '食材ループ外（トランザクション外）にてエラー発生 
		        apintResult = P_CON_MEISAI_RESULT_ERROR
		        Exit Sub
            Case "err_food"     '食材ループ内（トランザクション内）にてエラー発生
		        apintResult = P_CON_MEISAI_RESULT_ERROR_FOOD
		        Exit Sub
            Case "data_none"    '≪更新対象≫取得結果がデータ無し
		        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
		        Exit Sub
            Case "success"      '正常終了 
		        apintResult = P_CON_MEISAI_RESULT_UPDATE_SUCCESS
		        Exit Sub
            End Select		        
        End If    
    
	End Select


    '----------------------------------------------
    '　表示データ取得
    '----------------------------------------------				
    If Not (afCreateSQL()) Then 
	    Exit Sub
    End if

	apintResult = P_CON_MEISAI_RESULT_SUCCESS

	
End Sub


Function afGetData_Meisai_Search()
'************************************************************************
'*  関数名      : Function afGetData_Meisai_Search
'*  機能概要    : データ取得（在庫締、店舗名称、部門名称）
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.2  新規作成 by 内田
'*              : Rev 14.3.18  検索条件『入力単位』追加対応 by 内田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'*              : Rev 16.5.24  NOLOCKヒント追加 by 高木
'************************************************************************
    Dim xSql
    Dim xTenpoMstCnt
    Dim xTenpoMstTbl()
    Dim xParameterList
    Dim xResultCode

	afGetData_Meisai_Search = false
	
	'----------------------------------------------
	'　在庫締取得、締チェック
	'----------------------------------------------				
	If Not(afZaikoShimeChk(xstrHaikiDate)) Then 
		Exit Function
	End If
	
	Set xParameterList = New ParameterList

	'----------------------------------------------
	'　店舗名称取得
	'----------------------------------------------				
	If apstrwkComType <> CON_TENPO Then
	    If Not(afGetTenpo(aplngTenpoCd, xstrTenpoNm)) Then 
		    Exit Function
        End If
    Else
		aplngTenpoCd = Trim(Session("wk_BrcCD"))
        xstrTenpoNm = Trim(Session("wk_BrcName"))
	End If

	'----------------------------------------------
	'　部門名称取得
	'----------------------------------------------
	xstrBumonNm = ""
	If xintBumon = 0 Then
		xstrBumonNm = "未設定"
	Else
		If Not(afGetBumonNm(xstrBumonNm)) Then 
			Exit Function
		End If
	End If

	'----------------------------------------------
	'　廃棄対象チェック
	'----------------------------------------------
    xSql = "SELECT [店舗区分]"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND   [M_店舗].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTenpoMstCnt, xTenpoMstTbl, "afGetData_Meisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xintHaikiTaisho = P_CON_HAIKI_TAISHO_MENU Then
            '廃棄対象がメニューの場合
            If CLng(xTenpoMstTbl(0, 0)) = 1 or CLng(xTenpoMstTbl(0, 0)) = 2 Then
                '本部・配送部門はメニュー廃棄不可
		        Set xParameterList = Nothing
		        apintResult = P_CON_MEISAI_RESULT_TARGET_ERROR
		        Exit Function
	        End If
	    Else
	        xTenpoKbn = CLng(xTenpoMstTbl(0, 0))
        End If
		If xTenpoKbn = 2 Then
			xblnIsHaisouTenpo = True
		Else
			xblnIsHaisouTenpo = False
		End If
    Case SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
	    Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
	    Set xParameterList = Nothing
	    Exit Function
    End Select

    xHaikiWarningVal = 0
    If xintHaikiTaisho = P_CON_HAIKI_TAISHO_SHOKUZAI Then
        '廃棄対象が食材・半製品の場合、廃棄ﾜｰﾆﾝｸﾞ金額を取得
	    xParameterList.Clear()

	    '----------------------------------------------
	    '　廃棄ﾜｰﾆﾝｸﾞ金額取得
	    '----------------------------------------------
        xSql = "SELECT [廃棄ﾜｰﾆﾝｸﾞ金額]"
        xSql = xSql & " FROM [M_在庫入力支援設定] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_在庫入力支援設定].[企業CD] = ?"
        xSql = xSql & " AND   [M_在庫入力支援設定].[店舗CD] = 0"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

		xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xShienSetteiCnt, xShienSetteiList, "afGetData_Meisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Select Case xResultCode
		Case SQL_SUCCESS
            xHaikiWarningVal = Clng(xShienSetteiList(0, 0))
		Case SQL_DATA_NONE
            xHaikiWarningVal = 9999999
		Case Else
			'SQL_NG
			apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
	        Set xParameterList = Nothing
	        Exit Function
		End Select

    End If

	'----------------------------------------------
	'　廃棄理由初期値取得
	'----------------------------------------------
	If Not(afGetHaikiRiyuInit(aplngHaikiRiyuInit)) Then 
		Exit Function
	End If


    Set xParameterList = Nothing
    
    afGetData_Meisai_Search = true

End Function

Function afZaikoShimeChk(ByRef xstrHaikiDate)
'************************************************************************
'*  関数名      : Function afZaikoShimeChk
'*  機能概要    : 在庫管理対象期間を取得
'*  引数        : ByRef rProductionDate  : 廃棄日(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode	
	Dim xDateFrom
	Dim xDateTo
	Dim xTemp
	
	afZaikoShimeChk = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " LEFT(CONVERT(varchar, DATEADD(month, 1, [締年月] + '/01'), 111), 7)"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK)"	
	xSql = xSql & " WHERE M_在庫ｺﾝﾄﾛｰﾙ.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afZaikoShimeChk(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apstrZaikoShimeYM	= xTempTbl(0, 0)
		
        '次回在庫締日取得・在庫管理対象期間、開始日取得
        Call csGetGetudoDate(apstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, xDateFrom, apstrNextZaikoShimeDay)

        '在庫管理対象期間、終了日取得
        Call csGetGetudoDate(Format(dateadd("m", 1, apstrNextZaikoShimeDay),"yyyy/mm/dd"), apintKessanDay, apintGatsudoFlg, xTemp, xDateTo)


		'＜在庫締判定＞
        apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN
		If xDateFrom > xstrHaikiDate or xDateTo < xstrHaikiDate Then
		'-- 在庫締済みor在庫未締
            apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_OUT
		Else
            If apstrZaikoShimeYM = LEFT(xstrHaikiDate, 7) Then
                '締年月と廃棄日が同一(YYYY/MM)
                apintZaikoMonthFlg = P_CON_ZAIKO_THIS_MONTH
            Else
                apintZaikoMonthFlg = P_CON_ZAIKO_NEXT_MONTH
            End If
		End If			
				
		afZaikoShimeChk	= True
    Case SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
	
	Set xParameterList = Nothing
	
End Function


Function afGetTenpo(ByRef rTenpoCd, ByRef rTenpoNm)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗名称を取得
'*  引数        : ByRef rTenpoCd  : 選択店舗CD(OUT)
'*		        : ByRef rTenpoNm  : 選択店舗名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
		
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", aplngTenpoCd, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rTenpoCd	= xTempTbl(0,0)
		rTenpoNm	= xTempTbl(1,0)
		afGetTenpo = True
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetTenpo(meisai_ajax_search.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetBumonNm(ByRef rBumonNm)
'************************************************************************
'*  関数名      : Function afGetBumonNm
'*  機能概要    : 部門名称を取得
'*  引数        : ByRef rBumonNm  : 選択部門名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode

	afGetBumonNm = False

	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " [部門名称]"
	xSql = xSql & " FROM [M_部門] WITH (NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		xSql = xSql & " AND [部門CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)				'部門CD…Numeric(4, 0)

	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetBumonNm(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rBumonNm		= xTempTbl(0,0)
		afGetBumonNm	= True
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetBumonNm(meisai_ajax_search.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select

	Set xParameterList = Nothing

End Function

Function afGetHaikiRiyuInit(ByRef rHaikiRiyuCd)
'************************************************************************
'*  関数名      : Function afGetHaikiRiyuInit
'*  機能概要    : 廃棄理由初期値を取得
'*  引数        : ByRef rHaikiRiyuCd  : 廃棄理由CD(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode

	afGetHaikiRiyuInit = False

	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " [廃棄理由CD]"
	xSql = xSql & " FROM [M_廃棄理由] WITH (NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	xSql = xSql & " AND [初期表示ﾌﾗｸﾞ] = 1"

	If xintHaikiTaisho = P_CON_HAIKI_TAISHO_MENU Then
    	xSql = xSql & " AND   [M_廃棄理由].[廃棄区分] = 0"
    else
    	xSql = xSql & " AND   [M_廃棄理由].[廃棄区分] = 1"
	End If

	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHaikiRiyuInit(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rHaikiRiyuCd		= xTempTbl(0,0)
		afGetHaikiRiyuInit	= True
    Case SQL_DATA_NONE
        rHaikiRiyuCd = 0
		afGetHaikiRiyuInit	= True
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select

	Set xParameterList = Nothing

End Function



Function afCreateWK_Meisai_Search(vKigyoCd, vTenpoIndex)
'************************************************************************
'*	関数名		: Sub afCreateWK_Meisai_Search
'*  機能概要    : ワークテーブル作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2  新規作成 by 内田
'*              : Rev 14.3.18  検索条件『入力単位』追加対応 by 内田
'*              : Rev 15.8.31  業態メニュー運用処理バグ修正(join条件バグ修正) by tamura
'*				: Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.9.16  発注分類不具合対応および共通化対応 by 末永
'*              : Rev 16.1.29  No.15_021 生産管理(ベーカリー店舗内向け)廃棄理由の初期値設定対応 by 佐藤
'*              : Rev 16.5.24  NOLOCKヒント追加 by 高木
'*              : Rev 21.6.14  No.254 【保守対応】廃棄入力の検索時間（help-6798） タイムアウト秒数延長 by 鈴木
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 23.2.20   V2A9-104 食材マスタ自動削除プログラム構築 削除予定食材を非表示とする by 川上
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xIdx
Dim xPara
Dim xstrList
Dim xstrArrShokuzai
Dim xstrOrderByItems
Dim xRecipeRyo
Dim xJoinOrderBook
Dim xTenpoMenuCnt
Dim xTenpoMenuTbl()
Dim xstrArrMenuBunrui
Dim xintCnt
Dim xstrWKMenuBunrui
Dim xstrWKTblName_Judge
Dim xstrWKTblName_Key
Dim xstrWKTblName_Common
Dim xstrArrTemp
Dim xintWhereFlg
Dim xResultCode

'共通SQL関数用
Dim xObjArgument

	afCreateWK_Meisai_Search = false
	
	Set xParameterList = New ParameterList
	
	'----------------------------------------------
	'　ワークテーブルのデータ削除
	'----------------------------------------------
	xSql = ""	
	xSql = xSql & "DELETE FROM [WTG_廃棄入力]"
	xSql = xSql & " WHERE [作成日時] = ?"
	xSql = xSql & " AND [AspitID] = ?"
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	    '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID…Nvarchar(60)

	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afSearchLogic_RegistJyoken_Jyoken(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End If

	xParameterList.Clear()
	
	'----------------------------------------------
	'　ワークテーブルのデータ作成
	'----------------------------------------------
	If xintHaikiTaisho = P_CON_HAIKI_TAISHO_MENU Then
	    '廃棄対象がメニューの場合
	    '店舗ﾒﾆｭｰの存在チェック
	    xSql = "SELECT TOP 1 *"
	    xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = ?"
	    xSql = xSql & " AND   [M_店舗ﾒﾆｭｰ].[店舗CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
 
		xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTenpoMenuCnt, xTenpoMenuTbl, "afCreateWK_Meisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Select Case xResultCode
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
		Case Else
			'SQL_NG
			apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
			Set xParameterList = Nothing
			Exit Function
		End Select

    	xParameterList.Clear()


        'ワークデータ登録
		xSql = "INSERT INTO [WTG_廃棄入力] "
		xSql = xSql & "([作成日時]"
		xSql = xSql & ",[AspitID]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[企業名称]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[店舗名称]"
		xSql = xSql & ",[部門CD]"
		xSql = xSql & ",[部門名称]"
		xSql = xSql & ",[廃棄日]"
		xSql = xSql & ",[メニュー区分]"
		xSql = xSql & ",[メニューCD]"
		xSql = xSql & ",[メニュー名称]"
		xSql = xSql & ",[企業食材CD]"
		xSql = xSql & ",[企業食材名称]"
		xSql = xSql & ",[廃棄理由CD]"
		xSql = xSql & ",[単位]"
		xSql = xSql & ",[廃棄数量]"
		xSql = xSql & ",[廃棄単価]"
		xSql = xSql & ",[表示順]"
		xSql = xSql & ",[行番号]"
		xSql = xSql & ",[更新前廃棄理由CD]"
		xSql = xSql & ",[更新前廃棄数量]"
		xSql = xSql & ",[調理倍率]"
		xSql = xSql & ",[調理単位名称]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT"
		xSql = xSql & " ? AS 作成日時"
		xSql = xSql & ",? AS AspitID"
		Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時…Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID…Nvarchar(60)
		xSql = xSql & ",[M_店舗].[企業CD]"
		xSql = xSql & ",[M_企業].[企業名称]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & ",? AS 部門CD"
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			'選択部門CD…Numeric(4, 0)
		xSql = xSql & ",[M_部門].[部門名称]"
		xSql = xSql & ",? AS 廃棄日"
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		xSql = xSql & ",0 AS メニュー区分"
		xSql = xSql & ",[WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
		xSql = xSql & ",CASE WHEN [WK_ﾒﾆｭｰ].[新予約日] <= ? THEN [WK_ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] ELSE [WK_ﾒﾆｭｰ].[ﾒﾆｭｰ名称] END AS [メニュー名称]"
        Call xParameterList.AddVarchar(xstrHaikiDate, 10)	   	'新予約日…Varchar(10)
		xSql = xSql & ",'' AS 企業食材CD"
		xSql = xSql & ",'' AS 企業食材名称"
		xSql = xSql & ",ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄理由CD], ?) AS 廃棄理由CD"
        If (apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN) Then
        '在庫管理対象期間内
            Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)	'廃棄理由CD(初期値：マスタ)
        Else
        '在庫管理対象期間外
            Call xParameterList.AddNumeric(0, 2, 0)	                    '廃棄理由CD(初期値：0)
        End If

		xSql = xSql & ",'' AS 単位"
		xSql = xSql & ",ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄数量], 0) AS 廃棄数量"
		xSql = xSql & ",CASE WHEN ISNULL([WK_実績集計].[廃棄数量], 0) <> 0 THEN ROUND([WK_実績集計].[廃棄金額] / [WK_実績集計].[廃棄数量], 2) ELSE CASE WHEN [WK_ﾒﾆｭｰ].[新予約日] <= ? THEN [WK_ﾒﾆｭｰ].[新原価] ELSE [WK_ﾒﾆｭｰ].[原価] END END      AS [廃棄単価]"
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		xSql = xSql & ",dense_rank() over(order by [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD])  AS 表示順"
		xSql = xSql & ",row_number() over(partition by [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] order by ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄理由CD], 0)) AS 行番号"
		
        xSql = xSql & ",ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄理由CD], ?) AS 更新前廃棄理由CD"
        If (apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN) Then
        '在庫管理対象期間内
            Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)	'廃棄理由CD(初期値：マスタ)
        Else
        '在庫管理対象期間外
            Call xParameterList.AddNumeric(0, 2, 0)	                    '廃棄理由CD(初期値：0)
        End If

		xSql = xSql & ",ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄数量], 0) AS 更新前廃棄数量"
		xSql = xSql & ",0 AS 調理倍率 "
		xSql = xSql & ",'' AS 調理単位名称 "
		xSql = xSql & " FROM ([M_企業] WITH(NOLOCK)"

		'-- ◆[M_店舗]
		xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON ([M_店舗].[企業CD] = [M_企業].[企業CD])"
		
		'-- ◆[M_部門]
		xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
		xSql = xSql & " ON ([M_部門].[企業CD] = [M_店舗].[企業CD] "
		xSql = xSql & " AND [M_部門].[店舗CD] = [M_店舗].[店舗CD] "
		xSql = xSql & " AND [M_部門].[部門CD] = ?)"
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			'選択部門CD…Numeric(4, 0)

		'-- ◆[M_***ﾒﾆｭｰ]、[M_***ﾒﾆｭｰ部門]
		If xTenpoMenuCnt > 0 Then
		    '店舗ﾒﾆｭｰが存在する場合
		    xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ] AS WK_ﾒﾆｭｰ WITH(NOLOCK)"
		    xSql = xSql & " ON ([WK_ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ].[店舗CD] = [M_店舗].[店舗CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ].[予約日] <= ? "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ].[終了日] >= ?)"
		    Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		    Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		    
		    xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ部門] AS WK_ﾒﾆｭｰ部門 WITH(NOLOCK)"
		    xSql = xSql & " ON ([WK_ﾒﾆｭｰ].[企業CD] = [WK_ﾒﾆｭｰ部門].[企業CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ].[店舗CD] = [WK_ﾒﾆｭｰ部門].[店舗CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = CASE WHEN [WK_ﾒﾆｭｰ].[新予約日] <= ? "
            xSql = xSql & "                                       THEN [WK_ﾒﾆｭｰ].[新ﾒﾆｭｰ部門CD] ELSE [WK_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] END) "
            Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		Else
		    '店舗ﾒﾆｭｰが存在しない場合
		    xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ] AS WK_ﾒﾆｭｰ WITH(NOLOCK)"
		    xSql = xSql & " ON ([WK_ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ].[業態CD] = [M_店舗].[業態CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ].[予約日] <= ? "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ].[終了日] >= ?)"
		    Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		    Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		    
		    xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ部門] AS WK_ﾒﾆｭｰ部門 WITH(NOLOCK)"
		    xSql = xSql & " ON ([WK_ﾒﾆｭｰ部門].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ部門].[業態CD] = [WK_ﾒﾆｭｰ].[業態CD] "
		    xSql = xSql & " AND [WK_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = CASE WHEN [WK_ﾒﾆｭｰ].[新予約日] <= ? "
            xSql = xSql & "                                       THEN [WK_ﾒﾆｭｰ].[新ﾒﾆｭｰ部門CD] ELSE [WK_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD] END) "
            Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		End If


        'メニュー分類検索用データを結合(選択なしなら結合しない)
        For xintCnt = 1 to 2
            If xintCnt = 1 Then
                'メニュー分類1検索用データ
                xstrWKMenuBunrui = xstrMenuBunrui1
                xstrWKTblName_Judge = "WK_ﾒﾆｭｰ分類1_判断"
                xstrWKTblName_Key = "WK_ﾒﾆｭｰ分類1_KEY単位"
                xstrWKTblName_Common = "WK_ﾒﾆｭｰ分類1_共通" 
            Else
                'メニュー分類2検索用データ
                xstrWKMenuBunrui = xstrMenuBunrui2
                xstrWKTblName_Judge = "WK_ﾒﾆｭｰ分類2_判断"
                xstrWKTblName_Key = "WK_ﾒﾆｭｰ分類2_KEY単位"
                xstrWKTblName_Common = "WK_ﾒﾆｭｰ分類2_共通" 
            End If

	        If afIsExistSelect(xstrWKMenuBunrui) = 1 Then
	            xstrArrMenuBunrui = Split(xstrWKMenuBunrui, ",")
        	
        		'-- ◆[WK_ﾒﾆｭｰ分類_判断]
                xSql = xSql & " LEFT JOIN (SELECT DISTINCT 企業CD, KeyCD, ﾒﾆｭｰCD"
                xSql = xSql & " FROM [M_ﾒﾆｭｰ分類選択] WITH(NOLOCK)"
                xSql = xSql & " WHERE 企業CD = ?"
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
                xSql = xSql & " AND   ﾒﾆｭｰ分類区分 = " & xintCnt
	            If xTenpoMenuCnt > 0 Then
	                '店舗ﾒﾆｭｰが存在する場合
                    xSql = xSql & " AND   Key区分 = 0"
                    xSql = xSql & ") AS " & xstrWKTblName_Judge
                    xSql = xSql & " ON ([" & xstrWKTblName_Judge & "].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
                    xSql = xSql & " AND [" & xstrWKTblName_Judge & "].[KeyCD] = [WK_ﾒﾆｭｰ].[店舗CD] "
                    xSql = xSql & " AND [" & xstrWKTblName_Judge & "].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD])"
	            Else
	                '店舗ﾒﾆｭｰが存在しない場合
                    xSql = xSql & " AND   Key区分 = 1"
                    xSql = xSql & ") AS " & xstrWKTblName_Judge
                    xSql = xSql & " ON ([" & xstrWKTblName_Judge & "].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
                    xSql = xSql & " AND [" & xstrWKTblName_Judge & "].[KeyCD] = [WK_ﾒﾆｭｰ].[業態CD]"
                    xSql = xSql & " AND [" & xstrWKTblName_Judge & "].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD])"
	            End If
        	    
        		'-- ◆[WK_ﾒﾆｭｰ分類_KEY単位]
                xSql = xSql & " LEFT JOIN (SELECT DISTINCT 企業CD, KeyCD, ﾒﾆｭｰCD"
                xSql = xSql & " FROM [M_ﾒﾆｭｰ分類選択] WITH(NOLOCK)"
                xSql = xSql & " WHERE 企業CD = ?"
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
                xSql = xSql & " AND   ﾒﾆｭｰ分類区分 = " & xintCnt
	            If xTenpoMenuCnt > 0 Then
	                '店舗ﾒﾆｭｰが存在する場合
                    xSql = xSql & " AND   Key区分 = 0"
                    xSql = xSql & " AND   ﾒﾆｭｰ分類CD IN ("
                    For xIdx = 0 To UBound(xstrArrMenuBunrui)
                        If xIdx = 0 Then
	                        xSql = xSql & "?"
	                    Else
	                        xSql = xSql & ", ?"
                        End If
    	                Call xParameterList.AddNumeric(Trim(xstrArrMenuBunrui(xIdx)), 4, 0)		'ﾒﾆｭｰ分類CD:Numeric(4, 0)
                    Next
                    xSql = xSql & ")) AS " & xstrWKTblName_Key
                    xSql = xSql & " ON ([" & xstrWKTblName_Key & "].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
                    xSql = xSql & " AND [" & xstrWKTblName_Key & "].[KeyCD] = [WK_ﾒﾆｭｰ].[店舗CD]"
                    xSql = xSql & " AND [" & xstrWKTblName_Key & "].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD])"
	            Else
	                '店舗ﾒﾆｭｰが存在しない場合
                    xSql = xSql & " AND   Key区分 = 1"
                    xSql = xSql & " AND   ﾒﾆｭｰ分類CD IN ("
                    For xIdx = 0 To UBound(xstrArrMenuBunrui)
                        If xIdx = 0 Then
	                        xSql = xSql & "?"
	                    Else
	                        xSql = xSql & ", ?"
                        End If
    	                Call xParameterList.AddNumeric(Trim(xstrArrMenuBunrui(xIdx)), 4, 0)		'ﾒﾆｭｰ分類CD:Numeric(4, 0)
                    Next
                    xSql = xSql & ")) AS " & xstrWKTblName_Key
                    xSql = xSql & " ON ([" & xstrWKTblName_Key & "].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
                    xSql = xSql & " AND [" & xstrWKTblName_Key & "].[KeyCD] = [WK_ﾒﾆｭｰ].[業態CD]"
                    xSql = xSql & " AND [" & xstrWKTblName_Key & "].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD])"
	            End If
            
        		'-- ◆[WK_ﾒﾆｭｰ分類_共通]
                xSql = xSql & " LEFT JOIN (SELECT DISTINCT 企業CD, KeyCD, ﾒﾆｭｰCD"
                xSql = xSql & " FROM [M_ﾒﾆｭｰ分類選択] WITH(NOLOCK)"
                xSql = xSql & " WHERE 企業CD = ?"
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
                xSql = xSql & " AND   ﾒﾆｭｰ分類区分 = " & xintCnt
                xSql = xSql & " AND   Key区分 = 2"
                xSql = xSql & " AND   ﾒﾆｭｰ分類CD IN ("
                For xIdx = 0 To UBound(xstrArrMenuBunrui)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
	                Call xParameterList.AddNumeric(Trim(xstrArrMenuBunrui(xIdx)), 4, 0)		'ﾒﾆｭｰ分類CD:Numeric(4, 0)
                Next
                xSql = xSql & ")) AS " & xstrWKTblName_Common
                xSql = xSql & " ON ([" & xstrWKTblName_Common & "].[企業CD] = [WK_ﾒﾆｭｰ].[企業CD] "
	            If xTenpoMenuCnt > 0 Then
	                '店舗ﾒﾆｭｰが存在する場合
                    xSql = xSql & " AND [" & xstrWKTblName_Common & "].[KeyCD] = [WK_ﾒﾆｭｰ].[店舗CD]"
	            Else
	                '店舗ﾒﾆｭｰが存在しない場合
                    xSql = xSql & " AND [" & xstrWKTblName_Common & "].[KeyCD] = [WK_ﾒﾆｭｰ].[業態CD]"
	            End If
                xSql = xSql & " AND [" & xstrWKTblName_Common & "].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD])"
            End If
        Next

        '入力済みの廃棄実績
		'-- ◆[WK_実績集計]
        xSql = xSql & " LEFT JOIN (SELECT [WK_ﾒﾆｭｰ廃棄].[ﾒﾆｭｰCD] "
        xSql = xSql & "       ,[WK_ﾒﾆｭｰ廃棄].[廃棄数量]"
        xSql = xSql & "       ,[WK_食材廃棄].[廃棄金額]"
        xSql = xSql & " FROM (SELECT [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] "
        xSql = xSql & "           ,SUM([G_ﾒﾆｭｰ廃棄F].[廃棄数量]) AS [廃棄数量] "
        xSql = xSql & "     FROM [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)  "
        xSql = xSql & "     WHERE [G_ﾒﾆｭｰ廃棄F].[企業CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[店舗CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[部門CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[廃棄日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] = 0"
        xSql = xSql & "     GROUP BY [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD]) AS WK_ﾒﾆｭｰ廃棄 "
        xSql = xSql & " LEFT JOIN (SELECT [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] "
        xSql = xSql & "           ,SUM([G_食材廃棄F].[廃棄金額]) AS [廃棄金額] "
        xSql = xSql & "     FROM [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)  "
        xSql = xSql & " 	LEFT JOIN [G_食材廃棄F] WITH(NOLOCK) "
        xSql = xSql & "         ON ([G_食材廃棄F].[企業CD] = [G_ﾒﾆｭｰ廃棄F].[企業CD] "
        xSql = xSql & "         AND [G_食材廃棄F].[店舗CD] = [G_ﾒﾆｭｰ廃棄F].[店舗CD] "
        xSql = xSql & "         AND [G_食材廃棄F].[部門CD] = [G_ﾒﾆｭｰ廃棄F].[部門CD] "
        xSql = xSql & "         AND [G_食材廃棄F].[廃棄日] = [G_ﾒﾆｭｰ廃棄F].[廃棄日] "
        xSql = xSql & "         AND [G_食材廃棄F].[ﾒﾆｭｰ区分] = [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] "
        xSql = xSql & "         AND [G_食材廃棄F].[ﾒﾆｭｰCD] = [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] "
        xSql = xSql & "         AND [G_食材廃棄F].[廃棄理由CD] = [G_ﾒﾆｭｰ廃棄F].[廃棄理由CD])"
        xSql = xSql & "     WHERE [G_ﾒﾆｭｰ廃棄F].[企業CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[店舗CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[部門CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[廃棄日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] = 0"
        xSql = xSql & "     GROUP BY [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD]) AS WK_食材廃棄 "
        xSql = xSql & "     ON [WK_ﾒﾆｭｰ廃棄].[ﾒﾆｭｰCD] = [WK_食材廃棄].[ﾒﾆｭｰCD] "
        xSql = xSql & ")  AS WK_実績集計"
        xSql = xSql & " ON ([WK_実績集計].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD]) "

		'-- ◆[G_ﾒﾆｭｰ廃棄F]
	    xSql = xSql & " LEFT JOIN [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)"
	    xSql = xSql & " ON ([G_ﾒﾆｭｰ廃棄F].[企業CD] = [M_店舗].[企業CD] "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[店舗CD] = [M_店舗].[店舗CD] "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[部門CD] = ? "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[廃棄日] = ? "
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[廃棄数量] <> 0 "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] = 0))"

		'-- ◆取得条件
	    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
	    xSql = xSql & " AND   [M_店舗].[店舗CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

		If xTenpoMenuCnt > 0 Then
		    '店舗ﾒﾆｭｰが存在する場合
	        xSql = xSql & " AND (EXISTS "
	        xSql = xSql & "(SELECT * "
	        xSql = xSql & " FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_店舗ﾚｼﾋﾟ].[企業CD]"
	        xSql = xSql & " AND   [M_店舗].[店舗CD] = [M_店舗ﾚｼﾋﾟ].[店舗CD]"
	        xSql = xSql & " AND   [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = '0'"
	        xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD])"
	        xSql = xSql & " OR EXISTS "
	        xSql = xSql & "(SELECT * "
	        xSql = xSql & " FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_ﾚｼﾋﾟ].[企業CD]"
	        xSql = xSql & " AND   [M_店舗].[業態CD] = [M_ﾚｼﾋﾟ].[業態CD]"
	        xSql = xSql & " AND   [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0"
	        xSql = xSql & " AND   [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 1"
	        xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD]))"
        Else
	        xSql = xSql & " AND EXISTS "
	        xSql = xSql & "(SELECT * "
	        xSql = xSql & " FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_ﾚｼﾋﾟ].[企業CD]"
	        xSql = xSql & " AND   [M_店舗].[業態CD] = [M_ﾚｼﾋﾟ].[業態CD]"
	        xSql = xSql & " AND   [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0"        'メニュー
	        xSql = xSql & " AND   [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] IN (0, 1)"
	        xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD])"
        End If

		'-- ◆ﾒﾆｭｰｸﾞﾙｰﾌﾟ
        If afIsExistSelect(xstrMenuGroup) = 1 Then
            xstrArrTemp = Split(xstrMenuGroup, ",")
            
            xSql = xSql & " AND   [WK_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD:Numeric(4, 0)
            Next
            xSql = xSql & ") "
        End If

		'-- ◆ﾒﾆｭｰ部門
        If afIsExistSelect(xstrMenuBumon) = 1 Then
            xstrArrTemp = Split(xstrMenuBumon, ",")
            
            xSql = xSql & " AND   [WK_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] IN ("
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'ﾒﾆｭｰ部門CD:Numeric(4, 0)
            Next
            xSql = xSql & ") "
        End If

		'-- ◆ﾒﾆｭｰ分類1
        If afIsExistSelect(xstrMenuBunrui1) = 1 Then
            xSql = xSql & " AND   CASE WHEN ISNULL([WK_ﾒﾆｭｰ分類1_判断].[企業CD], 0) = 0"
            xSql = xSql & "       THEN [WK_ﾒﾆｭｰ分類1_共通].[ﾒﾆｭｰCD] "
            xSql = xSql & "       ELSE [WK_ﾒﾆｭｰ分類1_KEY単位].[ﾒﾆｭｰCD] "
            xSql = xSql & "       END IS NOT NULL "
        End If

		'-- ◆ﾒﾆｭｰ分類2
        If afIsExistSelect(xstrMenuBunrui2) = 1 Then
            xSql = xSql & " AND   CASE WHEN ISNULL([WK_ﾒﾆｭｰ分類2_判断].[企業CD], 0)  = 0"
            xSql = xSql & "       THEN [WK_ﾒﾆｭｰ分類2_共通].[ﾒﾆｭｰCD] "
            xSql = xSql & "       ELSE [WK_ﾒﾆｭｰ分類2_KEY単位].[ﾒﾆｭｰCD] "
            xSql = xSql & "       END IS NOT NULL "
        End If

		'-- ◆ﾒﾆｭｰCD
        Select Case xintMenuKbn 
        Case P_CON_MEISAI_MENU_VALUE
            '値指定
            If xstrMenuCd_From <> "" Then
                xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = ? "
		        Call xParameterList.AddVarchar(xstrMenuCd_From, 20)   	    'メニューCD…Varchar(20, 0)
            End If

        Case P_CON_MEISAI_MENU_VALUES
            '複数指定
            If xstrMenuCd_From <> "" Then
                xstrArrTemp = Split(xstrMenuCd_From, ",")
                
                xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] IN ("
                For xIdx = 0 To UBound(xstrArrTemp)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
    		        Call xParameterList.AddVarchar(Trim(xstrArrTemp(xIdx)), 20)		'メニューCD…Varchar(20, 0)
                Next
                xSql = xSql & ") "
            End If
            
        Case P_CON_MEISAI_MENU_FRONTMATCH
            '前方一致
            If xstrMenuCd_From <> "" Then
                xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] LIKE ? "
		        Call xParameterList.AddVarchar(xstrMenuCd_From & "%", 21)   	    'メニューCD…Varchar(20, 0)
            End If

        Case P_CON_MEISAI_MENU_FANGE
            '範囲指定
            If xstrMenuCd_From <> "" Then
                xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] >= ? "
		        Call xParameterList.AddVarchar(xstrMenuCd_From, 20)            	    'メニューCD…Varchar(20, 0)
            End If

            If xstrMenuCd_To <> "" Then
                xSql = xSql & " AND   [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD] <= ? "
		        Call xParameterList.AddVarchar(xstrMenuCd_To, 20)            	    'メニューCD…Varchar(20, 0)
            End If
        End Select

		'-- ◆ﾒﾆｭｰ名称
        If xstrMenuNm <> "" Then
            xSql = xSql & " AND   CASE WHEN [WK_ﾒﾆｭｰ].[新予約日] <= ? "
    		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	                '選択廃棄日…Varchar(10, 0)
            xSql = xSql & "       THEN [WK_ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] "
            xSql = xSql & "       ELSE [WK_ﾒﾆｭｰ].[ﾒﾆｭｰ名称] "
            xSql = xSql & "       END LIKE ? "
	        Call xParameterList.AddVarchar("%" & xstrMenuNm & "%", 50)   	        'ﾒﾆｭｰ名称…Varchar(50, 0)
        End If

		'-- ◆入力実績
        If xintInputJisseki <> 0 Then
	        xSql = xSql & " AND EXISTS "
	        xSql = xSql & "(SELECT * "
	        xSql = xSql & " FROM [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [G_ﾒﾆｭｰ廃棄F].[企業CD] = ?"
	        xSql = xSql & " AND   [G_ﾒﾆｭｰ廃棄F].[店舗CD] = ?"
	        xSql = xSql & " AND   [G_ﾒﾆｭｰ廃棄F].[部門CD] = ?"
	        xSql = xSql & " AND   [G_ﾒﾆｭｰ廃棄F].[廃棄日] >= LEFT(CONVERT(varchar, DATEADD(Month, -?, ?), 111), 7)"
    	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
    	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			    '店舗CD:Numeric(4, 0)
    		Call xParameterList.AddNumeric(xintBumon, 4, 0)			        '選択部門CD:Numeric(4, 0)
    		Call xParameterList.AddNumeric(xintInputJisseki, 2, 0) 	        '入力実績:Numeric(2, 0)
    		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	        '選択廃棄日:Varchar(10, 0)
	        xSql = xSql & " AND   [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] = 0"
	        xSql = xSql & " AND   [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD])"
        End If

		'-- ◆生産管理ﾒﾆｭｰ
        Select Case xintProductionControlMenu
        Case P_CON_PRODUCTION_CONTROL_PLANNING_DATA_ON  '-- 廃棄日に計画入力ありのﾒﾆｭｰのみ表示

	        xSql = xSql & " AND EXISTS "
	        xSql = xSql & "(SELECT * "
	        xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = ?"
	        xSql = xSql & " AND   [C_日別生産計画F].[店舗CD] = ?"
	        xSql = xSql & " AND   [C_日別生産計画F].[年月日] = ?"
    	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
    	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			    '店舗CD:Numeric(4, 0)
    		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	        '選択廃棄日:Varchar(10, 0)
	        xSql = xSql & " AND   [C_日別生産計画F].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
	        xSql = xSql & " AND  ([C_日別生産計画F].[持込み数] > 0 OR [C_日別生産計画F].[店内生産数] > 0))"

        Case P_CON_PRODUCTION_CONTROL_RESULTS_DATA_ON   '-- 廃棄日に実績入力ありのﾒﾆｭｰのみ表示
        
	        xSql = xSql & " AND EXISTS "
	        xSql = xSql & "(SELECT * "
	        xSql = xSql & " FROM [C_日別生産実績F] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [C_日別生産実績F].[企業CD] = ?"
	        xSql = xSql & " AND   [C_日別生産実績F].[店舗CD] = ?"
	        xSql = xSql & " AND   [C_日別生産実績F].[年月日] = ?"
    	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
    	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			    '店舗CD:Numeric(4, 0)
    		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	        '選択廃棄日:Varchar(10, 0)
	        xSql = xSql & " AND   [C_日別生産実績F].[ﾒﾆｭｰCD] = [WK_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
	        xSql = xSql & " AND  ([C_日別生産実績F].[持込み数] > 0 OR [C_日別生産実績F].[店内生産数] > 0))"

        Case Else   '-- 指定無し

        End Select

		'-- ◆入力
        If xintInput = P_CON_MEISAI_DATA_INPUT Then
            '有りの場合
	        xSql = xSql & " AND   [WK_実績集計].[ﾒﾆｭｰCD] IS NOT NULL"
        ElseIf xintInput = P_CON_MEISAI_DATA_NONE Then
            '無しの場合
	        xSql = xSql & " AND   [WK_実績集計].[ﾒﾆｭｰCD] IS NULL"
        End If

    Else
	    '廃棄対象が食材の場合
        '共通SQL関数用オブジェクト生成
        Set xObjArgument = New Argument_TenpoShiyoShokuzai

        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
        xObjArgument.Select_BaikaItem = True
        
        'ワークデータ登録
		xSql = "INSERT INTO [WTG_廃棄入力] "
		xSql = xSql & "([作成日時]"
		xSql = xSql & ",[AspitID]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[企業名称]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[店舗名称]"
		xSql = xSql & ",[部門CD]"
		xSql = xSql & ",[部門名称]"
		xSql = xSql & ",[廃棄日]"
		xSql = xSql & ",[メニュー区分]"
		xSql = xSql & ",[メニューCD]"
		xSql = xSql & ",[メニュー名称]"
		xSql = xSql & ",[企業食材CD]"
		xSql = xSql & ",[企業食材名称]"
		xSql = xSql & ",[廃棄理由CD]"
		xSql = xSql & ",[単位]"
		xSql = xSql & ",[廃棄数量]"
		xSql = xSql & ",[廃棄単価]"
		xSql = xSql & ",[表示順]"
		xSql = xSql & ",[行番号]"
		xSql = xSql & ",[更新前廃棄理由CD]"
		xSql = xSql & ",[更新前廃棄数量]"
		xSql = xSql & ",[調理倍率]"
		xSql = xSql & ",[調理単位名称]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT"
		xSql = xSql & " ? AS 作成日時"
		xSql = xSql & ",? AS AspitID"
		Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時…Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID…Nvarchar(60)
		xSql = xSql & ",[WK_食材一覧].[企業CD]"
		xSql = xSql & ",[WK_食材一覧].[企業名称]"
		xSql = xSql & ",[WK_食材一覧].[店舗CD]"
		xSql = xSql & ",[WK_食材一覧].[店舗名称]"
		xSql = xSql & ",? AS 部門CD"
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			'選択部門CD…Numeric(4, 0)
		xSql = xSql & ",[M_部門].[部門名称]"
		xSql = xSql & ",? AS 廃棄日"
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		xSql = xSql & ",CASE WHEN [WK_食材一覧].[半製品区分] = 1 THEN 1 ELSE 2 END AS メニュー区分"
		xSql = xSql & ",'' AS メニューCD"
		xSql = xSql & ",'' AS メニュー名称"
		xSql = xSql & ",[WK_食材一覧].[企業食材CD]"
		xSql = xSql & ",CASE WHEN ISNULL([WK_食材一覧].[規格], '') <> '' THEN [WK_食材一覧].[企業食材名称] + '【' + [WK_食材一覧].[規格] + '】' ELSE [WK_食材一覧].[企業食材名称] END AS 企業食材名称"
		xSql = xSql & ",CASE WHEN [WK_食材一覧].[半製品区分] = 1 THEN ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄理由CD], ?) ELSE ISNULL([G_食材廃棄F].[廃棄理由CD], ?) END AS 廃棄理由CD"

        If (apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN) Then
        '在庫管理対象期間内
            Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)	'廃棄理由CD(初期値：マスタ)
            Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)	'廃棄理由CD(初期値：マスタ)
        Else
        '在庫管理対象期間外
            Call xParameterList.AddNumeric(0, 2, 0)	                    '廃棄理由CD(初期値：0)
            Call xParameterList.AddNumeric(0, 2, 0)	                    '廃棄理由CD(初期値：0)
        End If		
    
        xSql = xSql & ",[M_単位].[単位名称]"
		xSql = xSql & ",CASE WHEN [WK_食材一覧].[半製品区分] = 1 THEN ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄数量], 0) ELSE ISNULL([G_食材廃棄F].[廃棄数量], 0) END AS 廃棄数量"
'廃棄単価Start
        xSql = xSql & ",CASE WHEN ISNULL([WK_実績集計].[廃棄数量], 0) <> 0 THEN CASE WHEN [WK_食材一覧].[半製品区分] = 1 THEN ROUND([WK_実績集計].[廃棄金額] / [WK_実績集計].[廃棄数量], 2) ELSE [WK_実績集計].[廃棄単価] END ELSE "
        If apintZaikoMonthFlg = P_CON_ZAIKO_THIS_MONTH Then
            xSql = xSql & " CASE WHEN ISNULL([G_在庫F].[当月末最終仕入日], '') <> '' THEN "
            xSql = xSql & "     [G_在庫F].[当月末最終仕入単価] "
        Else
            xSql = xSql & " CASE WHEN ISNULL([G_在庫F].[翌月末最終仕入日], '') <> '' THEN "
            xSql = xSql & " [G_在庫F].[翌月末最終仕入単価] "
        End If
		xSql = xSql & " ELSE " & cfGetSqlHaikiNyuryokuMasterTanka(CStr(xstrHaikiDate), xTenpoKbn) & " END END AS 廃棄単価"
'廃棄単価End
		If xlngRequest = 0 Or xlngRequest = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Or xlngRequest = G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY Then
		    '発注分類選択無し
		    xSql = xSql & ",dense_rank() over(order by [WK_食材一覧].[大分類CD],[WK_食材一覧].[中分類CD],[WK_食材一覧].[企業食材CD])  AS 表示順"
		Else
		    '発注分類選択有り
		    xSql = xSql & ",dense_rank() over(order by [優先順位],[WK_食材一覧].[大分類CD],[WK_食材一覧].[中分類CD],[WK_食材一覧].[企業食材CD])  AS 表示順"
		End If
	    xSql = xSql & ",row_number() over(partition by [WK_食材一覧].[企業食材CD] order by ISNULL([G_食材廃棄F].[廃棄理由CD], 0)) AS 行番号"
		xSql = xSql & ",CASE WHEN [WK_食材一覧].[半製品区分] = 1 THEN ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄理由CD], ?) ELSE ISNULL([G_食材廃棄F].[廃棄理由CD], ?) END AS 更新前廃棄理由CD"
        If (apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN) Then
        '在庫管理対象期間内
            Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)	'廃棄理由CD(初期値：マスタ)
            Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)	'廃棄理由CD(初期値：マスタ)
        Else
        '在庫管理対象期間外
            Call xParameterList.AddNumeric(0, 2, 0)	                    '廃棄理由CD(初期値：0)
            Call xParameterList.AddNumeric(0, 2, 0)	                    '廃棄理由CD(初期値：0)
        End If
		
    
        xSql = xSql & ",CASE WHEN [WK_食材一覧].[半製品区分] = 1 THEN ISNULL([G_ﾒﾆｭｰ廃棄F].[廃棄数量], 0) ELSE ISNULL([G_食材廃棄F].[廃棄数量], 0) END AS 更新前廃棄数量"
		xSql = xSql & ",[WK_食材一覧].[調理倍率] "
		xSql = xSql & ",[調理単位].[単位名称] "

		xSql = xSql & " FROM ("
		xSql = xSql & "		SELECT * FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"

		'-- ◆取得条件
 		xSql = xSql & "     WHERE [WK_食材一覧].[企業CD] = ? "
		xSql = xSql & "     AND   [WK_食材一覧].[店舗CD] = ? "
		xSql = xSql & "     AND   [WK_食材一覧].[開始日] <= ? "
		xSql = xSql & "     AND   [WK_食材一覧].[終了日] > ? "
		xSql = xSql & "     AND CASE WHEN [WK_食材一覧].[取扱終了日_在庫] < [WK_食材一覧].[取扱終了日]"
		xSql = xSql & "              THEN [WK_食材一覧].[取扱終了日_在庫]"
		xSql = xSql & "              ELSE [WK_食材一覧].[取扱終了日]"
		xSql = xSql & "          END >= ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		'店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	'選択廃棄日…Varchar(10, 0)
		xSql = xSql & "     AND   (  (    [WK_食材一覧].[半製品区分] = 0 "
		xSql = xSql & "               AND [WK_食材一覧].[ロス管理対象区分] <> 0) "
		xSql = xSql & "            OR(    [WK_食材一覧].[半製品区分] = 1 "
		If xblnIsHaisouTenpo Then 
			xSql = xSql & "                    ))"	
		Else
			xSql = xSql & "               AND (   [WK_食材一覧].[ロス管理対象区分] <> 0 "
			xSql = xSql & "                    OR ([WK_食材一覧].[配送部門CD] = 0 "
			xSql = xSql & "                    AND [WK_食材一覧].[配送区分] = 0)))) "		
		End If
		'削除予定食材は除外
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_企業食材]"
        xSql = xSql & " WHERE [M_企業食材].[企業CD] = [WK_食材一覧].[企業CD]"
        xSql = xSql & " AND [M_企業食材].[企業食材CD] = [WK_食材一覧].[企業食材CD]"
        xSql = xSql & " AND ISNULL([M_企業食材].[削除予定日付], '9999/99/99') = '9999/99/99'"
        xSql = xSql & ")"
		'-- ◆対象食材
        If xintTaishoShokuzai = P_CON_TAISHO_SHOKUZAI_ALL Then
            '対象食材が「全て」
    	    xSql = xSql & " AND ([WK_食材一覧].[半製品区分] = 0 "
    	    xSql = xSql & "     OR [WK_食材一覧].[半製品区分] = 1)"
        ElseIf xintTaishoShokuzai = P_CON_TAISHO_SHOKUZAI_SHOKUZAI Then
            '対象食材が「食材のみ」
    	    xSql = xSql & " AND  [WK_食材一覧].[半製品区分] = 0 "
        Else
            '対象食材が「半製品のみ」
    	    xSql = xSql & " AND  [WK_食材一覧].[半製品区分] = 1 "
        End If

		'-- ◆大分類
        If afIsExistSelect(xintDaiBunrui) = 1 Then
	        xSql = xSql & " AND   [WK_食材一覧].[大分類CD] = ?"
            Call xParameterList.AddNumeric(xintDaiBunrui, 4, 0)		'大分類CD:Numeric(4, 0)
        End If

		'-- ◆中分類
        If afIsExistSelect(xlngChuBunrui) = 1 Then
	        xSql = xSql & " AND   [WK_食材一覧].[中分類CD] = ?"
            Call xParameterList.AddNumeric(CLng(Right(xlngChuBunrui, 4)), 4, 0)		'中分類CD:Numeric(4, 0)
        End If

		'-- ◆食材CD
        Select Case xintShokuzaiKbn 
        Case P_CON_MEISAI_SYOKUZAI_VALUE
            '値指定
            If xstrShokuzaiCd_From <> "" Then
                xSql = xSql & " AND   [WK_食材一覧].[企業食材CD] = ? "
		        Call xParameterList.AddVarchar(xstrShokuzaiCd_From, 13)   	    '企業食材CD…Varchar(13, 0)
            End If

        Case P_CON_MEISAI_SYOKUZAI_VALUES
            '複数指定
            If xstrShokuzaiCd_From <> "" Then
                xstrArrTemp = Split(xstrShokuzaiCd_From, ",")
                
                xSql = xSql & " AND   [WK_食材一覧].[企業食材CD] IN ("
                For xIdx = 0 To UBound(xstrArrTemp)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
    		        Call xParameterList.AddVarchar(Trim(xstrArrTemp(xIdx)), 13)	    '企業食材CD…Varchar(13, 0)
                Next
                xSql = xSql & ") "
            End If
            
        Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
            '前方一致
            If xstrShokuzaiCd_From <> "" Then
                xSql = xSql & " AND   [WK_食材一覧].[企業食材CD] LIKE ? "
		        Call xParameterList.AddVarchar(xstrShokuzaiCd_From & "%", 14)   	'企業食材CD…Varchar(13, 0)
            End If
            
        Case P_CON_MEISAI_SYOKUZAI_FANGE
            '範囲指定
            If xstrShokuzaiCd_From <> "" Then
                xSql = xSql & " AND   [WK_食材一覧].[企業食材CD] >= ? "
		        Call xParameterList.AddVarchar(xstrShokuzaiCd_From, 13)            	'企業食材CD…Varchar(13, 0)
            End If

            If xstrShokuzaiCd_To <> "" Then
                xSql = xSql & " AND   [WK_食材一覧].[企業食材CD] <= ? "
		        Call xParameterList.AddVarchar(xstrShokuzaiCd_To, 13)            	'企業食材CD…Varchar(13, 0)
            End If
        End Select

	    '-- ●[食材名称]
        IF (xstrShokuzaiNm <> "") Then
		    xSql = xSql & " AND ([WK_食材一覧].[企業食材名称] LIKE ? "
		    xSql = xSql & "	OR   [WK_食材一覧].[企業食材ｶﾅ名称] LIKE ?) "
		    Call xParameterList.AddVarchar("%" & xstrShokuzaiNm & "%", 50)          '企業食材CD…Varchar(50, 0)
		    Call xParameterList.AddVarchar("%" & xstrShokuzaiNm & "%", 50)          '企業食材CD…Varchar(50, 0)
        End If

		'-- ◆入力実績
        If xintInputJisseki <> 0 Then
	        xSql = xSql & " AND EXISTS "
	        xSql = xSql & "(SELECT * "
	        xSql = xSql & " FROM [G_食材廃棄F] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [G_食材廃棄F].[企業CD] = ?"
	        xSql = xSql & " AND   [G_食材廃棄F].[店舗CD] = ?"
	        xSql = xSql & " AND   [G_食材廃棄F].[部門CD] = ?"
	        xSql = xSql & " AND   [G_食材廃棄F].[廃棄日] >= LEFT(CONVERT(varchar, DATEADD(Month, -?, ?), 111), 7)"
    	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
    	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			    '店舗CD:Numeric(4, 0)
    		Call xParameterList.AddNumeric(xintBumon, 4, 0)			        '選択部門CD…Numeric(4, 0)
    		Call xParameterList.AddNumeric(xintInputJisseki, 2, 0) 	        '入力実績:Numeric(2, 0)
    		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	        '選択廃棄日…Varchar(10, 0)
	        xSql = xSql & " AND   [G_食材廃棄F].[ﾒﾆｭｰ区分] IN (1, 2)"
	        
	        xSql = xSql & " AND   CASE WHEN [G_食材廃棄F].[ﾒﾆｭｰ区分] = 1"
	        xSql = xSql & "            THEN [G_食材廃棄F].[ﾒﾆｭｰCD]"
	        xSql = xSql & "            ELSE [G_食材廃棄F].[企業食材CD]"
	        xSql = xSql & "       END = [WK_食材一覧].[企業食材CD])"
        End If

		xSql = xSql & " ) AS WK_食材一覧"

		'-- ◆[M_部門]
		xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
		xSql = xSql & " ON ([M_部門].[企業CD] = [WK_食材一覧].[企業CD] "
		xSql = xSql & " AND [M_部門].[店舗CD] = [WK_食材一覧].[店舗CD] "
		xSql = xSql & " AND [M_部門].[部門CD] = ?)"
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			'選択部門CD…Numeric(4, 0)

        '入力済みの廃棄実績
		'-- ◆[WK_実績集計]
        xSql = xSql & " LEFT JOIN (SELECT [G_食材廃棄F].[企業食材CD]"
        xSql = xSql & "       ,[G_食材廃棄F].[廃棄単価]"
        xSql = xSql & "       ,SUM([G_食材廃棄F].[廃棄数量]) AS [廃棄数量]"
        xSql = xSql & "       ,SUM([G_食材廃棄F].[廃棄金額]) AS [廃棄金額]"
        xSql = xSql & " FROM [G_食材廃棄F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_食材廃棄F].[企業CD] = ?"
        xSql = xSql & " AND   [G_食材廃棄F].[店舗CD] = ?"
        xSql = xSql & " AND   [G_食材廃棄F].[部門CD] = ?"
        xSql = xSql & " AND   [G_食材廃棄F].[廃棄日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
        xSql = xSql & " AND   [G_食材廃棄F].[ﾒﾆｭｰ区分] = 2"
        xSql = xSql & " GROUP BY [G_食材廃棄F].[企業食材CD]"
        xSql = xSql & "         ,[G_食材廃棄F].[廃棄単価]"
        xSql = xSql & " UNION "
        xSql = xSql & " SELECT [WK_ﾒﾆｭｰ廃棄].[ﾒﾆｭｰCD] AS 企業食材CD "
        xSql = xSql & "       ,0 AS [廃棄単価]"
        xSql = xSql & "       ,[WK_ﾒﾆｭｰ廃棄].[廃棄数量]"
        xSql = xSql & "       ,[WK_食材廃棄].[廃棄金額]"
        xSql = xSql & " FROM (SELECT [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] "
        xSql = xSql & "           ,SUM([G_ﾒﾆｭｰ廃棄F].[廃棄数量]) AS [廃棄数量] "
        xSql = xSql & "     FROM [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)  "
        xSql = xSql & "     WHERE [G_ﾒﾆｭｰ廃棄F].[企業CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[店舗CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[部門CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[廃棄日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] = 1"
        xSql = xSql & "     GROUP BY [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD]) AS WK_ﾒﾆｭｰ廃棄 "
        xSql = xSql & " LEFT JOIN (SELECT [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] "
        xSql = xSql & "           ,SUM(ISNULL([G_食材廃棄F].[廃棄金額],0)) AS [廃棄金額] "
        xSql = xSql & "     FROM [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)  "
        xSql = xSql & " 	LEFT JOIN [G_食材廃棄F] WITH(NOLOCK) "
        xSql = xSql & "         ON ([G_食材廃棄F].[企業CD] = [G_ﾒﾆｭｰ廃棄F].[企業CD] "
        xSql = xSql & "         AND [G_食材廃棄F].[店舗CD] = [G_ﾒﾆｭｰ廃棄F].[店舗CD] "
        xSql = xSql & "         AND [G_食材廃棄F].[部門CD] = [G_ﾒﾆｭｰ廃棄F].[部門CD] "
        xSql = xSql & "         AND [G_食材廃棄F].[廃棄日] = [G_ﾒﾆｭｰ廃棄F].[廃棄日] "
        xSql = xSql & "         AND [G_食材廃棄F].[ﾒﾆｭｰ区分] = [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] "
        xSql = xSql & "         AND [G_食材廃棄F].[ﾒﾆｭｰCD] = [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] "
        xSql = xSql & "         AND [G_食材廃棄F].[廃棄理由CD] = [G_ﾒﾆｭｰ廃棄F].[廃棄理由CD] "
        xSql = xSql & "         AND [G_食材廃棄F].[廃棄区分] = 0)"
        xSql = xSql & "     WHERE [G_ﾒﾆｭｰ廃棄F].[企業CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[店舗CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[部門CD] = ?"
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[廃棄日] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
        xSql = xSql & "     AND   [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] = 1"
        xSql = xSql & "     GROUP BY [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD]) AS WK_食材廃棄 "
        xSql = xSql & "     ON [WK_ﾒﾆｭｰ廃棄].[ﾒﾆｭｰCD] = [WK_食材廃棄].[ﾒﾆｭｰCD] "
        xSql = xSql & ")  AS WK_実績集計"
        xSql = xSql & " ON ([WK_実績集計].[企業食材CD] = [WK_食材一覧].[企業食材CD]) "

		'-- ◆[G_食材廃棄F]
	    xSql = xSql & " LEFT JOIN [G_食材廃棄F] WITH(NOLOCK)"
	    xSql = xSql & " ON ([G_食材廃棄F].[企業CD] = [WK_食材一覧].[企業CD] "
	    xSql = xSql & " AND [G_食材廃棄F].[店舗CD] = [WK_食材一覧].[店舗CD] "
	    xSql = xSql & " AND [G_食材廃棄F].[企業食材CD] = [WK_食材一覧].[企業食材CD] "
	    xSql = xSql & " AND [G_食材廃棄F].[部門CD] = ? "
	    xSql = xSql & " AND [G_食材廃棄F].[廃棄日] = ? "
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
	    xSql = xSql & " AND [G_食材廃棄F].[廃棄区分] = 1 "
	    xSql = xSql & " AND [G_食材廃棄F].[廃棄数量] <> 0 "
	    xSql = xSql & " AND [G_食材廃棄F].[ﾒﾆｭｰ区分] = 2 "
	    xSql = xSql & " AND [WK_食材一覧].[半製品区分] = 0)"

		'-- ◆[G_ﾒﾆｭｰ廃棄F]
	    xSql = xSql & " LEFT JOIN [G_ﾒﾆｭｰ廃棄F] WITH(NOLOCK)"
	    xSql = xSql & " ON ([G_ﾒﾆｭｰ廃棄F].[企業CD] = [WK_食材一覧].[企業CD] "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[店舗CD] = [WK_食材一覧].[店舗CD] "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰCD] = [WK_食材一覧].[企業食材CD] "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[部門CD] = ? "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[廃棄日] = ? "
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xstrHaikiDate, 10)   	    '選択廃棄日…Varchar(10, 0)
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[廃棄数量] <> 0 "
	    xSql = xSql & " AND [G_ﾒﾆｭｰ廃棄F].[ﾒﾆｭｰ区分] = 1 "
	    xSql = xSql & " AND [WK_食材一覧].[半製品区分] = 1)"

		'-- ◆[M_単位](単価単位)
	    xSql = xSql & " LEFT JOIN [M_単位] WITH(NOLOCK)"
	    xSql = xSql & " ON ([M_単位].[単位CD] = "
	    xSql = xSql & " CASE WHEN [WK_食材一覧].[半製品区分] = 1 "
	    xSql = xSql & "      THEN [WK_食材一覧].[本部在庫単位]"
	    xSql = xSql & "      ELSE [WK_食材一覧].[単価単位] END)"

		'-- ◆[M_単位](調理単位)
	    xSql = xSql & " LEFT JOIN [M_単位] AS 調理単位 WITH(NOLOCK)"
	    xSql = xSql & " ON [調理単位].[単位CD] = [WK_食材一覧].[調理単位CD]"

		'-- ◆[G_在庫F]
	    xSql = xSql & " LEFT JOIN [G_在庫F] WITH(NOLOCK)"
	    xSql = xSql & " ON ([G_在庫F].[企業CD] = [WK_食材一覧].[企業CD] "
	    xSql = xSql & " AND [G_在庫F].[店舗CD] = [WK_食材一覧].[店舗CD] "
	    xSql = xSql & " AND [G_在庫F].[企業食材CD] = [WK_食材一覧].[企業食材CD] "
	    xSql = xSql & " AND [G_在庫F].[部門CD] = ?)"
		Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)

		'-- ◆発注分類
        Select Case xintHBunruiKbn
        Case 1
            '店舗発注分類
	        xSql = xSql & " INNER JOIN [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WK_食材一覧].[企業CD]"
	        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [WK_食材一覧].[店舗CD]"
	        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [WK_食材一覧].[企業食材CD]"
	        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = ?)"
            Call xParameterList.AddNumeric(xintHacchuBunrui, 4, 0)		'発注分類CD:Numeric(4, 0)
        Case 2
            '業態発注分類
	        xSql = xSql & " INNER JOIN [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WK_食材一覧].[企業CD]"
	        xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = [WK_食材一覧].[業態CD]"
	        xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [WK_食材一覧].[企業食材CD]"
	        xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = ?)"
            Call xParameterList.AddNumeric(xintHacchuBunrui, 4, 0)		'発注分類CD:Numeric(4, 0)    
        End Select


        '-- 経費科目食材検索用データをJOIN
        If xintKeihiKamoku = P_CON_KEIHI_KAMOKU_OFF Then
            '「含まない」選択時のみJOIN
    		'-- ◆M_科目変換設定_優先順1
	        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS M_科目変換設定_優先順1 WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_科目変換設定_優先順1].[企業CD] = [WK_食材一覧].[企業CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順1].[店舗CD] = [WK_食材一覧].[店舗CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順1].[部門CD] = ? "
		    Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
	        xSql = xSql & " AND [M_科目変換設定_優先順1].[大分類CD] = [WK_食材一覧].[大分類CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順1].[中分類CD] = [WK_食材一覧].[中分類CD])"
            
    		'-- ◆M_科目変換設定_優先順2
	        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS M_科目変換設定_優先順2 WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_科目変換設定_優先順2].[企業CD] = [WK_食材一覧].[企業CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順2].[店舗CD] = [WK_食材一覧].[店舗CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順2].[部門CD] = ? "
		    Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
	        xSql = xSql & " AND [M_科目変換設定_優先順2].[大分類CD] = [WK_食材一覧].[大分類CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順2].[中分類CD] = 0)"
            
    		'-- ◆M_科目変換設定_優先順3
	        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS M_科目変換設定_優先順3 WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_科目変換設定_優先順3].[企業CD] = [WK_食材一覧].[企業CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順3].[店舗CD] = 0 "
	        xSql = xSql & " AND [M_科目変換設定_優先順3].[部門CD] = ? "
		    Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
	        xSql = xSql & " AND [M_科目変換設定_優先順3].[大分類CD] = [WK_食材一覧].[大分類CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順3].[中分類CD] = [WK_食材一覧].[中分類CD])"
            
    		'-- ◆M_科目変換設定_優先順4
	        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS M_科目変換設定_優先順4 WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_科目変換設定_優先順4].[企業CD] = [WK_食材一覧].[企業CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順4].[店舗CD] = 0 "
	        xSql = xSql & " AND [M_科目変換設定_優先順4].[部門CD] = ? "
		    Call xParameterList.AddNumeric(xintBumon, 4, 0)			    '選択部門CD…Numeric(4, 0)
	        xSql = xSql & " AND [M_科目変換設定_優先順4].[大分類CD] = [WK_食材一覧].[大分類CD] "
	        xSql = xSql & " AND [M_科目変換設定_優先順4].[中分類CD] = 0)"
            
    		'-- ◆[M_大分類]
	        xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_大分類].[企業CD] = [WK_食材一覧].[企業CD] "
	        xSql = xSql & " AND [M_大分類].[大分類CD] = [WK_食材一覧].[大分類CD])"
            
    		'-- ◆[M_科目]
	        xSql = xSql & " LEFT JOIN [M_科目] WITH(NOLOCK)"
	        xSql = xSql & " ON ([M_科目].[企業CD] = [WK_食材一覧].[企業CD] "
	        xSql = xSql & " AND [M_科目].[科目CD] = "
	        xSql = xSql & "     IsNull([M_科目変換設定_優先順1].[変換後科目CD] "
	        xSql = xSql & "    ,IsNull([M_科目変換設定_優先順2].[変換後科目CD] "
	        xSql = xSql & "    ,IsNull([M_科目変換設定_優先順3].[変換後科目CD] "
	        xSql = xSql & "    ,IsNull([M_科目変換設定_優先順4].[変換後科目CD] "
	        xSql = xSql & "    ,IsNull([M_大分類].[科目CD], 0))))))"
        End If

        xintWhereFlg = 0
		'-- ◆入力
        If xintInput = P_CON_MEISAI_DATA_INPUT Then
            '有りの場合
	        xSql = xSql & " WHERE   [WK_実績集計].[企業食材CD] IS NOT NULL"
	        xintWhereFlg = 1
        ElseIf xintInput = P_CON_MEISAI_DATA_NONE Then
            '無しの場合
	        xSql = xSql & " WHERE   [WK_実績集計].[企業食材CD] IS NULL"
	        xintWhereFlg = 1
        End If

		'-- ◆経費科目食材
        If xintKeihiKamoku = P_CON_KEIHI_KAMOKU_OFF Then
            If xintWhereFlg = 1 Then
	            xSql = xSql & " AND   [M_科目].[経費区分] <> 1"
            Else
    	        xSql = xSql & " WHERE   [M_科目].[経費区分] <> 1"
    	        xintWhereFlg = 1
            End If
        End If


        Select Case xintHBunruiKbn
        Case 3
            'いずれの発注分類にも含まれない食材
            If xintWhereFlg = 1 Then
	            xSql = xSql & " AND   NOT EXISTS ("
            Else
    	        xSql = xSql & " WHERE NOT EXISTS ("
    	        xintWhereFlg = 1
            End If
            xSql = xSql & " SELECT M_ｵｰﾀﾞﾌﾞｯｸ.* FROM M_ｵｰﾀﾞﾌﾞｯｸ  WITH(NOLOCK)"

            xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
            xSql = xSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
            xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " AND [M_発注分類].[使用開始日] <= ?"
            xSql = xSql & " AND [M_発注分類].[使用終了日] >= ?"
            xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 2)"
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
            If apintHacchuBunruiBindBumonKubun = 1 And xintBumon > 0 Then
                xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
                xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
                xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"    '1：店舗発注分類
                Call xParameterList.AddNumeric(xintBumon, 4, 0)    '部門CD:Numeric(4, 0)
            End If
            xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WK_食材一覧].[企業CD] "
            xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [WK_食材一覧].[店舗CD]"
            xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [WK_食材一覧].[企業食材CD]"
            xSql = xSql & " )"
            xSql = xSql & " AND NOT EXISTS("
            xSql = xSql & " SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.* FROM M_業態ｵｰﾀﾞﾌﾞｯｸ  WITH(NOLOCK)"
            xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " ON [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [M_店舗].[企業CD]"
            xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

            xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
            xSql = xSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
            xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " AND [M_業態発注分類].[使用開始日] <= ?"
            xSql = xSql & " AND [M_業態発注分類].[使用終了日] >= ?"
            xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 2)"
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
            If apintHacchuBunruiBindBumonKubun = 1 And xintBumon > 0 Then
                xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
                xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_店舗].[企業CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
                xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"    '0：業態発注分類
                Call xParameterList.AddNumeric(xintBumon, 4, 0)    '部門CD:Numeric(4, 0)
            End If
            xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WK_食材一覧].[企業CD] "
            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = [WK_食材一覧].[業態CD]"
            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [WK_食材一覧].[企業食材CD]"


            xSql = xSql & " )"
        Case 4
            'いずれかの発注分類に含まれる食材
            If xintWhereFlg = 1 Then
	            xSql = xSql & " AND   ( EXISTS ("
            Else
    	        xSql = xSql & " WHERE ( EXISTS ("
    	        xintWhereFlg = 1
            End If
            xSql = xSql & " SELECT"
            xSql = xSql & " *"
            xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
            xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " ON [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [M_店舗].[企業CD]"
            xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [M_店舗].[店舗CD]"
            xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
            xSql = xSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
            xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " AND [M_発注分類].[使用開始日] <= ?"
            xSql = xSql & " AND [M_発注分類].[使用終了日] >= ?"
            xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 2)"
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
            If apintHacchuBunruiBindBumonKubun = 1 And xintBumon > 0 Then
                xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
                xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
                xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"    '1：店舗発注分類
                Call xParameterList.AddNumeric(xintBumon, 4, 0)    '部門CD:Numeric(4, 0)
            End If
            xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WK_食材一覧].[企業CD] "
            xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [WK_食材一覧].[店舗CD]"
            xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [WK_食材一覧].[企業食材CD]"
            xSql = xSql & " )"
            xSql = xSql & " OR EXISTS ("
            xSql = xSql & " SELECT"
            xSql = xSql & " *"
            xSql = xSql & " FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"            
            xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " ON [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [M_店舗].[企業CD]"
            xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
            xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
            xSql = xSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
            xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " AND [M_業態発注分類].[使用開始日] <= ?"
            xSql = xSql & " AND [M_業態発注分類].[使用終了日] >= ?"
            xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 2)"
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
            Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
            If apintHacchuBunruiBindBumonKubun = 1 And xintBumon > 0 Then
                xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
                xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_店舗].[企業CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
                xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"    '0：業態発注分類
                Call xParameterList.AddNumeric(xintBumon, 4, 0)    '部門CD:Numeric(4, 0)
            End If
            xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WK_食材一覧].[企業CD] "
            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = [WK_食材一覧].[業態CD]"
            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [WK_食材一覧].[企業食材CD]"
            xSql = xSql & " ))"
        End Select

        Set xObjArgument = Nothing
    End If
	
	'タイムアウト秒数延長
	xParameterList.CommandTimeout = 60
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintMeisaiAllCnt, "afCreateWK_Meisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End If

    Set xParameterList = Nothing

	'-- データがない場合
    If apintMeisaiAllCnt = 0 Then
		apintResult = P_CON_MEISAI_RESULT_DATA_NONE
		Exit Function
	End If

	afCreateWK_Meisai_Search = true

End Function

Function afCreateSQL()
'************************************************************************
'*	関数名		: Function afCreateSQL()
'*	機能概要	: 明細取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'*              : Rev 16.5.24 NOLOCKヒント追加 by 高木
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xStart
	Dim xEnd
    Dim xResultCode

	afCreateSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
     xSql = ""
    '廃棄理由のデータ取得
	xSql = ""	
	xSql = xSql & " SELECT 廃棄理由CD, 廃棄理由名称"
	xSql = xSql & " FROM [M_廃棄理由] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_廃棄理由].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
	If xintHaikiTaisho = P_CON_HAIKI_TAISHO_MENU Then
    	xSql = xSql & " AND   [M_廃棄理由].[廃棄区分] = 0"
    else
    	xSql = xSql & " AND   [M_廃棄理由].[廃棄区分] = 1"
	End If
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT 0, ''"
	xSql = xSql & " FROM [M_廃棄理由] WITH(NOLOCK)"
	xSql = xSql & " ORDER BY [M_廃棄理由].[廃棄理由CD]"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apHaikiRiyuCnt, apHaikiRiyuTbl, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
   Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afCreateSQL(meisai_ajax_search.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintResult = P_CON_MEISAI_RESULT_DATA_NONE
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
        Set xParameterList = Nothing
		Exit Function
    End Select

	xParameterList.Clear()	
	

	'-- 表示対象取得（「表示順」）
	xStart	= (aplngDispPage - 1) * aplngMeisaiDispCnt + 1	'-- (表示ページ - 1) * 表示件数 + 1
	xEnd	= aplngDispPage * aplngMeisaiDispCnt			'-- 表示ページ * 表示件数

	xSql = ""	
    xSql = xSql & "SELECT  [WTG_廃棄入力].[メニューCD]"
    xSql = xSql & "       ,[WTG_廃棄入力].[メニュー名称]"
    xSql = xSql & "       ,[WTG_廃棄入力].[企業食材CD]"
    xSql = xSql & "       ,[WTG_廃棄入力].[企業食材名称]"
    xSql = xSql & "       ,[WTG_廃棄入力].[廃棄理由CD]"
    xSql = xSql & "       ,[WTG_廃棄入力].[単位]"
    xSql = xSql & "       ,[WTG_廃棄入力].[廃棄数量]"
    xSql = xSql & "       ,[WTG_廃棄入力].[廃棄単価]"
    xSql = xSql & "       ,[WTG_廃棄入力].[表示順]"
    xSql = xSql & "       ,[WTG_廃棄入力].[行番号]"
    xSql = xSql & "       ,WK_TBL.行数"
    xSql = xSql & "       ,WK_TBL.金額"
    xSql = xSql & "       ,WK_TBL2.表示件数"
    xSql = xSql & "       ,WK_TBL.廃棄数量合計"
    xSql = xSql & "       ,[WTG_廃棄入力].[調理倍率]"
    xSql = xSql & "       ,[WTG_廃棄入力].[調理単位名称]"
	xSql = xSql & "  FROM [WTG_廃棄入力] "
	xSql = xSql & "  INNER JOIN"
	xSql = xSql & "       (SELECT TOP " & aplngMeisaiDispCnt    '下記でレコードを除いてから表示件数分取得
	xSql = xSql & "               表示順"
	xSql = xSql & "             , COUNT(*) AS 行数"
	xSql = xSql & "             , SUM(廃棄数量 * 廃棄単価) AS 金額"
	xSql = xSql & "             , SUM(廃棄数量) AS 廃棄数量合計"
	xSql = xSql & "          FROM [WTG_廃棄入力] AS 廃棄入力_A WITH(NOLOCK) "
    xSql = xSql & "         WHERE 廃棄入力_A.作成日時 = ? "
	xSql = xSql & "           AND 廃棄入力_A.AspitID = ? "
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	    '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID…Nvarchar(60)
	Select Case apstrShiborikomi
	Case "W"
	    If xHaikiWarningVal <> 9999999 Then
        	xSql = xSql & "           AND 廃棄入力_A.廃棄数量 * 廃棄入力_A.廃棄単価 > ? "
    	    Call xParameterList.AddNumeric(xHaikiWarningVal, 6, 0)
        End If
    End Select
'Start-表示開始「表示順」以前のレコードを除く
	xSql = xSql & "           AND NOT EXISTS( "
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                 FROM ( "
	xSql = xSql & "                     SELECT TOP " & xStart - 1
	xSql = xSql & "                           作成日時 "
	xSql = xSql & "                         , AspitID "
	xSql = xSql & "                         , 表示順 "
	xSql = xSql & "                         , COUNT(*) AS 行数"
	xSql = xSql & "                         , SUM(廃棄数量 * 廃棄単価) AS 金額"
	xSql = xSql & "                         , SUM(廃棄数量) AS 廃棄数量合計"
	xSql = xSql & "                     FROM [WTG_廃棄入力] WITH(NOLOCK) "
    xSql = xSql & "                     WHERE [WTG_廃棄入力].作成日時 = ? "
	xSql = xSql & "                       AND [WTG_廃棄入力].AspitID = ? "
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	    '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID…Nvarchar(60)
	Select Case apstrShiborikomi
	Case "W"
	    If xHaikiWarningVal <> 9999999 Then
            xSql = xSql & "                       AND [WTG_廃棄入力].[廃棄数量] * [WTG_廃棄入力].[廃棄単価] > ? "
    	    Call xParameterList.AddNumeric(xHaikiWarningVal, 6, 0)
        End If
    End Select
	xSql = xSql & "                     GROUP BY 作成日時,AspitID,表示順"
	xSql = xSql & "                 ) 廃棄入力_B "
    xSql = xSql & "                 WHERE 廃棄入力_A.作成日時 = 廃棄入力_B.作成日時 "
	xSql = xSql & "                   AND 廃棄入力_A.AspitID = 廃棄入力_B.AspitID "
	xSql = xSql & "                   AND 廃棄入力_A.表示順 = 廃棄入力_B.表示順 "
	xSql = xSql & "             ) "
'End-表示開始「表示順」以前のレコードを除く
	xSql = xSql & "         GROUP BY 表示順"
    xSql = xSql & "  ) AS WK_TBL"
    xSql = xSql & "    ON [WTG_廃棄入力].表示順 = WK_TBL.表示順"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 作成日時, AspitID, COUNT(*) AS 表示件数"
	xSql = xSql & "          FROM ( "
	xSql = xSql & "             SELECT 作成日時, AspitID, COUNT([表示順]) AS 件数 "
	xSql = xSql & "             FROM [WTG_廃棄入力] WITH(NOLOCK) "
	xSql = xSql & "             WHERE [WTG_廃棄入力].作成日時 = ? "
	xSql = xSql & "               AND [WTG_廃棄入力].AspitID = ? "
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	    '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID…Nvarchar(60)
	Select Case apstrShiborikomi
	Case "W"
	    If xHaikiWarningVal <> 9999999 Then
            xSql = xSql & "               AND [WTG_廃棄入力].[廃棄数量] * [WTG_廃棄入力].[廃棄単価] > ? "
    	    Call xParameterList.AddNumeric(xHaikiWarningVal, 6, 0)
        End If
    End Select
	xSql = xSql & "             GROUP BY 作成日時,AspitID,表示順"
	xSql = xSql & "             ) AS WK_件数 "
	xSql = xSql & "         GROUP BY 作成日時,AspitID"
    xSql = xSql & "  ) AS WK_TBL2"
    xSql = xSql & "    ON [WTG_廃棄入力].作成日時 = WK_TBL2.作成日時"
    xSql = xSql & "    AND  [WTG_廃棄入力].AspitID = WK_TBL2.AspitID"
	'-- ●WHERE
	xSql = xSql & " WHERE [WTG_廃棄入力].作成日時 = ? "
	xSql = xSql & "   AND [WTG_廃棄入力].AspitID = ? "
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	    '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID…Nvarchar(60)
	Select Case apstrShiborikomi
	Case "W"
	    If xHaikiWarningVal <> 9999999 Then
    	    xSql = xSql & "   AND [WTG_廃棄入力].[廃棄数量] * [WTG_廃棄入力].[廃棄単価] > ? "
    	    Call xParameterList.AddNumeric(xHaikiWarningVal, 6, 0)
        End If
    End Select
    
	'** ORDER BY **
	xSql = xSql & " ORDER BY [WTG_廃棄入力].[表示順], [WTG_廃棄入力].[行番号]"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintSearchResListCnt, apstrSearchResList, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apintMeisaiAllCnt = apstrSearchResList(P_CON_COL_DISP_COUNT, 0)
    Case SQL_DATA_NONE
		apintMeisaiAllCnt = 0
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing

	afCreateSQL	= True

End Function


Function afIsExistSelect(ByVal vSelectValues)
'************************************************************************
'*  関数名      : Function afIsExistSelect()
'*  機能概要    : 選択有無の判定処理
'*  引数        : ByVal vSelectValues : 選択値(IN)
'*  戻り値      : 0:"選択無し"の選択時、1:"選択無し"以外の選択時
'*  備考        :
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function


Function cfGetSqlHaikiNyuryokuMasterTanka(ByVal vDate, ByVal vTenpoKbn)
'************************************************************************
'*  関数名　　: Function cfGetSqlHaikiNyuryokuMasterTanka() 
'*  版数　　　: 001
'*  機能概要　: マスタ単価取得取得
'*  引数　　　: vDate      ： 廃棄日
'*  　　　　　: vTenpoKbn  ： 1 (本部)            / 0 (店舗)
'*  戻り値　　: マスタ単価取得取得SQL (SELECT部)
'*  備考　　　:
'*  更新履歴　: Rev 13.10.2 新規作成 by 内田
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xHonbuTenpo			'"本部"/"店舗"
	
	If CLng(vTenpoKbn) = 1 Then
		xHonbuTenpo = "本部"
	Else
		xHonbuTenpo = "店舗"
	End If

	xSql = ""

	'店舗/本部 単価
	xSql = xSql & "     (CASE WHEN [WK_食材一覧].配送部門CD = 0 "
	xSql = xSql & "            AND [WK_食材一覧].配送区分   = 0 THEN "
	xSql = xSql & "         (CASE WHEN [WK_食材一覧].半製品区分 = 1 THEN "
	xSql = xSql & "         	(CASE WHEN [WK_食材一覧].新半製品開始日>'" & vDate & "'" 
	xSql = xSql & "             	THEN [WK_食材一覧].半製品原価 ELSE [WK_食材一覧].新半製品原価 END)"
	xSql = xSql & "          ELSE "
	xSql = xSql & "           	[WK_食材一覧]." & xHonbuTenpo & "売価 END)"
	xSql = xSql & "      ELSE "
	'半製品
	xSql = xSql & "      	(CASE WHEN [WK_食材一覧].半製品区分 = 1 THEN "
	xSql = xSql & "         	(CASE "			'振替単価適用区分による振替単価算出
	xSql = xSql & "            		(CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                     THEN [WK_食材一覧].振替単価適用区分 "
	xSql = xSql & "                     ELSE [WK_食材一覧].新振替単価適用区分 END) "
	xSql = xSql & "             WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
	xSql = xSql & "                 ROUND( "		'小数2位で丸め
	xSql = xSql & "                     (CASE WHEN [WK_食材一覧].新半製品開始日>'" & vDate & "'" 
	xSql = xSql & "                         THEN [WK_食材一覧].半製品原価 ELSE [WK_食材一覧].新半製品原価 END)"
	xSql = xSql & "                     * (100 + "
	xSql = xSql & "                     (CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                         THEN [WK_食材一覧].振替単価 "
	xSql = xSql & "                         ELSE [WK_食材一覧].新振替単価 END) "
	xSql = xSql & "                     )/ 100,2) "
	xSql = xSql & "             WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
	xSql = xSql & "                 ROUND( "		'小数2位で丸め
	xSql = xSql & "                     (CASE WHEN [WK_食材一覧].新半製品開始日>'" & vDate & "'" 
	xSql = xSql & "                         THEN [WK_食材一覧].半製品原価 ELSE [WK_食材一覧].新半製品原価 END)"
	xSql = xSql & "                     + "
	xSql = xSql & "                     (CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                         THEN [WK_食材一覧].振替単価 "
	xSql = xSql & "                         ELSE [WK_食材一覧].新振替単価 END) "
	xSql = xSql & "                     ,2) "
	xSql = xSql & "             WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
	xSql = xSql & "                 (CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                     THEN [WK_食材一覧].振替単価 "
	xSql = xSql & "                     ELSE [WK_食材一覧].新振替単価 END) "
	xSql = xSql & "             END) "
	'食材 ・・・売価は店舗売価を使用する
	xSql = xSql & "         ELSE "
	xSql = xSql & "             (CASE "			'振替単価適用区分による振替単価算出
	xSql = xSql & "                 (CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                     THEN [WK_食材一覧].振替単価適用区分 "
	xSql = xSql & "                     ELSE [WK_食材一覧].新振替単価適用区分 END) "
	xSql = xSql & "             WHEN 0 THEN "	'0：UP率 ⇒ 店舗単価×振替単価(率)
	xSql = xSql & "                 ROUND( "		'小数2位で丸め
	xSql = xSql & "                     [WK_食材一覧]." & xHonbuTenpo & "売価"
	xSql = xSql & "                     * (100 + "
	xSql = xSql & "                     (CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                         THEN [WK_食材一覧].振替単価 "
	xSql = xSql & "                         ELSE [WK_食材一覧].新振替単価 END) "
	xSql = xSql & "                     )/ 100,2) "
	xSql = xSql & "             WHEN 1 THEN "	'1：UP額 ⇒ 店舗単価＋振替単価(額)
	xSql = xSql & "                 ROUND( "		'小数2位で丸め
	xSql = xSql & "                     [WK_食材一覧]." & xHonbuTenpo & "売価"
	xSql = xSql & "                     + "
	xSql = xSql & "                     (CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                         THEN [WK_食材一覧].振替単価 "
	xSql = xSql & "                         ELSE [WK_食材一覧].新振替単価 END) "
	xSql = xSql & "                     ,2) "
	xSql = xSql & "             WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
	xSql = xSql & "                 (CASE WHEN [WK_食材一覧].新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                     THEN [WK_食材一覧].振替単価 "
	xSql = xSql & "                     ELSE [WK_食材一覧].新振替単価 END) "
	xSql = xSql & "             END) "
	xSql = xSql & "         END) "
	xSql = xSql & "     END)"
	
	cfGetSqlHaikiNyuryokuMasterTanka = xSql
End Function

Function afGetHacchuBunruiBindBumonKubun(ByVal vlngKigyoCd, ByRef rintHacchuBunruiBindBumonKubun)
'************************************************************************
'*  関数名      : Function afGetHacchuBunruiBindBumonKubun
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]を取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rintHacchuBunruiBindBumonKubun : 発注分類表示制御使用ﾌﾗｸﾞ_部門(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetHacchuBunruiBindBumonKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [発注分類表示制御使用ﾌﾗｸﾞ_部門]"
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rintHacchuBunruiBindBumonKubun, "afGetHacchuBunruiBindBumonKubun(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintHacchuBunruiBindBumonKubun = CLng(rintHacchuBunruiBindBumonKubun)
        afGetHacchuBunruiBindBumonKubun = True
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetHacchuBunruiBindBumonKubun(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        rintHacchuBunruiBindBumonKubun = 0
        afGetHacchuBunruiBindBumonKubun = True
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetZaikoShimeGatsudo(ByVal vlngKigyo, ByRef rZaikoShime)
'************************************************************************
'*  関数名      : Function afGetZaikoCtl
'*  機能概要    : [M_在庫ｺﾝﾄﾛｰﾙ]の情報を取得
'*  引数        : ByVal vlngKigyo    : 企業CD(IN)
'*              : ByRef robjZaikoCtl : 在庫コントロール情報(OUT)
'*  戻り値      : SQL_SUCCESS  :正常時
'*              : SQL_DATA_NONE:データ無し
'*              : SQL_NG       :異常時
'*  備考        :
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    afGetZaikoShimeGatsudo = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [締年月]"                       '1
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyo, 8, 0)         '企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoCtl(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rZaikoShime = CStr(xTempTbl(0,0))
        afGetZaikoShimeGatsudo = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetZaikoCtl(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
    Set xParameterList = Nothing

End Function
%>
