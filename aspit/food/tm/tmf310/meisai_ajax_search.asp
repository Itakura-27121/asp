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
<!--#INCLUDE FILE="../tmf310/meisai_ajax_search_js.asp"-->
<!--#INCLUDE FILE="../tmf310/meisai_ajax_search_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_ajax_search.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*				: Rev 15.6.24  DLLからEXE起動に変更・処理状況表示対応 by 安田
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'*              : Rev 18.11.30 食材指定変更を業態側で更新後、店舗側で原価更新を実施しても更新されない不具合を修正 by 末永
'*              : Rev 23.1.23  V2A9-490【保守対応】新メニュー部門選択時の不具合対応 help-8928 by 西野
'*              : Rev 23.3.17  V2A9-557【保守対応】レシピマスタでエラーが表示される(help-9210) by 末永
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

	Dim aplngRecNum
	Dim apintPageHoukou
	Dim aplngSelPage
	Dim xListCnt
	Dim xListTbl()
	Dim apSearchResult
	Dim apintMeisaiTani				'明細単位(ﾒﾆｭｰﾚｼﾋﾟ)
	Dim apintHanseihinRecipeTani	'ﾚｼﾋﾟ設定単位(半製品ﾚｼﾋﾟ)
	Dim apMenuSiyoFlg				'ﾒﾆｭｰ使用ﾌﾗｸﾞ(0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮))
	Dim apselMenuGroupList			'選択ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	Dim apselMenuBumonList			'選択ﾒﾆｭｰ部門
	Dim apselMenuBunrui1List		'選択ﾒﾆｭｰ分類1
	Dim apselMenuBunrui2List		'選択ﾒﾆｭｰ分類2
	Dim apselMenuCodeSearchKbn		'1:値指定 2:複数指定 3:前方一致 4:範囲指定
	Dim apstrMenuCodeFrom			'ﾒﾆｭｰｺｰﾄﾞFrom
	Dim apstrMenuCodeTo				'ﾒﾆｭｰｺｰﾄﾞTo
	Dim apstrMenuCodeMulti			'ﾒﾆｭｰｺｰﾄﾞMulti
	Dim apstrSearchMenuNm			'ﾒﾆｭｰ名称(半製品名称)
	Dim apselSyokuzaiCodeSearchKbn	'1:値指定 2:複数指定 3:前方一致 4:範囲指定
	Dim apstrSyokuzaiCodeFrom 		'食材ｺｰﾄﾞFrom
	Dim apstrSyokuzaiCodeTo 		'食材ｺｰﾄﾞTo
	Dim apstrSyokuzaiCodeMulti		'食材ｺｰﾄﾞMulti
	Dim apstrSearchSyokuzaiNm		'食材名称(半製品名称)
	Dim apselDaiBunruiList			'選択大分類
	Dim apselChuBunruiList			'選択中分類
	
	Dim apintMenuMeisai_MaxCount	'データ表示件数
	Dim apintZeiHyojiKbn	        '税表示区分

	Dim apTblUpdTaisyo()
	Dim apintMeisaiPhase			  '明細ﾌｪｰｽﾞ（食材変更ボタン押下時ワークテーブル更新用/原価更新用）
	Dim apstrMasterKousinTime		  'マスタ更新時間(食材変更で使用）
	Dim apintGyotaiTenpoTransitionFlg '業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
	Dim apintWkUpdAfterUpdFlg		  'ワーク更新フラグ(0:通常ページ遷移 1:レシピ設定画面より更新後 2:食材変更後)
	Dim apstrWkUpdMenuCd			  'レシピ設定更新後、ワークの明細を更新するﾒﾆｭｰCD
	
	'■食材変更
	Dim apstrChangeBeforeSyokuzaiCd		'変更前食材CD (&選択食材指定ｺｰﾄﾞ)
	Dim apstrChangeAfterSyokuzaiCd		'変更後食材CD
	Dim apstrBeforeTyoritaniCd			'調理単位CD 変更前食材 （比較用）
	Dim apstrSyokuzaiShiteiCd			'食材指定コード
	Dim aplngSeiTenpoCd					'正店舗CD(表示順より求めた店舗CD)
	
	Dim apselDaibunrui			'選択大分類
	Dim apselChubunrui			'選択中分類
	Dim apHaisoBumonKbn			'配送部門設定 (1:設定有 2:設定無 他:全て)
	
	'■EXE起動関連
	Dim apstrGyotaiDateTime         '業態更新日時
    Dim apstrTenpoDateTime          '店舗更新日時
    Dim aplngGenkaKoushinShoriId(1) '[L_原価更新ﾛｸﾞF].[処理ID] （値を複数保持できるように配列）
	
	Dim apstrErrMessage	'ｴﾗｰﾒｯｾｰｼﾞ内容
	
	'■WTM_ﾚｼﾋﾟ業態/店舗明細用
	Const P_CON_GYOTAITENPO_SESSIONID = 0			'ｾｯｼｮﾝID
	Const P_CON_GYOTAITENPO_SAKUSEINITIJI = 1		'作成日時
	Const P_CON_GYOTAITENPO_KIGYOCD = 2				'企業CD
	Const P_CON_GYOTAITENPO_GYOTAICD = 3			'業態CD
	Const P_CON_GYOTAITENPO_TENPOCD = 4				'店舗CD
	Const P_CON_GYOTAITENPO_MEISYO = 5				'名称
	Const P_CON_GYOTAITENPO_MENUSU = 6				'ﾒﾆｭｰ数
	Const P_CON_GYOTAITENPO_RECIPEZUMI_MENUSU = 7	'ﾚｼﾋﾟ済ﾒﾆｭｰ数
	Const P_CON_GYOTAITENPO_KOSINTAISYOFLG = 8		'更新対象ﾌﾗｸﾞ
	Const P_CON_GYOTAITENPO_MENUSIYOHANDANFLG = 9	'ﾒﾆｭｰ使用判断ﾌﾗｸﾞ
	Const P_CON_GYOTAITENPO_GYOTAIMEISYO = 10		'業態名称(業態ﾒﾆｭｰがなく店舗ﾒﾆｭｰが存在する場合のﾍｯﾀﾞｰ出力用)
	
	'■WTM_ﾚｼﾋﾟ単一明細用
	Const P_CON_SESSIONID = 0			'ｾｯｼｮﾝID
	Const P_CON_SAKUSEINITIJI = 1		'作成日時
	Const P_CON_KIGYOCD = 2				'企業CD
	Const P_CON_GYOTAICD = 3			'業態CD
	Const P_CON_TENPOCD = 4				'店舗CD
	Const P_CON_CODE = 5				'コード（メニューCD or 半製品食材CD)
	Const P_CON_MEISYO = 6				'名称（メニュー名称 or 半製品食材名称)
	Const P_CON_SETTEITANI = 7			'設定単位
	Const P_CON_SYOKUZAISU_KYOTU = 8	'設定食材数_共通
	Const P_CON_SYOKUZAISU_SIN = 9		'設定食材数_新
	Const P_CON_SINKBN = 10				'新区分
	Const P_CON_BAIKA = 11				'売価
	Const P_CON_GENKA = 12				'原価
	Const P_CON_GENKARITU = 13			'原価率
	Const P_CON_KOSINTAISYOFLG = 14		'更新対象ﾌﾗｸﾞ
	Const P_CON_TEMPSONZAIFLG = 15		'添付存在ﾌﾗｸﾞ

	'■WTM_ﾚｼﾋﾟ複数明細用
	Const P_CON_MULTI_SESSIONID = 0			'ｾｯｼｮﾝID
	Const P_CON_MULTI_SAKUSEINITIJI = 1		'作成日時
	Const P_CON_MULTI_KIGYOCD = 2			'企業CD
	Const P_CON_MULTI_CODE = 3				'コード（メニューCD or 半製品食材CD)
	Const P_CON_MULTI_MEISYO = 4			'名称（メニュー名称 or 半製品食材名称)
	Const P_CON_MULTI_RIYOTENPOSU = 5		'利用店舗数
	Const P_CON_MULTI_KOSINTAISYOFLG = 6	'更新対象ﾌﾗｸﾞ
	
    '■L_原価更新ﾛｸﾞF処理ｽﾃｰﾀｽ用
    Const P_CON_SHORI_STATUS_START = 0          '処理開始
    Const P_CON_SHORI_STATUS_PROCESS = 1        '処理中
    Const P_CON_SHORI_STATUS_SUCCESS = 100      '処理成功
    Const P_CON_SHORI_STATUS_FOURCE_NG = 997    '強制異常終了
    Const P_CON_SHORI_STATUS_EXECUTE_NG = 998   '起動失敗
    Const P_CON_SHORI_STATUS_NG = 999           '処理失敗
	
	call asMain
	
sub asMain
	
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
	' データ取得処理実行
	'--------------------------------------------------------	
	Response.Clear()
    
	select case apintPhase
		case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO
		'■■■明細業態店舗初期表示■■■
			apStrSyoriTime = cfSetDatetime()
			'ワーク削除
			if afDelWk()=false then
				exit sub
			end if
			'ワーク作成
			if afCreateWkGyotaiTenpo()=false then
				exit sub
			end if
			'ワークデータ取得
			if afGetWkGyotaiTenpoData(0)=false then
				exit sub
			end if					
			'画面表示
			call asMeisaiHtml
		case P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO
		'▲▲▲明細業態店舗画面遷移表示▲▲▲
			'ワークデータ更新
			if afUpdWkData()=false then
				exit sub
			end if
			'ワークデータ取得
			if afGetWkGyotaiTenpoData(0)=false then
				exit sub
			end if					
			'画面表示
			call asMeisaiHtml
		case P_CON_SHORI_MODE_MEISAI_TANITU
		'■■■明細単一初期表示■■■
			apStrSyoriTime = cfSetDatetime()
			'ワーク削除
			if afDelWk()=false then
				exit sub
			end if
			'ワーク作成
			if afCreateWkTanitu()=false then
				exit sub
			end if
			'ワークデータ取得
			if afGetWkTanituData(0)=false then
				exit sub
			end if					
			'画面表示
			call asMeisaiHtml
		case P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU
		'▲▲▲明細単一画面遷移表示▲▲▲
			if apintWkUpdAfterUpdFlg <> 2 then
				'ワークデータ更新(ﾁｪｯｸ内容更新、ﾚｼﾋﾟ設定画面での更新後ﾜｰｸ更新)
				if afUpdWkData()=false then
					exit sub
				end if
			else
				'食材変更後ワーク更新
				if afUpdWkSyokuzaiChangeAfterData()=false then
					exit sub
				end if
			end if			
			'ワークデータ取得
			if afGetWkTanituData(0)=false then
				exit sub
			end if					
			'画面表示
			call asMeisaiHtml
			
		case P_CON_SHORI_MODE_MEISAI_MULTI
		'■■■明細複数初期表示■■■
			apStrSyoriTime = cfSetDatetime()
			'ワーク削除
			if afDelWk()=false then
				exit sub
			end if
			'ワーク作成
			if afCreateWkMulti()=false then
				exit sub
			end if
			'ワークデータ取得
			if afGetWkMultiData(0)=false then
				exit sub
			end if					
			'画面表示
			call asMeisaiHtml
			
		case P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI
		'▲▲▲明細複数画面遷移表示▲▲▲
			'ワークデータ更新
			if afUpdWkData()=false then
				exit sub
			end if					
			'ワークデータ取得
			if afGetWkMultiData(0)=false then
				exit sub
			end if					
			'画面表示
			call asMeisaiHtml
			
		case P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI
		'●●●原価更新●●●
			'ワークデータ更新
			if afUpdWkData()=false then
				exit sub
			end if
			
			'チェック確認
			if afWkChkKakunin()=false then
				exit sub
			end if

            '原価更新処理
            if not afGenkaKoushin() then
				exit sub
			end if
            
		case P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE
		'■■■食材変更 初期表示■■■
			'ワークデータ更新
			if afUpdWkData()=false then
				'エラー結果表示
				call asDispResultHtml(99)
				exit sub
			end if

			'チェック確認
			if afWkChkKakunin()=false then
				if apintErrFlg = SQL_NG then
					'エラー結果表示
					call asDispResultHtml(99)
				end if
				exit sub
			end if
			
			'食材変更画面表示
			call asRecipeChangeHtml
			
		case P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE_UPDATE
		'●●●食材変更 更新●●●
			'マスタ更新時間設定
			apstrMasterKousinTime = cfSetDatetime()
			
			'食材変更処理
			if afUpdSyokuzaiChange()=false then
				exit sub
			end if
			
			if (apintRecipePhase = P_CON_SHORI_MODE_MENU) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_KIGYO) Then
				'原価更新処理
                if not afGenkaKoushin() then
                    exit sub
                end if
			end if
			
	end select 
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
    '--------------------------------------------------
	' ダウンロード用HTML生成
	'--------------------------------------------------
	Call asCreateHtml_DL
end sub

Function afGenkaKoushin()
'************************************************************************
'*  関数名　　: Function afGenkaKoushin()
'*  機能概要　: 原価更新処理
'*  引数　　　: 無し
'*	戻り値	  : True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
    Dim xExeMode(1)     'EXE処理の種類
    xExeMode(0) = ""
    xExeMode(1) = ""

    afGenkaKoushin = False

    '処理ID初期化
    aplngGenkaKoushinShoriId(0) = 0
    aplngGenkaKoushinShoriId(1) = 0

	'原価更新処理指示
	If Not afGenkaKoshinCtrl() Then
		Response.Write("err")
		Exit Function
	End If

    'バッチ起動前処理
    If apintRecipePhase = P_CON_SHORI_MODE_MENU Then
        If apstrGyotaiDateTime <> "" And apstrTenpoDateTime <> "" Then
            xExeMode(0) = "UpdateGenka_GyotaiMenu"
            xExeMode(1) = "UpdateGenka_TenpoMenu"
            '[L_原価更新ﾛｸﾞF] 登録, 処理ID取得
            afInsertGenkaKoushinLog(2)
        Else
            If apstrGyotaiDateTime <> "" Then
                xExeMode(0) = "UpdateGenka_GyotaiMenu"
            End If
            If apstrTenpoDateTime <> "" Then
                xExeMode(0) = "UpdateGenka_TenpoMenu"
            End If
            '[L_原価更新ﾛｸﾞF] 登録, 処理ID取得
            afInsertGenkaKoushinLog(1)
        End If
    Else
        xExeMode(0) = "UpdateGenka_Hanseihin"
        '[L_原価更新ﾛｸﾞF] 登録, 処理ID取得
        afInsertGenkaKoushinLog(1)
    End if

    '処理IDが取得できていなければ処理を中断
    If Clng(aplngGenkaKoushinShoriId(0)) = 0 Then
        Exit Function
    End If

    '必要であれば表示順から店舗CDを取得
    If apintRecipePhase = P_CON_SHORI_MODE_MENU And apintPhase = P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU  And aplngTenpoCd <> 0 Then
        If apintMeisaiTani = P_CON_MENUTANI_TENPO Then
            If Not afGetTenpoIdx() Then
                Exit Function
            End If
        Else
            aplngSeiTenpoCd = aplngTenpoCd
        End If
    End If

    'バッチ起動
    If Not afExecuteTWP320(xExeMode) Then
        Exit Function
    End If

    afGenkaKoushin = True
End Function
%>

<% '明細HTML作成 %>
<%
Sub asCreateHtml_DL()
'************************************************************************
'*  関数名　　: Sub asCreateHtml_DL()
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 17.06.15 新規作成 by ishikawa
'************************************************************************
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<%'CSVダウンロード用%>
  <form name="frmRecipeDownload" id="frmRecipeDownload" action="../tmf310/recipe_csvDownload.asp" method="POST" target="_self" onsubmit="return false">
    <input type="hidden" id="hidPhaseDL"                name="hidPhaseDL"               >
    <input type="hidden" id="hidMenuPhase"              name="hidMenuPhase"             value="<%= apintRecipePhase %>">
    <input type="hidden" id="hidLogName"                name="hidLogName"               value="<%= apstrLogName %>">
    <input type="hidden" id="hidSyoriTime"              name="hidSyoriTime"             value="<%= apStrSyoriTime %>">
    <input type="hidden" id="hidMenuSiyoFlg"            name="hidMenuSiyoFlg"           value="<%= apMenuSiyoFlg %>">
      
    <input type="hidden" id="hidKigyoCd"                name="hidKigyoCd"               value="<%= aplngKigyoCd %>">
      
    <input type="hidden" id="hidSelGyotaiList"          name="hidSelGyotaiList"         value="<%= aplngGyotaiCd %>">
    <input type="hidden" id="hidSelTenpoList"           name="hidSelTenpoList"          value="<%= aplngTenpoCd %>">
    <input type="hidden" id="hidMenuGroupList"          name="hidMenuGroupList"         value="<%= apselMenuGroupList %>">
    <input type="hidden" id="hidMenuBumonList"          name="hidMenuBumonList"         value="<%= apselMenuBumonList %>">

    <input type="hidden" id="hidMenuBunrui1List"        name="hidMenuBunrui1List"       value="<%= apselMenuBunrui1List %>">
    <input type="hidden" id="hidMenuBunrui2List"        name="hidMenuBunrui2List"       value="<%= apselMenuBunrui2List %>">

    <input type="hidden" id="hidMenuCodeSearchKbn"      name="hidMenuCodeSearchKbn"     value="<%= apselMenuCodeSearchKbn %>">
    <input type="hidden" id="txtMenuCodeFrom"           name="txtMenuCodeFrom"          value="<%= apstrMenuCodeFrom %>">
    <input type="hidden" id="txtMenuCodeTo"             name="txtMenuCodeTo"            value="<%= apstrMenuCodeTo %>">
    <input type="hidden" id="hidMenuCodeMulti"          name="hidMenuCodeMulti"         value="<%= apstrMenuCodeMulti %>">

    <input type="hidden" id="hidSearchMenuNm"           name="hidSearchMenuNm"          value="<%= apstrSearchMenuNm %>">

    <input type="hidden" id="hidSyokuzaiShiteiCd"       name="hidSyokuzaiShiteiCd"      value="<%= apstrSyokuzaiShiteiCd %>">

    <input type="hidden" id="hidSyokuzaiCodeSearchKbn"  name="hidSyokuzaiCodeSearchKbn" value="<%= apselSyokuzaiCodeSearchKbn %>">
    <input type="hidden" id="txtSyokuzaiCodeFrom"       name="txtSyokuzaiCodeFrom"      value="<%= apstrSyokuzaiCodeFrom %>">
    <input type="hidden" id="txtSyokuzaiCodeTo"         name="txtSyokuzaiCodeTo"        value="<%= apstrSyokuzaiCodeTo %>">
    <input type="hidden" id="hidSyokuzaiCodeMulti"      name="hidSyokuzaiCodeMulti"     value="<%= apstrSyokuzaiCodeMulti %>">

    <input type="hidden" id="hidSearchSyokuzaiNm"       name="hidSearchSyokuzaiNm"      value="<%= apstrSearchSyokuzaiNm %>">

    <input type="hidden" id="hidMeisaiTani"             name="hidMeisaiTani"            value="<%= apintMeisaiTani %>">
    <input type="hidden" id="hidHanseihinRecipeTani"    name="hidHanseihinRecipeTani"   value="<%= apintHanseihinRecipeTani %>">
    <input type="hidden" id="hidExecuteChk"             name="hidExecuteChk"            value="false">

    <input type="hidden" id="hidTaisyoDate"             name="hidTaisyoDate"            
        value="<%= Trim(right("0000" & request("Taisyo_Year"),4)) & "/" & Trim(right("00" & request("Taisyo_Month"),2)) & "/" & Trim(right("00" & request("Taisyo_Day"),2)) %>">
  </form>
<% End Sub %>

<%
Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by ishikawa
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim objBASP
	
	on error resume next
	
	'フェーズフラグ取得
	apintPhase 		= CInt(Trim(CStr(Request("hidPhase"))))
	apstrLogName 	= cfRequestToCStr("hidLogName")
	Set objBASP 	= Server.CreateObject("BASP21")
	apstrSessionId  = Session.SessionID
	if request("hidStrSyoriTime") <> "" then
		apStrSyoriTime = request("hidStrSyoriTime")
	else
		apStrSyoriTime = cfSetDatetime()
	end if
	apintRecipePhase   				= cint(Request("hidMenuPhase"))
	aplngKigyoCd 					= Trim(CStr(Session("wk_ComCD")))
	apintMeisaiTani 				= cfRequestToCInt("hidMeisaiTani",0)
	apintMeisaiPhase 				= cfRequestToCInt("hidMeisaiPhase",0)
	apintGyotaiTenpoTransitionFlg 	= cfRequestToCInt("hidGyotaiTenpoTransitionFlg",0)
	apintWkUpdAfterUpdFlg			= cfRequestToCInt("hidWkUpdAfterUpdFlg",0)
	apstrWkUpdMenuCd				= cfRequestToCStr("hidWkUpdMenuCd")
	
	'--- 業態CD 店舗CD
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
	select case apintPhase
		case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO
		'検索画面より遷移時(業態/店舗)
			aplngGyotaiCd = Trim(CStr(Request("hidSelGyotaiList")))
			aplngTenpoCd  = Trim(CStr(Request("hidSelTenpoList")))
		case P_CON_SHORI_MODE_MEISAI_TANITU
			if cfRequestToCStr("hidKensakuAfterFlg") = "0" then
			'検索画面より遷移時(単一) 
				if apintMeisaiTani = P_CON_MENUTANI_GYOTAI then
					aplngGyotaiCd = right(Trim(CStr(Request("hidSelGyotaiList"))),4)
					aplngTenpoCd  = 0
				else
					aplngGyotaiCd = 0
					aplngTenpoCd  = Trim(CStr(Request("hidSelTenpoList")))
				end if
			else
			'業態/店舗のﾚｼﾋﾟ済ﾒﾆｭｰ数より遷移
				aplngGyotaiCd = cfRequestToCStr("hidSelGyotaiCd")
				aplngTenpoCd  = cfRequestToCStr("hidSelTenpoCd")
			end if
		case P_CON_SHORI_MODE_MEISAI_MULTI
		'検索画面より遷移時(複数)
			'業態メニュー or 店舗メニュー
			if apintMeisaiTani = P_CON_MENUTANI_GYOTAI then
				aplngGyotaiCd = Trim(CStr(Request("hidSelGyotaiList")))
				aplngTenpoCd  = 0
			else
				aplngGyotaiCd = 0
				aplngTenpoCd  = Trim(CStr(Request("hidSelTenpoList")))
			end if
		case else
		'画面遷移/更新時 
			aplngGyotaiCd = cfRequestToCStr("hidSelGyotaiCd")
			aplngTenpoCd  = cfRequestToCStr("hidSelTenpoCd")		
	end select
	'■■■半製品ﾚｼﾋﾟ■■■
		apintHanseihinRecipeTani 	= cfRequestToCInt("hidHanseihinRecipeTani",0)
		apselDaiBunruiList 			= cfRequestToCStr("hidSelDaiBunruiList")
		apselChuBunruiList 			= cfRequestToCStr("hidSelChuBunruiList")
		apHaisoBumonKbn				= cfRequestToCInt("hidHaisoBumonKbn",0)

	if cfRequestToCStr("hidMenuSiyoFlg") = "" then
		select case apintMeisaiTani
			case P_CON_MENUTANI_GYOTAITENPO
				apMenuSiyoFlg = 9
			case P_CON_MENUTANI_GYOTAI
				apMenuSiyoFlg = 0
			case P_CON_MENUTANI_TENPO
				apMenuSiyoFlg = 1
		end select
	else
		apMenuSiyoFlg = cfRequestToCInt("hidMenuSiyoFlg",0)
	end if	
	apstrKiten 			= cfRequestToCStr("hidKitenbi")
	apstrDateGetsudoTo  = cfRequestToCStr("hidGetsudoTo")
	xYear 				= request("Taisyo_Year")
	xMonth 				= request("Taisyo_Month")
	xDay 				= request("Taisyo_Day")

	if cfRequestToCStr("hidTaisyobi") <> "" then
		apStrTaisyoBi = cfRequestToCStr("hidTaisyobi")
	else
		apStrTaisyoBi = right("0000" & xYear,4) & "/" & right("00" & xMonth,2) & "/" & right("00" & xDay,2)
	end if
	
	apintHyojiKensu  = Cint(Request("selKensu"))
	aplngRecNum      = Request("hidRecNum")		'ページのレコードナンバー
	aplngSelPage 	 = Request("hidPageHoukou")
	If aplngSelPage = "" Then
		aplngSelPage = 1
	End If
	apintPageHoukou  = Request("hidPageHoukou")
	if apintPageHoukou = "" then
		apintPageHoukou = 0
	end if
	apintMenuMeisai_MaxCount	= cfRequestToCInt("selDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	
	apselMenuGroupList 			= cfRequestToCStr("hidMenuGroupList")
	apselMenuBumonList 			= cfRequestToCStr("hidMenuBumonList")
	apselMenuBunrui1List 		= cfRequestToCStr("hidMenuBunrui1List")
	apselMenuBunrui2List 		= cfRequestToCStr("hidMenuBunrui2List")
	apselMenuCodeSearchKbn 		= cfRequestToCInt("hidMenuCodeSearchKbn",0)
	apstrMenuCodeFrom 			= cfRequestToCStr("txtMenuCodeFrom")
	apstrMenuCodeTo 			= cfRequestToCStr("txtMenuCodeTo")
	apstrMenuCodeMulti 			= cfRequestToCStr("hidMenuCodeMulti")
	apstrSearchMenuNm			= cfRequestToCStrWithBASP("hidSearchMenuNm", objBASP)
	apselSyokuzaiCodeSearchKbn 	= cfRequestToCInt("hidSyokuzaiCodeSearchKbn",0)
	apstrSyokuzaiCodeFrom 		= cfRequestToCStr("txtSyokuzaiCodeFrom")
	apstrSyokuzaiCodeTo 		= cfRequestToCStr("txtSyokuzaiCodeTo")
	apstrSyokuzaiCodeMulti 		= cfRequestToCStr("hidSyokuzaiCodeMulti")
	apstrSearchSyokuzaiNm		= cfRequestToCStrWithBASP("hidSearchSyokuzaiNm", objBASP)	
	apstrSyokuzaiShiteiCd		= cfRequestToCStr("hidSyokuzaiShiteiCd")
	apintZeiHyojiKbn		    = cfRequestToCInt("hidZeiHyojiKbn", 0)
	'■食材変更
	if cfRequestToCStr("hidBeforeSyokuzaiCd") <> "" then
		apstrChangeBeforeSyokuzaiCd = cfRequestToCStr("hidBeforeSyokuzaiCd")
	else
		apstrChangeBeforeSyokuzaiCd = apstrSyokuzaiShiteiCd
	end if
	apstrChangeAfterSyokuzaiCd = cfRequestToCStr("hidAfterSyokuzaiCd")
	
	apintErrFlg = 0
	
		
	Set objBASP = Nothing
end sub

function afDelWk()
'************************************************************************
'*	ファイル名	: Sub afDelWk
'*	版数		: 001
'*	機能概要	: ワーク削除
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afDelWk = False

	on error resume next


	Set xParameterList = New ParameterList
	
	'■業態登録
	xSql = ""
	xSql = xSql & "DELETE FROM "
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■	
		select case apintPhase
			case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO
				xSql = xSql & " WTM_ﾚｼﾋﾟ業態店舗明細 "
			case P_CON_SHORI_MODE_MEISAI_TANITU
				xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細 "
			case P_CON_SHORI_MODE_MEISAI_MULTI
				xSql = xSql & " WTM_ﾚｼﾋﾟ複数明細 "
		end select
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細 "
	end if
	xSql = xSql & "  WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "  AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelWk(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
	End If
	
	afDelWk = true
	
end function

function afCreateWkTanitu
'************************************************************************
'*	ファイル名	: Sub afCreateWkTanitu
'*	版数		: 001
'*	機能概要	: 単一画面用ワーク作成
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*	              (レシピダウンロード)   
'*	                recipe_csvDownload.asp afSelectMeisai_SHORI_MODE_MEISAI_TANITU
'*	              (半製品レシピダウンロード)
'*	                recipe_csvDownload.asp afSelectMeisai_SHORI_MODE_HANSEIHIN
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xMenuGroup
Dim xMenuBumon
Dim xMenuBunrui1
Dim xMenuBunrui2

	afCreateWkTanitu = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO WTM_ﾚｼﾋﾟ単一明細 "
	xSql = xSql & "(SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",業態CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",コード"
	xSql = xSql & ",名称"
	xSql = xSql & ",設定単位"
	xSql = xSql & ",設定食材数_共通"
	xSql = xSql & ",設定食材数_新"
	xSql = xSql & ",新区分"
	xSql = xSql & ",売価"
	xSql = xSql & ",原価"
	xSql = xSql & ",原価率"
	xSql = xSql & ",更新対象ﾌﾗｸﾞ"
	xSql = xSql & ",添付存在ﾌﾗｸﾞ)"
	xSql = xSql & " "
	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		xSql = xSql & " SELECT"
		xSql = xSql & " ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.企業CD"
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.業態CD"
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.店舗CD"
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD"
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名称"
		
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & ",CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL"
			xSql = xSql & " THEN 0"
			xSql = xSql & " ELSE (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL THEN 0 ELSE 1 END)"
			xSql = xSql & " END AS 設定単位 "
		else
		'店舗メニュー
			xSql = xSql & ",CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL"
			xSql = xSql & " THEN 2"
			xSql = xSql & " ELSE (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL THEN 2 "
			xSql = xSql & " ELSE (CASE WHEN 第二ﾚｼﾋﾟ_新.企業CD IS NOT NULL THEN 1 "
			xSql = xSql & " ELSE (CASE WHEN 第二ﾚｼﾋﾟ_共通.企業CD IS NOT NULL THEN 1 ELSE 2 END)"
			xSql = xSql & " END)"
			xSql = xSql & " END)"
			xSql = xSql & " END AS 設定単位 "
		end if
		
		'設定食材数
		xSql = xSql & " ,CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL"
		xSql = xSql & "  THEN 第一ﾚｼﾋﾟ_共通.食材数"
		xSql = xSql & "  ELSE "
		xSql = xSql & "   (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL"
		xSql = xSql & "    THEN 第一ﾚｼﾋﾟ_共通.食材数  "
		xSql = xSql & "    ELSE"
		xSql = xSql & "      (CASE WHEN 第二ﾚｼﾋﾟ_新.企業CD IS NOT NULL THEN 第二ﾚｼﾋﾟ_共通.食材数 ELSE  ISNULL(第二ﾚｼﾋﾟ_共通.食材数,0) END)"
		xSql = xSql & "    END"
		xSql = xSql & "   )"
		xSql = xSql & "  END"
		xSql = xSql & "  AS 共通食材数 "
		
		xSql = xSql & " ,CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL"
		xSql = xSql & "  THEN 第一ﾚｼﾋﾟ_新.食材数  "
		xSql = xSql & "  ELSE"
		xSql = xSql & "   (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL"
		xSql = xSql & "    THEN 0 "
		xSql = xSql & "    ELSE  (CASE WHEN 第二ﾚｼﾋﾟ_新.企業CD IS NOT NULL THEN 第二ﾚｼﾋﾟ_新.食材数 ELSE  ISNULL(第二ﾚｼﾋﾟ_新.食材数,0) END)"
		xSql = xSql & "    END"
		xSql = xSql & "    )"
		xSql = xSql & "  END"
		xSql = xSql & "  AS 新食材数 "
		
		xSql = xSql & " ,ﾒﾆｭｰﾏｽﾀ.新旧区分 新区分 "
		xSql = xSql & " ,CASE WHEN ? = 2 AND ﾒﾆｭｰﾏｽﾀ.消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ﾒﾆｭｰﾏｽﾀ.売価 * 100 / (100 + (CASE WHEN ﾒﾆｭｰﾏｽﾀ.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END))"
		xSql = xSql & "       WHEN ? = 1 AND ﾒﾆｭｰﾏｽﾀ.消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ﾒﾆｭｰﾏｽﾀ.売価 * (100 + (CASE WHEN ﾒﾆｭｰﾏｽﾀ.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100"
		xSql = xSql & "       ELSE ﾒﾆｭｰﾏｽﾀ.売価"
		xSql = xSql & " END AS 売価"
		xSql = xSql & " ,CASE WHEN ? = 2 AND ﾒﾆｭｰﾏｽﾀ.消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(ﾒﾆｭｰﾏｽﾀ.原価 * 100 / (100 + (CASE WHEN ﾒﾆｭｰﾏｽﾀ.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"
		xSql = xSql & "       WHEN ? = 1 AND ﾒﾆｭｰﾏｽﾀ.消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(ﾒﾆｭｰﾏｽﾀ.原価 * (100 + (CASE WHEN ﾒﾆｭｰﾏｽﾀ.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
		xSql = xSql & "       ELSE ﾒﾆｭｰﾏｽﾀ.原価"
		xSql = xSql & " END AS 原価"
		xSql = xSql & " ,ﾒﾆｭｰﾏｽﾀ.原価率 "
		xSql = xSql & " ,0 as 更新対象ﾌﾗｸﾞ "
		xSql = xSql & " ,CASE WHEN M_企業修正.企業CD IS NULL THEN 9 "
		xSql = xSql & "  ELSE (CASE WHEN M_ﾒﾆｭｰﾚｼﾋﾟ添付.企業CD IS NULL THEN 0 ELSE 1 END) END AS 添付存在ﾌﾗｸﾞ"
		xSql = xSql & " FROM (SELECT CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
		xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
		xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
		xSql = xSql & "              END AS 軽減税率,"
		xSql = xSql & "              CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
		xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
		xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
		xSql = xSql & "              END AS 消費税率"
		xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率,"
		xSql = xSql & " (SELECT 企業CD "
		
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " ,業態CD,0 as 店舗CD "
		else
		'店舗メニュー
			xSql = xSql & " ,業態CD,店舗CD "
		end if
		xSql = xSql & " ,ﾒﾆｭｰCD "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新原価 ELSE 原価 END ELSE 原価 END AS 原価 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新売価 ELSE 売価 END ELSE 売価 END AS 売価 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新原価率 ELSE 原価率 END ELSE 原価率 END AS 原価率 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新予約日 ELSE 予約日 END ELSE 予約日 END AS 予約日 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 1 ELSE 0 END ELSE 0 END AS 新旧区分 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新消費税区分 ELSE 消費税区分 END ELSE 消費税区分 END AS 消費税区分 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新消費税率区分 ELSE 消費税率区分 END ELSE 消費税率区分 END AS 消費税率区分 "
				
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " FROM M_ﾒﾆｭｰ "
			xSql = xSql & " WHERE  "
			xSql = xSql & " M_ﾒﾆｭｰ.企業CD=?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			xSql = xSql & " AND "
			xSql = xSql & " M_ﾒﾆｭｰ.業態CD=?"
			Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
		else
		'店舗メニュー
			xSql = xSql & " FROM M_店舗ﾒﾆｭｰ "
			xSql = xSql & " INNER JOIN MT_店舗選択表示 "
			xSql = xSql & " ON M_店舗ﾒﾆｭｰ.企業CD = MT_店舗選択表示.表示企業CD "
			xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD = MT_店舗選択表示.表示店舗CD "
			xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
			xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " WHERE  "
			xSql = xSql & " M_店舗ﾒﾆｭｰ.企業CD=?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			xSql = xSql & " AND "
			if apintGyotaiTenpoTransitionFlg = 1 then
				xSql = xSql & " MT_店舗選択表示.表示店舗CD=?"
			else
				xSql = xSql & " MT_店舗選択表示.表示順=?"
			end if
			Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
		end if
		
		xSql = xSql & " AND 予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND ISNULL(終了日,'9999/99/99') >= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	
		xSql = xSql & " ) AS ﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & "  "
'		xSql = xSql & afMeisaiSyokuzaiSqlWhere(xParameterList,apMenuSiyoFlg,"ﾒﾆｭｰﾏｽﾀ")		
		
		xSql = xSql & " LEFT JOIN  "
		'ﾚｼﾋﾟﾏｽﾀJOIN
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0  "
			xSql = xSql & " AND 業態CD=?"
			Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第二ﾚｼﾋﾟ_共通.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数,ﾚｼﾋﾟ区分 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " AND 業態CD=?"
			Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD,ﾚｼﾋﾟ区分 "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第二ﾚｼﾋﾟ_新.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,0 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=0  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0  "
			xSql = xSql & " AND 業態CD=?"
			Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第一ﾚｼﾋﾟ_共通.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,0 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数,ﾚｼﾋﾟ区分 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=0  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " AND 業態CD=?"
			Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD,ﾚｼﾋﾟ区分 "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第一ﾚｼﾋﾟ_新.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
		else
		'店舗メニュー
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,店舗CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " LEFT JOIN M_店舗 "
			xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
			xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD  "
			xSql = xSql & " INNER JOIN MT_店舗選択表示 "
			xSql = xSql & " ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD "
			xSql = xSql & " AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD "
			xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
			xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0  "
			if apintGyotaiTenpoTransitionFlg = 1 then
				xSql = xSql & " AND MT_店舗選択表示.表示店舗CD=?"
			else
				xSql = xSql & " AND MT_店舗選択表示.表示順=?"
			end if
			Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第二ﾚｼﾋﾟ_共通.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,M_店舗.店舗CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数,ﾚｼﾋﾟ区分 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " LEFT JOIN M_店舗 "
			xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
			xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD  "
			xSql = xSql & " INNER JOIN MT_店舗選択表示 "
			xSql = xSql & " ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD "
			xSql = xSql & " AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD "
			xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
			xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			if apintGyotaiTenpoTransitionFlg = 1 then
				xSql = xSql & " AND MT_店舗選択表示.表示店舗CD=?"
			else
				xSql = xSql & " AND MT_店舗選択表示.表示順=?"
			end if
			Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,店舗CD,ﾒﾆｭｰCD,ﾚｼﾋﾟ区分 "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第二ﾚｼﾋﾟ_新.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0 "
			xSql = xSql & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第一ﾚｼﾋﾟ_共通.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第一ﾚｼﾋﾟ_新.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			
		end if
		
		'添付
		xSql = xSql & " LEFT JOIN  M_企業修正"
		xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD =  M_企業修正.企業CD "
		xSql = xSql & " AND 食の安心情報ｻｰﾋﾞｽ使用区分 = 1 "
		xSql = xSql & " LEFT JOIN  M_ﾒﾆｭｰﾚｼﾋﾟ添付"
		xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD =  M_ﾒﾆｭｰﾚｼﾋﾟ添付.企業CD "
		
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD =  M_ﾒﾆｭｰﾚｼﾋﾟ添付.業態CD "
		else
		'店舗メニュー
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD =  M_ﾒﾆｭｰﾚｼﾋﾟ添付.店舗CD "
		end if
		xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD =  M_ﾒﾆｭｰﾚｼﾋﾟ添付.ﾒﾆｭｰCD "
			
		xSql = xSql & " WHERE 1=1 "
	
		xSql = xSql & afMeisaiSqlWhere(xParameterList,apMenuSiyoFlg,"ﾒﾆｭｰﾏｽﾀ")
		xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,apMenuSiyoFlg,"ﾒﾆｭｰﾏｽﾀ",1)
						
	else
	'■■■半製品ﾚｼﾋﾟ■■■

		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時
		xSql = xSql & ",マスタ.企業CD"
		xSql = xSql & ",0 AS 業態CD"
		if cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_KIGYO Then
		'企業単位
			xSql = xSql & ",0 AS 店舗CD"
		else
		'店舗単位
			xSql = xSql & ",MT_店舗選択表示.表示店舗CD "
		end if
		xSql = xSql & ",マスタ.企業食材CD"
		xSql = xSql & ",マスタ.企業食材名称"
		
		if cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_KIGYO Then
		'企業単位
			xSql = xSql & ",3 AS 設定単位 "
		else
		'店舗単位
			xSql = xSql & ",2 AS 設定単位 "
		end if
		
		'設定食材数
		'共通食材数
		xSql = xSql & " ,CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NULL THEN 0 ELSE 第一ﾚｼﾋﾟ_共通.食材数 END AS 共通食材数 "
		'新食材数
		xSql = xSql & " ,CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NULL THEN 0 ELSE 第一ﾚｼﾋﾟ_新.食材数 END AS 新食材数 "

		'新旧区分
		xSql = xSql & " ,CASE WHEN 新半製品開始日 <> '9999/99/99' THEN case when 新半製品開始日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 1 ELSE 0 END ELSE 0 END AS 新旧区分 "
		'売価
		xSql = xSql & " ,0 AS 売価 "
		'原価
		xSql = xSql & " ,CASE WHEN 新半製品開始日 <> '9999/99/99' AND 新半製品開始日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN "
		xSql = xSql & "      CASE WHEN ? = 2 AND 業者企業食材.消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "           THEN ROUND(新半製品原価 * 100 / (100 + (CASE WHEN 業者企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"
		xSql = xSql & "           WHEN ? = 1 AND 業者企業食材.消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "           THEN ROUND(新半製品原価 * (100 + (CASE WHEN 業者企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
		xSql = xSql & "           ELSE 新半製品原価"
		xSql = xSql & "      END "
		xSql = xSql & " ELSE "
		xSql = xSql & "      CASE WHEN ? = 2 AND 業者企業食材.消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "           THEN ROUND(半製品原価 * 100 / (100 + (CASE WHEN 業者企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"
		xSql = xSql & "           WHEN ? = 1 AND 業者企業食材.消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "           THEN ROUND(半製品原価 * (100 + (CASE WHEN 業者企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
		xSql = xSql & "           ELSE 半製品原価"
		xSql = xSql & "      END "
		xSql = xSql & " END AS 原価 "
		'原価率
		xSql = xSql & " ,0 AS 原価率 "
		xSql = xSql & " ,0 as 更新対象ﾌﾗｸﾞ "
		xSql = xSql & " ,9 AS 添付存在ﾌﾗｸﾞ "
		
		'xSql = xSql & " FROM"
		xSql = xSql & " FROM (SELECT CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
		xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
		xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
		xSql = xSql & "              END AS 軽減税率,"
		xSql = xSql & "              CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
		xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
		xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
		xSql = xSql & "              END AS 消費税率"
		xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率,"
		xSql = xSql & " (SELECT * "
		
		xSql = xSql & " FROM M_企業食材"
		xSql = xSql & "  WHERE M_企業食材.企業CD=?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
		xSql = xSql & "  AND M_企業食材.半製品区分=1"
		xSql = xSql & " ) AS マスタ"
		xSql = xSql & " LEFT JOIN ("
		xSql = xSql & "	     SELECT 食材ID, 企業CD, 消費税率区分"
		xSql = xSql & "            ,CASE WHEN 新消費税区分開始日 <> '9999/99/99' THEN case when 新消費税区分開始日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "             THEN 新消費税区分 ELSE 消費税区分 END ELSE 消費税区分 END AS 消費税区分 "
		xSql = xSql & "	FROM M_業者企業食材) AS 業者企業食材"
		xSql = xSql & " ON 業者企業食材.企業CD = マスタ.企業CD "
		xSql = xSql & " AND 業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)  '対象日
		xSql = xSql & " LEFT JOIN M_業態 "
		xSql = xSql & " ON M_業態.企業CD = マスタ.企業CD "
		
		'ﾚｼﾋﾟﾏｽﾀJOIN
		if cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_KIGYO Then
		'企業単位
			xSql = xSql & " LEFT JOIN (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=3  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 0  "
			xSql = xSql & " AND 業態CD=0"
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=3  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " AND 業態CD=0"
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			xSql = xSql & "  "
		else
		'店舗単位
			xSql = xSql & " INNER JOIN MT_店舗選択表示 "
			xSql = xSql & " ON マスタ.企業CD = MT_店舗選択表示.表示企業CD "
			if apintGyotaiTenpoTransitionFlg = 1 then
				xSql = xSql & " AND MT_店舗選択表示.表示店舗CD=?"
			else
				xSql = xSql & " AND MT_店舗選択表示.表示順=?"
			end if
			Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
			xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
			xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			
			xSql = xSql & " LEFT JOIN (SELECT M_店舗ﾚｼﾋﾟ.企業CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " INNER JOIN MT_店舗選択表示 "
			xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = MT_店舗選択表示.表示企業CD "
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = MT_店舗選択表示.表示店舗CD "
			xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
			xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			
			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 0 "
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.企業CD=?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			if apintGyotaiTenpoTransitionFlg = 1 then
				xSql = xSql & " AND MT_店舗選択表示.表示店舗CD=?"
			else
				xSql = xSql & " AND MT_店舗選択表示.表示順=?"
			end if
			Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD		
			xSql = xSql & " GROUP BY 企業CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN (SELECT M_店舗ﾚｼﾋﾟ.企業CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " INNER JOIN MT_店舗選択表示 "
			xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = MT_店舗選択表示.表示企業CD "
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = MT_店舗選択表示.表示店舗CD "
			xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
			xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日

			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.企業CD=?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
			if apintGyotaiTenpoTransitionFlg = 1 then
				xSql = xSql & " AND MT_店舗選択表示.表示店舗CD=?"
			else
				xSql = xSql & " AND MT_店舗選択表示.表示順=?"
			end if
			Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD		
			xSql = xSql & " GROUP BY 企業CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
		end if
		
		xSql = xSql & " WHERE 1=1 "
		
		xSql = xSql & afMeisaiHanseihinSyokuzaiSqlWhere(xParameterList)
		xSql = xSql & afMeisaiHanseihinSyokuzaiSqlWhere2(xParameterList)
	end if
	
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afCreateWkTanitu(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
	End If
		
	afCreateWkTanitu = true
end function	

function afGetWkTanituData(xHanseihinDelDataFlg)
'************************************************************************
'*	ファイル名	: Sub afGetWkTanituData
'*	版数		: 001
'*	機能概要	: 単一画面用ワークデータ取得
'*	備考		: xHanseihinDelDataFlg 1 更新対象ﾌﾗｸﾞのﾃﾞｰﾀのみ (ワークチェック用 半製品削除用データ抽出用)
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afGetWkTanituData = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = "SELECT SESSIONID,作成日時,WTM_ﾚｼﾋﾟ単一明細.企業CD,WTM_ﾚｼﾋﾟ単一明細.業態CD,WTM_ﾚｼﾋﾟ単一明細.店舗CD,コード,名称,設定単位,設定食材数_共通,設定食材数_新,新区分,売価,原価,原価率,更新対象ﾌﾗｸﾞ,添付存在ﾌﾗｸﾞ "
	xSql = xSql & " FROM WTM_ﾚｼﾋﾟ単一明細 "
	
	xSql = xSql & " WHERE SESSIONID = ?"	
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & " AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
	xSql = xSql & " AND 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD
	
	'更新対象ﾌﾗｸﾞのﾃﾞｰﾀのみ (ワークチェック用 半製品 TMPデータ削除用)
	if xHanseihinDelDataFlg = 1 then
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
		if apintPhase = P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE and apMenuSiyoFlg = P_CON_TENPOMENU then
			xSql = xSql & " AND 設定単位 = ?"
			Call xParameterList.AddNumeric(P_CON_RECIPEKBN_TENPO, 1, 0)			'設定単位(店舗)
		end if
	end if
	
	xSql = xSql & " ORDER BY コード "
	if xHanseihinDelDataFlg = 1 then
		apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,xListCnt, xListTbl,"afGetWkTanituData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	else
		apSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintHyojiKensu,aplngRecNum, xListCnt, xListTbl,"afGetWkTanituData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	end if
	select case apSearchResult
	case SQL_NG
		Response.Write("err")
		apintErrFlg = SQL_NG
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Write("data_none")
		Exit function
	case SQL_SUCCESS
	end select
		
	afGetWkTanituData = true
end function

function afUpdWkData()
'************************************************************************
'*	ファイル名	: Sub afUpdWkData
'*	版数		: 001
'*	機能概要	: 明細画面用ワークデータ更新
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim objBASP
Dim xCode
Dim xCode1
Dim xCode2

	afUpdWkData = False

	on error resume next
	
	if request("hidKoushinCnt") <> "" then
		
		for xIdx = 0 to cfRequestToCInt("hidKoushinCnt",0)
			select case apintPhase
				case P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO
				'明細業態店舗画面 遷移
					xCode = cfRequestToCStr("hidCode" & xIdx)
					xCode1 = cint(left(xCode,4))
					xCode2 = cint(right(xCode,4))
				case P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI
				'明細単一/複数画面 遷移/原価更新表示 食材変更画面表示
					Set objBASP = Server.CreateObject("BASP21")
					xCode = cfRequestToCStrWithBASP("hidCode" & xIdx, objBASP)
					Set objBASP  = Nothing
			end select
			if apintPhase = P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE then
			'■■■■■切替■■■■■
				select case apintMeisaiPhase
					case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
					'明細業態店舗画面 遷移
						xCode = cfRequestToCStr("hidCode" & xIdx)
						xCode1 = cint(left(xCode,4))
						xCode2 = cint(right(xCode,4))
					case P_CON_SHORI_MODE_MEISAIPHASE_TANITU,P_CON_SHORI_MODE_MEISAIPHASE_MULTI
					'明細単一/複数画面 遷移/原価更新表示 食材変更画面表示
						Set objBASP = Server.CreateObject("BASP21")
						xCode = cfRequestToCStrWithBASP("hidCode" & xIdx, objBASP)
						Set objBASP  = Nothing
				end select
			end if
			
			Set xParameterList = New ParameterList
			
			
			if not (apintWkUpdAfterUpdFlg = 1 and apintPhase = P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU and cstr(trim(xCode)) = apstrWkUpdMenuCd) then
			'通常ワーク更新
				'SQL文	
				select case apintPhase
					case P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO
						xSql = "UPDATE WTM_ﾚｼﾋﾟ業態店舗明細 SET "
					case P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU
						xSql = "UPDATE WTM_ﾚｼﾋﾟ単一明細 SET "
					case P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI
						xSql = "UPDATE WTM_ﾚｼﾋﾟ複数明細 SET "
				end select
				
				if apintPhase = P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE then
				'■■■■■切替■■■■■
					select case apintMeisaiPhase
						case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
							xSql = "UPDATE WTM_ﾚｼﾋﾟ業態店舗明細 SET "
						case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
							xSql = "UPDATE WTM_ﾚｼﾋﾟ単一明細 SET "
						case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
							xSql = "UPDATE WTM_ﾚｼﾋﾟ複数明細 SET "
					end select
				end if
				
				if Request("updTaisyo" & xIdx) = "true" then
					xSql = xSql & " 更新対象ﾌﾗｸﾞ = 1"
				else
					xSql = xSql & " 更新対象ﾌﾗｸﾞ = 0"
				end if
				
				select case apintPhase
					case P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU
					'業態/店舗、単一
						if apintRecipePhase = P_CON_SHORI_MODE_MENU then
						'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
							select case apintPhase
								case P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO
									xSql = xSql & "FROM WTM_ﾚｼﾋﾟ業態店舗明細 "
									if cint(xCode2) <> 0 then
									'店舗データ（行）
										xSql = xSql & " INNER JOIN MT_店舗選択表示 "
										xSql = xSql & " ON WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = MT_店舗選択表示.表示企業CD "
										xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = MT_店舗選択表示.表示店舗CD "
										xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
										xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
										Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
									end if
									
								case P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU
									If apMenuSiyoFlg = P_CON_TENPOMENU Then
										xSql = xSql & "FROM WTM_ﾚｼﾋﾟ単一明細 "
										xSql = xSql & " INNER JOIN MT_店舗選択表示 "
										xSql = xSql & " ON WTM_ﾚｼﾋﾟ単一明細.企業CD = MT_店舗選択表示.表示企業CD "
										xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = MT_店舗選択表示.表示店舗CD "
										xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
										xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
										Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
									end if
							end select
						else
						'■■■半製品ﾚｼﾋﾟ■■■
							'企業単位
							if apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
							'企業単位
								xSql = xSql & "FROM WTM_ﾚｼﾋﾟ単一明細 "
								if cint(xCode2) <> 0 then
								'店舗データ（行）
									xSql = xSql & " INNER JOIN MT_店舗選択表示 "
									xSql = xSql & " ON WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = MT_店舗選択表示.表示企業CD "
									xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = MT_店舗選択表示.表示店舗CD "
									xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
									xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
									Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
								end if
							else
							'店舗単位
								xSql = xSql & "FROM WTM_ﾚｼﾋﾟ単一明細 "
								xSql = xSql & " INNER JOIN MT_店舗選択表示 "
								xSql = xSql & " ON WTM_ﾚｼﾋﾟ単一明細.企業CD = MT_店舗選択表示.表示企業CD "
								xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = MT_店舗選択表示.表示店舗CD "
								xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
								xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
								Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
							end if
						end if
					case P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE
						if apintRecipePhase = P_CON_SHORI_MODE_MENU then
						'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
							select case apintMeisaiPhase
								case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
									xSql = xSql & "FROM WTM_ﾚｼﾋﾟ業態店舗明細 "
									if cint(xCode2) <> 0 then
									'店舗データ（行）
										xSql = xSql & " INNER JOIN MT_店舗選択表示 "
										xSql = xSql & " ON WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = MT_店舗選択表示.表示企業CD "
										xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = MT_店舗選択表示.表示店舗CD "
										xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
										xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
										Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
									end if
								case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
									If apMenuSiyoFlg = P_CON_TENPOMENU Then
										xSql = xSql & "FROM WTM_ﾚｼﾋﾟ単一明細 "
										xSql = xSql & " INNER JOIN MT_店舗選択表示 "
										xSql = xSql & " ON WTM_ﾚｼﾋﾟ単一明細.企業CD = MT_店舗選択表示.表示企業CD "
										xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = MT_店舗選択表示.表示店舗CD "
										xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
										xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
										Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
									end if
							end select
						else
						'■■■半製品ﾚｼﾋﾟ■■■
							xSql = xSql & "FROM WTM_ﾚｼﾋﾟ単一明細 "
						end if
				end select
				
				xSql = xSql & " WHERE SESSIONID = ?"	
				Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
				xSql = xSql & " AND 作成日時 = ?"	
				Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
				
				select case apintPhase
					case P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO
					'業態/店舗
						xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = ?"
						Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
						xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = ?"
						Call xParameterList.AddNumeric(xCode1, 4, 0)		'業態CD
						if cint(xCode2) <> 0 then
						'店舗データ（行）
							xSql = xSql & " AND MT_店舗選択表示.表示店舗CD = ?"
							Call xParameterList.AddNumeric(xCode2, 4, 0)		'店舗CD
                        else
							xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = 0 "
						end if
					case P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU
					'単一
						xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.企業CD = ?"
						Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD

					case P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI
					'複数
					xSql = xSql & " AND WTM_ﾚｼﾋﾟ複数明細.企業CD = ?"
					Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
					
				end select
				if apintPhase = P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE then
				'■■■■■切替■■■■■
					select case apintMeisaiPhase
						case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
						'業態/店舗
							xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = ?"
							Call xParameterList.AddNumeric(xCode1, 4, 0)		'業態CD
							if cint(xCode2) <> 0 then
							'店舗データ（行）
								xSql = xSql & " AND MT_店舗選択表示.表示店舗CD = ?"
								Call xParameterList.AddNumeric(xCode2, 4, 0)		'店舗CD
							end if
						case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
						'単一
					end select
				end if
				
				select case apintPhase
					case P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI,P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI
					'明細単一画面遷移表示
						xSql = xSql & " AND コード = ?"
						Call xParameterList.AddVarchar(xCode, 20)			'ﾒﾆｭｰCD or 食材CD(半製品)
				end select
				if apintPhase = P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE then
				'■■■■■切替■■■■■
					select case apintMeisaiPhase
						case P_CON_SHORI_MODE_MEISAIPHASE_TANITU,P_CON_SHORI_MODE_MEISAIPHASE_MULTI
						'明細単一画面遷移表示
							xSql = xSql & " AND コード = ?"
							Call xParameterList.AddVarchar(xCode, 20)			'ﾒﾆｭｰCD or 食材CD(半製品)
					end select
				end if
				'Call csOutputSqlLogDebug_Param("afUpdWkTanituData", xSql, xParameterList, apblnConst_DebugMode)
				'SQL発行
				If xSql <> "" Then
					If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkData(meisai_ajax_search.asp):ACT1", apstrLogName, apblnConst_DebugMode)) Then
						Set xParameterList = Nothing
						Response.Write("err")
						apintErrFlg = SQL_NG
						Exit Function
					End If
				End If
			
			else
			'レシピ設定画面更新後、対象メニュー更新
				
				xSql = "UPDATE WTM_ﾚｼﾋﾟ単一明細 SET "
				
				if Request("updTaisyo" & xIdx) = "true" then
					xSql = xSql & " 更新対象ﾌﾗｸﾞ = 1"
				else
					xSql = xSql & " 更新対象ﾌﾗｸﾞ = 0"
				end if				

				if apintRecipePhase = P_CON_SHORI_MODE_MENU then
				'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
					xSql = xSql & ",設定単位 = "
					If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
					'業態メニュー
						xSql = xSql & " CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL"
						xSql = xSql & " THEN 0"
						xSql = xSql & " ELSE (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL THEN 0 ELSE 1 END)"
						xSql = xSql & " END "
					else
					'店舗メニュー
						xSql = xSql & " CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL"
						xSql = xSql & " THEN 2"
						xSql = xSql & " ELSE (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL THEN 2 "
						xSql = xSql & " ELSE (CASE WHEN 第二ﾚｼﾋﾟ_新.企業CD IS NOT NULL THEN 1 "
						xSql = xSql & " ELSE (CASE WHEN 第二ﾚｼﾋﾟ_共通.企業CD IS NOT NULL THEN 1 ELSE 2 END)"
						xSql = xSql & " END)"
						xSql = xSql & " END)"
						xSql = xSql & " END "
					end if
					xSql = xSql & " ,名称 = ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名称 "
					xSql = xSql & " ,売価 = ﾒﾆｭｰﾏｽﾀ.売価 "
					xSql = xSql & " ,新区分 = ﾒﾆｭｰﾏｽﾀ.新旧区分 "
					xSql = xSql & " ,原価 = ﾒﾆｭｰﾏｽﾀ.原価 "
					xSql = xSql & " ,原価率 = ﾒﾆｭｰﾏｽﾀ.原価率 "
					xSql = xSql & " , "
				else
					if cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_KIGYO Then
					'企業単位
						xSql = xSql & ",設定単位 = 3 "
					else
					'店舗単位
						xSql = xSql & ",設定単位 = 2 "
					end if
					'新旧区分
					xSql = xSql & " ,新区分 = "
					xSql = xSql & "  CASE WHEN 新半製品開始日 <> '9999/99/99' THEN case when 新半製品開始日 <= ?"
					Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
					xSql = xSql & "  THEN 1 ELSE 0 END ELSE 0 END "
					'原価
					xSql = xSql & " ,原価 = "
					xSql = xSql & "  CASE WHEN 新半製品開始日 <> '9999/99/99' THEN case when 新半製品開始日 <= ?"
					Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
					xSql = xSql & "  THEN 新半製品原価 ELSE 半製品原価 END ELSE 半製品原価 END "
					xSql = xSql & " , "
				
				end if
				
				xSql = xSql & afUpdAfterWkUpdCommonSql(xParameterList)
				
				xSql = xSql & " WHERE SESSIONID = ?"	
				Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
				xSql = xSql & " AND 作成日時 = ?"	
				Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時	
				xSql = xSql & " AND コード = ?"
				Call xParameterList.AddVarchar(xCode, 20)			'ﾒﾆｭｰCD or 食材CD(半製品)
				
				'SQL発行
				If xSql <> "" Then
					If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkData(meisai_ajax_search.asp):ACT2", apstrLogName, apblnConst_DebugMode)) Then
						Set xParameterList = Nothing
						Response.Write("err")
						apintErrFlg = SQL_NG
						Exit Function
					End If
				End If
			
			end if
		next
	end if
		
	afUpdWkData = true
end function
	
function afInsertGenkaKoushinLog(ByVal vInsertCount)
'************************************************************************
'*	ファイル名	: Function afInsertGenkaKoushinLog
'*	版数		: 004
'*	機能概要	: [L_原価更新ﾛｸﾞF] に登録し、登録した処理IDを取得する
'*  引数        : 登録する件数（最大2件）
'*	備考		:
'*  更新履歴    : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
Dim xIdx
Dim xSql
Dim xParameterList
Dim xCnt
Dim xShoriId

	on error resume next

    For xIdx = 1 To vInsertCount
	    Set xParameterList = New ParameterList
	
	    'SQL文（INSERT）
	    xSql = ""
        xSql = xSql & "INSERT INTO [L_原価更新ﾛｸﾞF] ( "
        xSql = xSql & "       [企業CD]  "
        xSql = xSql & "      ,[処理ｽﾃｰﾀｽ]  "
        xSql = xSql & "      ,[ﾊﾞｯﾁ起動日時]  "
        xSql = xSql & "      ,[ﾊﾞｯﾁ終了日時]  "
        xSql = xSql & "      ,[ﾊﾞｯﾁ最新更新日時]  "
        xSql = xSql & "      ,[実行ﾕｰｻﾞID]  "
        xSql = xSql & "      )  "
	    xSql = xSql & "VALUES ( "
        xSql = xSql & "       ?  "                                  'ﾛｸﾞｵﾝ企業CD
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
        xSql = xSql & "      ," & P_CON_SHORI_STATUS_START & "  "   '処理ｽﾃｰﾀｽ
        xSql = xSql & "      ,?  "                                  'ﾊﾞｯﾁ起動日時
        Call xParameterList.AddVarchar(apStrSyoriTime, 19)
        xSql = xSql & "      ,''  "                                 'ﾊﾞｯﾁ終了日時
        xSql = xSql & "      ,?  "                                  'ﾊﾞｯﾁ最新更新日時
        Call xParameterList.AddVarchar(apStrSyoriTime, 19)
        xSql = xSql & "      ,?  "                                  '実行ﾕｰｻﾞID
        Call xParameterList.AddVarchar(Session("LogonID"), 8)
        xSql = xSql & "      )  "
	
	    'SQL発行
	    If xSql <> "" Then
		    If cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertGenkaKoushinLog(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) <> SQL_SUCCESS Then
			    Set xParameterList = Nothing
			    Response.Write("err_log")
			    apintErrFlg = SQL_NG
			    Exit Function
		    End If
	    End If
		
        'SQL文（処理ID取得）
	    xSql = ""
        xSql = xSql & "SELECT @@IDENTITY AS SCOPE FROM [L_原価更新ﾛｸﾞF] WITH(NOLOCK)"
	
	    'SQL発行
        Set xParameterList = New ParameterList
	    If xSql <> "" Then
		    If cfGetSearchData(xSql, xShoriId, False) <> SQL_SUCCESS Then
			    Set xParameterList = Nothing
			    Response.Write("err_log")
			    apintErrFlg = SQL_NG
			    Exit Function
		    End If
	    End If

	    aplngGenkaKoushinShoriId(xIdx - 1) = xShoriId
    Next
end function

Sub asUpdateGenkaKoushinLog(ByVal vShoriStatus, ByVal vShoriId)
'************************************************************************
'*	ファイル名	: Function asUpdateGenkaKoushinLog
'*	版数		: 004
'*	機能概要	: [L_原価更新ﾛｸﾞF].[処理ｽﾃｰﾀｽ] を更新する
'*	引数		: vShoriStatus : 処理ｽﾃｰﾀｽ
'*                vShoriId     : 処理ID
'*	備考		:
'*  更新履歴    : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	on error resume next

	Set xParameterList = New ParameterList
	
	'SQL文（INSERT）
	xSql = ""
    xSql = xSql & "UPDATE [L_原価更新ﾛｸﾞF] SET "
    xSql = xSql & "       [処理ｽﾃｰﾀｽ] = ?  "
    Call xParameterList.AddNumeric(vShoriStatus, 3, 0)
    xSql = xSql & "      ,[ﾊﾞｯﾁ終了日時] = ?  "
    Call xParameterList.AddVarchar(apStrSyoriTime, 19)
	xSql = xSql & " WHERE [処理ID] = ? "
    Call xParameterList.AddNumeric(vShoriId, 32, 0)
	
	'SQL発行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "asUpdateGenkaKoushinLog(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
            Response.Clear()
			Response.Write("err")
			apintErrFlg = SQL_NG
			Exit Sub
		End If
	End If
end Sub

Function afGetTenpoIdx()
'************************************************************************
'*	関数名		: afGetTenpoIdx 
'*	機能概要	: 表示順から店舗CDを取得
'*	引数		: 
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴    : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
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
	xSql = xSql & "     MT_店舗選択表示 WITH(NOLOCK) "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'対象企業CD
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

function afUpdWkSyokuzaiChangeAfterData()
'************************************************************************
'*	ファイル名	: Sub afUpdWkSyokuzaiChangeAfterData
'*	版数		: 001
'*	機能概要	: 明細画面用ワークデータ更新（食材変更後）
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afUpdWkSyokuzaiChangeAfterData = False

	on error resume next

			
	Set xParameterList = New ParameterList
	
	'SQL文	

	xSql = "UPDATE WTM_ﾚｼﾋﾟ単一明細 SET "
	
	xSql = xSql & afUpdAfterWkUpdCommonSql(xParameterList)
	
	
	xSql = xSql & " WHERE SESSIONID = ?"	
	Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
	xSql = xSql & " AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時	
	xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
	
	'SQL発行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdWkSyokuzaiChangeAfterData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Response.Write("err")
			apintErrFlg = SQL_NG
			Exit Function
		End If
	End If
		
	afUpdWkSyokuzaiChangeAfterData = true
end function
	

function afUpdAfterWkUpdCommonSql(xParameterList)
'************************************************************************
'*	ファイル名	: Sub afUpdAfterWkUpdCommonSql
'*	版数		: 001
'*	機能概要	: レシピデータ更新後ワークアップデート共通SQL作成
'*	備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xSql

	on error resume next
	
	xSql = ""
	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		xSql = xSql & "   設定食材数_共通 =  "
		xSql = xSql & "   CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL "
		xSql = xSql & "   THEN 第一ﾚｼﾋﾟ_共通.食材数 "
		xSql = xSql & "   ELSE (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL "
		xSql = xSql & "          THEN 第一ﾚｼﾋﾟ_共通.食材数   "
		xSql = xSql & "          ELSE (CASE WHEN 第二ﾚｼﾋﾟ_新.企業CD IS NOT NULL THEN 第二ﾚｼﾋﾟ_共通.食材数 ELSE  ISNULL(第二ﾚｼﾋﾟ_共通.食材数,0) END) "
		xSql = xSql & "          END) "
		xSql = xSql & "   END "
		xSql = xSql & " 		 "
		xSql = xSql & "  ,設定食材数_新 =  "
		xSql = xSql & "   CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NOT NULL "
		xSql = xSql & "   THEN 第一ﾚｼﾋﾟ_新.食材数   "
		xSql = xSql & "   ELSE (CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL "
		xSql = xSql & "         THEN 0  "
		xSql = xSql & "         ELSE  (CASE WHEN 第二ﾚｼﾋﾟ_新.企業CD IS NOT NULL THEN 第二ﾚｼﾋﾟ_新.食材数 ELSE  ISNULL(第二ﾚｼﾋﾟ_新.食材数,0) END) "
		xSql = xSql & "         END) "
		xSql = xSql & "   END  "		
		
		xSql = xSql & " FROM WTM_ﾚｼﾋﾟ単一明細 "		
		xSql = xSql & " INNER JOIN "
		xSql = xSql & " (SELECT 企業CD "
		
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " ,業態CD,0 as 店舗CD "
		else
		'店舗メニュー
			xSql = xSql & " ,業態CD,店舗CD "
		end if
		xSql = xSql & " ,ﾒﾆｭｰCD "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新原価 ELSE 原価 END ELSE 原価 END AS 原価 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新売価 ELSE 売価 END ELSE 売価 END AS 売価 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新原価率 ELSE 原価率 END ELSE 原価率 END AS 原価率 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新予約日 ELSE 予約日 END ELSE 予約日 END AS 予約日 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 1 ELSE 0 END ELSE 0 END AS 新旧区分 "
		
		xSql = xSql & " FROM "
		
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " M_ﾒﾆｭｰ "
		else
		'店舗メニュー
			xSql = xSql & " M_店舗ﾒﾆｭｰ "
		end if
			
		xSql = xSql & " ) AS ﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & " ON WTM_ﾚｼﾋﾟ単一明細.企業CD = ﾒﾆｭｰﾏｽﾀ.企業CD "
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.業態CD = ﾒﾆｭｰﾏｽﾀ.業態CD "
		else
		'店舗メニュー
			xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = ﾒﾆｭｰﾏｽﾀ.店舗CD "
		end if
		xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.コード = ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD "
		
		
		xSql = xSql & " LEFT JOIN  "
		'ﾚｼﾋﾟﾏｽﾀJOIN
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0  "
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第二ﾚｼﾋﾟ_共通.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数,ﾚｼﾋﾟ区分 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD,ﾚｼﾋﾟ区分 "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第二ﾚｼﾋﾟ_新.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,0 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=0  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0  "
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第一ﾚｼﾋﾟ_共通.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,0 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数,ﾚｼﾋﾟ区分 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=0  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD,ﾚｼﾋﾟ区分 "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD = 第一ﾚｼﾋﾟ_新.業態CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
		else
		'店舗メニュー
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,店舗CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " LEFT JOIN M_店舗 "
			xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
			xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0  "
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第二ﾚｼﾋﾟ_共通.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,M_店舗.店舗CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数,ﾚｼﾋﾟ区分 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " LEFT JOIN M_店舗 "
			xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
			xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=1  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,店舗CD,ﾒﾆｭｰCD,ﾚｼﾋﾟ区分 "
			xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第二ﾚｼﾋﾟ_新.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 0 "
			xSql = xSql & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第一ﾚｼﾋﾟ_共通.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 0  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第一ﾚｼﾋﾟ_新.店舗CD "
			xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			
		end if
		
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		
		'共通食材数
		xSql = xSql & "  設定食材数_共通 = "
		xSql = xSql & "  CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NULL THEN 0 ELSE 第一ﾚｼﾋﾟ_共通.食材数 END "
		'新食材数
		xSql = xSql & " ,設定食材数_新 = "
		xSql = xSql & "  CASE WHEN 第一ﾚｼﾋﾟ_新.企業CD IS NULL THEN 0 ELSE 第一ﾚｼﾋﾟ_新.食材数 END "
		

		xSql = xSql & " FROM WTM_ﾚｼﾋﾟ単一明細 "
		
		xSql = xSql & " INNER JOIN "
		xSql = xSql & " (SELECT * "
		
		xSql = xSql & " FROM M_企業食材"
		xSql = xSql & "  WHERE M_企業食材.企業CD=?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
		xSql = xSql & "  AND M_企業食材.半製品区分=1"
		xSql = xSql & " ) AS マスタ"
		xSql = xSql & " ON WTM_ﾚｼﾋﾟ単一明細.企業CD = マスタ.企業CD "
		xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.コード = マスタ.企業食材CD "
		
		'ﾚｼﾋﾟﾏｽﾀJOIN
		if cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_KIGYO Then
		'企業単位
			xSql = xSql & " LEFT JOIN (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=3  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 0  "
			xSql = xSql & " AND 業態CD=0"
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN  "
			xSql = xSql & " (SELECT M_ﾚｼﾋﾟ.企業CD,業態CD,1 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾚｼﾋﾟ区分=3  "
			xSql = xSql & " AND ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " AND 業態CD=0"
			xSql = xSql & " GROUP BY M_ﾚｼﾋﾟ.企業CD,業態CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
			xSql = xSql & "  "
		else
		'店舗単位
			xSql = xSql & " LEFT JOIN (SELECT M_店舗ﾚｼﾋﾟ.企業CD,店舗CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 0 "
			xSql = xSql & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD "
			xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = 第一ﾚｼﾋﾟ_共通.店舗CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD "
			xSql = xSql & "  "
			xSql = xSql & " LEFT JOIN (SELECT M_店舗ﾚｼﾋﾟ.企業CD,店舗CD,2 AS 設定単位,ﾒﾆｭｰCD,COUNT(食材CD) AS 食材数 FROM M_店舗ﾚｼﾋﾟ  "
			xSql = xSql & " WHERE ﾒﾆｭｰ区分 = 1  "
			xSql = xSql & " AND 新旧区分 = 2 "
			xSql = xSql & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD "
			xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_新 "
			xSql = xSql & " ON マスタ.企業CD = 第一ﾚｼﾋﾟ_新.企業CD "
			xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = 第一ﾚｼﾋﾟ_新.店舗CD "
			xSql = xSql & " AND マスタ.企業食材CD = 第一ﾚｼﾋﾟ_新.ﾒﾆｭｰCD "
		end if
		
	end if
	
	afUpdAfterWkUpdCommonSql = xSql

end function

	
function afDelTMPMenuRecipe
'************************************************************************
'*	ファイル名	: Sub afDelTMPMenuRecipe
'*	版数		: 001
'*	機能概要	: TMP_レシピ展開_メニュー(半製品)削除
'*	備考		:
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'*              : Rev 18.11.30 食材指定変更を業態側で更新後、店舗側で原価更新を実施しても更新されない不具合を修正 by 末永
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx

	afDelTMPMenuRecipe = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		xSql = "DELETE FROM TMP_レシピ展開_メニュー "
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		xSql = "DELETE FROM TMP_レシピ展開_半製品 "
	end if
	
	xSql = xSql & " WHERE EXISTS"
	
	select case apintMeisaiPhase
		case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
		'■■■WTM_ﾚｼﾋﾟ業態店舗明細(始)■■■		
			xSql = xSql & " (SELECT * FROM WTM_ﾚｼﾋﾟ業態店舗明細"
			xSql = xSql & "  WHERE SESSIONID = ?"	
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xSql = xSql & "  AND 作成日時 = ?"	
			Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
			xSql = xSql & "  AND WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = TMP_レシピ展開_メニュー.企業CD "
			xSql = xSql & "  AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = TMP_レシピ展開_メニュー.業態CD "
			xSql = xSql & "  AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = TMP_レシピ展開_メニュー.店舗CD "
			xSql = xSql & " ) "
		'■■■WTM_ﾚｼﾋﾟ業態店舗明細(終)■■■
		case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
		'■■■WTM_ﾚｼﾋﾟ単一明細(始)■■■
			xSql = xSql & " (SELECT * FROM WTM_ﾚｼﾋﾟ単一明細"
			xSql = xSql & "  WHERE SESSIONID = ?"	
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xSql = xSql & "  AND 作成日時 = ?"	
			Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
			
			if apintRecipePhase = P_CON_SHORI_MODE_MENU then
			'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.企業CD = TMP_レシピ展開_メニュー.企業CD "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.業態CD = TMP_レシピ展開_メニュー.業態CD "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = TMP_レシピ展開_メニュー.店舗CD "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.コード = TMP_レシピ展開_メニュー.メニューCD "
			else
			'■■■半製品ﾚｼﾋﾟ■■■
                xSql = xSql & "  AND 更新対象ﾌﾗｸﾞ = 1"	
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.企業CD = TMP_レシピ展開_半製品.企業CD "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.業態CD = TMP_レシピ展開_半製品.業態CD "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = TMP_レシピ展開_半製品.店舗CD "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ単一明細.コード = TMP_レシピ展開_半製品.半製品企業食材CD "
			end if
			
			xSql = xSql & " ) "
		'■■■WTM_ﾚｼﾋﾟ単一明細(終)■■■
		case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
		'■■■WTM_ﾚｼﾋﾟ複数明細(始)■■■		
			xSql = xSql & " (SELECT * FROM WTM_ﾚｼﾋﾟ複数明細"
			xSql = xSql & "  WHERE SESSIONID = ?"	
			Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
			xSql = xSql & "  AND 作成日時 = ?"	
			Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
			xSql = xSql & "  AND WTM_ﾚｼﾋﾟ複数明細.企業CD = TMP_レシピ展開_メニュー.企業CD "
			xSql = xSql & "  AND WTM_ﾚｼﾋﾟ複数明細.コード = TMP_レシピ展開_メニュー.メニューCD "
			xSql = xSql & " ) "
			
			'業態の場合
			if apintMeisaiTani = P_CON_MENUTANI_GYOTAI then
				Dim xGyotaiList
				xGyotaiList = split(request("hidSelGyotaiList"),",")
				if cint(xGyotaiList(0)) <> 0 then
					for xIdx = 0 to ubound(xGyotaiList)
						if xIdx=0 then
							xSql = xSql & "   AND 業態CD in (?"
							Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
						else
							xSql = xSql & ",?"
							Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
						end if
					next
					xSql = xSql & ") "
				end if	
			else
			'店舗の場合
				Dim xTenpoList
				xTenpoList = split(request("hidSelTenpoList"),",")
				if cint(xTenpoList(0)) <> 0 then
					for xIdx = 0 to ubound(xTenpoList)
						if xIdx=0 then
							xSql = xSql & "   AND 店舗CD in (?"
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						else
							xSql = xSql & ",?"
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						end if
					next
					xSql = xSql & ") "
				end if
			end if
			
		'■■■WTM_ﾚｼﾋﾟ複数明細(終)■■■
	end select
	
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelTMPMenuRecipe(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		Response.Write("err")
		Exit Function
	End If
		
	afDelTMPMenuRecipe = true
end function


function afGenkaKoshinCtrl()
'************************************************************************
'*	ファイル名	: function afGenkaKoshinCtrl
'*	機能概要	: 原価更新処理指示
'*	引数		: なし
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 13.5.30  新規作成 by tamura
'*				: Rev 15.6.24  DLLからEXE起動に変更・処理状況表示対応 by 安田
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
	Dim xIdx
	Dim xLoopCnt
	Dim xMenuPhase
	Dim xWkTorokuFlg	'WM_原価更新対象作成登録データ有無フラグ 0:登録データなし 1:登録データあり
	Dim xLoop2Index		'業態ﾒﾆｭｰの場合のみ 1 店舗ﾒﾆｭｰの場合は 0 （設定単位が業態/店舗で、店舗データ更新用）
	Dim xGyotaiMenuRegistPhase		'業態ﾒﾆｭｰの場合のみ使用 0 業態登録 1 店舗登録（設定単位が業態/店舗用）
	
	afGenkaKoshinCtrl = false
	apstrGyotaiDateTime = ""
    apstrTenpoDateTime = ""
	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		if apintMeisaiPhase = P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO then
			xLoopCnt = 1
		else
			xLoopCnt = 0
		end if
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		xLoopCnt = 0
	end if
	
	for xIdx = 0 to xLoopCnt
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			select case apintMeisaiPhase
				case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
					xMenuPhase = xIdx
				case P_CON_SHORI_MODE_MEISAIPHASE_TANITU,P_CON_SHORI_MODE_MEISAIPHASE_MULTI
					if apMenuSiyoFlg = P_CON_SHORI_MODE_MENU then
						xMenuPhase = P_CON_GYOTAIMENU
					else
						xMenuPhase = P_CON_TENPOMENU
					end if
			end select
		
			if xMenuPhase = P_CON_GYOTAIMENU then
			'業態登録の場合
				for xLoop2Index = 0 to 1
					xGyotaiMenuRegistPhase = xLoop2Index	'0 M_ﾒﾆｭｰ登録用 1 M_店舗ﾒﾆｭｰ登録用
					'マスタ更新時間設定
					If xLoop2Index = P_CON_GYOTAIMENU Then
						apstrMasterKousinTime = cfSetDatetime()
					Else
						apstrMasterKousinTime = cfFormatDateTime(DateAdd("s",1,cfSetDatetime()))
					End If
					
					'WM_原価更新対象作成
					xWkTorokuFlg = 0
					if afInsWMGenka(xMenuPhase,xWkTorokuFlg,xGyotaiMenuRegistPhase)=false then
						exit function
					end if
					
					if xWkTorokuFlg > 0 then
					'WM_原価更新対象に登録あるデータのみEXE実行日時に保持
						
						'マスタ更新時間設定
						If xLoop2Index = P_CON_GYOTAIMENU Then
							apstrGyotaiDateTime = apstrMasterKousinTime
						End If
					end if
				next
			else
			'店舗登録の場合
				xGyotaiMenuRegistPhase = 0	'(使用しない 0固定)
				'マスタ更新時間設定
				apstrMasterKousinTime =cfFormatDateTime(DateAdd("s",2, cfSetDatetime()))
				
				'WM_原価更新対象作成
				xWkTorokuFlg = 0
				if afInsWMGenka(xMenuPhase,xWkTorokuFlg,xGyotaiMenuRegistPhase)=false then
					exit function
				end if

				if xWkTorokuFlg > 0 then
				'WM_原価更新対象に登録あるデータのみEXE実行日時に保持
					apstrTenpoDateTime = apstrMasterKousinTime
				end if
			end if
			
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xMenuPhase = 9				'(使用しないので仮)
			xGyotaiMenuRegistPhase = 0	'(使用しない 0固定)
			'マスタ更新時間設定
			apstrMasterKousinTime = cfSetDatetime()
			
			'WM_原価更新対象作成
			xWkTorokuFlg = 0
			if afInsWMGenka(xMenuPhase,xWkTorokuFlg,xGyotaiMenuRegistPhase)=false then
				exit function
			end if
			end if

	next

	afGenkaKoshinCtrl = true

end function

function afInsWMGenka(vMenuPhase,rTorokuFlg,vGyotaiMenuRegistPhase)
'************************************************************************
'*	ファイル名	: Sub afInsWMGenka
'*	機能概要	: WM_原価更新対象作成
'*	引数		: vMenuPhase  			 ﾒﾆｭｰﾌｪｰｽﾞ 業態/店舗のみ使用
'*				: rTorokuFlg  			 ワーク登録フラグ 0:登録データなし 1:登録データあり
'*				: vGyotaiMenuRegistPhase ﾒﾆｭｰﾏｽﾀ登録ﾌｪｰｽﾞ 0:M_ﾒﾆｭｰ 1:M_店舗ﾒﾆｭｰ 業態ﾒﾆｭｰ登録時に使用 (それ以外は0固定)
'*	戻り値		: True:正常時、False:異常時
'*	備考		: 
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx

	afInsWMGenka = False

	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = " INSERT INTO WM_原価更新対象 "
	xSql = xSql & " (SESSIONID "
	xSql = xSql & " ,作成日時 "
    xSql = xSql & " ,サーバー名 "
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
	xSql = xSql & " ,? "	
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名
	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■
				xSql = xSql & " ,WTM_ﾚｼﾋﾟ業態店舗明細.企業CD "
				if vGyotaiMenuRegistPhase = P_CON_GYOTAIMENU then
					xSql = xSql & " ,CASE WHEN WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = 0 THEN WTM_ﾚｼﾋﾟ業態店舗明細.業態CD ELSE 0 END  "
					xSql = xSql & " ,WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD "
					xSql = xSql & " ,CASE WHEN WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = 0 THEN M_ﾒﾆｭｰ.ﾒﾆｭｰCD ELSE M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD END AS コード "
				else
					xSql = xSql & " ,0 AS 業態CD  "
					xSql = xSql & " ,M_店舗.店舗CD "
					xSql = xSql & " ,M_ﾒﾆｭｰ.ﾒﾆｭｰCD AS コード "
				end if
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " ,WTM_ﾚｼﾋﾟ単一明細.企業CD "
				'業態の場合
				if vMenuPhase = P_CON_GYOTAIMENU then
					if vGyotaiMenuRegistPhase = P_CON_GYOTAIMENU then
						xSql = xSql & " ,業態CD "
						xSql = xSql & " ,0 AS 店舗CD "
					else
					'設定単位が業態/店舗 でM_店舗ﾒﾆｭｰに更新する時
						xSql = xSql & " ,0 AS 業態CD "
						xSql = xSql & " ,M_店舗.店舗CD "
					end if
				else
					xSql = xSql & " ,0 AS 業態CD "
					xSql = xSql & " ,店舗CD "
				end if
				xSql = xSql & " ,コード "	
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■		
				xSql = xSql & " ,WTM_ﾚｼﾋﾟ複数明細.企業CD "
				'業態の場合
				if vMenuPhase = P_CON_GYOTAIMENU then
					if vGyotaiMenuRegistPhase = P_CON_GYOTAIMENU then
						xSql = xSql & " ,業態CD "
						xSql = xSql & " ,0 AS 店舗CD "
					else
					xSql = xSql & " ,0 AS 業態CD "
					xSql = xSql & " ,M_店舗.店舗CD "
					end if
				else
					xSql = xSql & " ,0 AS 業態CD "
					xSql = xSql & " ,店舗CD "
				end if
				xSql = xSql & " ,コード "	
		end select
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		xSql = xSql & " ,企業CD "
		xSql = xSql & " ,0 AS 業態CD "		
		if cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_KIGYO Then
		'企業単位
			xSql = xSql & ",0 AS 店舗CD"
		else
		'店舗単位
			xSql = xSql & ",店舗CD "
		end if
		xSql = xSql & " ,コード "	
	end if
	'メニュー区分
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		xSql = xSql & " ,0 "
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		xSql = xSql & " ,1 "
	end if
	xSql = xSql & " ,1 "	'事前登録フラグ
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■
				xSql = xSql & "  FROM WTM_ﾚｼﾋﾟ業態店舗明細 "
				xSql = xSql & "  LEFT JOIN M_ﾒﾆｭｰ "
				xSql = xSql & "  ON WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_ﾒﾆｭｰ.企業CD  "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = M_ﾒﾆｭｰ.業態CD  "
				xSql = xSql & "  AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = 0 "
				xSql = xSql & "  AND M_ﾒﾆｭｰ.予約日 <= ? "
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				xSql = xSql & "  AND ISNULL(M_ﾒﾆｭｰ.終了日, '9999/99/99') >= ? "
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				if vGyotaiMenuRegistPhase = P_CON_GYOTAIMENU then
					'業態ﾒﾆｭｰ 業態/店舗 のﾃﾞｰﾀ登録用時は使用しない
					xSql = xSql & "  LEFT JOIN M_店舗ﾒﾆｭｰ "
					xSql = xSql & "  ON WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_店舗ﾒﾆｭｰ.企業CD  "
					xSql = xSql & "  AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD  "
					xSql = xSql & "  AND M_店舗ﾒﾆｭｰ.予約日 <= ? "
					Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
					xSql = xSql & "  AND ISNULL(M_店舗ﾒﾆｭｰ.終了日, '9999/99/99') >= ? "
					Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				else
					xSql = xSql & "   INNER JOIN M_店舗 "
					xSql = xSql & "   ON WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_店舗.企業CD  "
					xSql = xSql & "   AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = M_店舗.業態CD  "
				end if
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & "  FROM WTM_ﾚｼﾋﾟ単一明細 "
				if vGyotaiMenuRegistPhase = P_CON_TENPOMENU then
					xSql = xSql & "   LEFT JOIN M_店舗 "
					xSql = xSql & "   ON WTM_ﾚｼﾋﾟ単一明細.企業CD=M_店舗.企業CD "
					xSql = xSql & "   AND WTM_ﾚｼﾋﾟ単一明細.業態CD=M_店舗.業態CD "
				end if
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■		
				xSql = xSql & "  FROM WTM_ﾚｼﾋﾟ複数明細 "
				'業態の場合
				if vMenuPhase = P_CON_GYOTAIMENU then
					xSql = xSql & "  INNER JOIN M_業態 "
					xSql = xSql & "  ON WTM_ﾚｼﾋﾟ複数明細.企業CD = M_業態.企業CD "
					if vGyotaiMenuRegistPhase = P_CON_TENPOMENU then
					'業態ﾒﾆｭｰ 業態/店舗 のﾃﾞｰﾀ登録用 
						xSql = xSql & " 	INNER JOIN M_店舗 "
						xSql = xSql & "     ON M_業態.企業CD = M_店舗.企業CD "
						xSql = xSql & "     AND M_業態.業態CD = M_店舗.業態CD "
					end if
				else
					xSql = xSql & "  INNER JOIN M_店舗 "
					xSql = xSql & "  ON WTM_ﾚｼﾋﾟ複数明細.企業CD =M_店舗.企業CD "
				end if
		end select
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		xSql = xSql & "  FROM WTM_ﾚｼﾋﾟ単一明細 "
	end if
	
	xSql = xSql & "  WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & "  AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
	xSql = xSql & "  AND 更新対象ﾌﾗｸﾞ= 1 "
	
	'条件
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■
				xSql = xSql & " "
				if vMenuPhase = P_CON_GYOTAIMENU then
					xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD =  0 "
					if vGyotaiMenuRegistPhase = P_CON_TENPOMENU then
					'業態ﾒﾆｭｰ 業態/店舗 のﾃﾞｰﾀ登録用 
						xSql = xSql & "  AND EXISTS "
						xSql = xSql & "   ( "
						xSql = xSql & "   SELECT * FROM M_ﾚｼﾋﾟ AS EXISTSﾚｼﾋﾟ "
						xSql = xSql & "   	WHERE WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = EXISTSﾚｼﾋﾟ.企業CD "
						xSql = xSql & "   	AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = EXISTSﾚｼﾋﾟ.業態CD "
						xSql = xSql & "   	AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = EXISTSﾚｼﾋﾟ.ﾒﾆｭｰCD "
						xSql = xSql & " 	AND EXISTSﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 1 "
						xSql = xSql & " 	AND NOT EXISTS "
						xSql = xSql & " 	( "
						xSql = xSql & "   SELECT * FROM M_ﾚｼﾋﾟ "
						xSql = xSql & "   	WHERE EXISTSﾚｼﾋﾟ.企業CD = M_ﾚｼﾋﾟ.企業CD "
						xSql = xSql & "   	AND EXISTSﾚｼﾋﾟ.業態CD = M_ﾚｼﾋﾟ.業態CD "
						xSql = xSql & "   	AND EXISTSﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾚｼﾋﾟ.ﾒﾆｭｰCD "
						xSql = xSql & " 	AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 0 "
						xSql = xSql & " 	) "
						xSql = xSql & "   ) "
						xSql = xSql & "   AND EXISTS (  "
						xSql = xSql & "     SELECT "
						xSql = xSql & "       *  "
						xSql = xSql & "     FROM "
						xSql = xSql & "       M_店舗ﾒﾆｭｰ  "
						xSql = xSql & "     WHERE "
						xSql = xSql & "       WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_店舗ﾒﾆｭｰ.企業CD  "
						xSql = xSql & "       AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD  "
						xSql = xSql & "       AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
						xSql = xSql & "   )  "
						xSql = xSql & "   AND NOT EXISTS (  "
						xSql = xSql & "     SELECT "
						xSql = xSql & "       *  "
						xSql = xSql & "     FROM "
						xSql = xSql & "       M_店舗ﾚｼﾋﾟ  "
						xSql = xSql & "     WHERE "
						xSql = xSql & "       WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_店舗ﾚｼﾋﾟ.企業CD  "
						xSql = xSql & "       AND M_店舗.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD  "
						xSql = xSql & "       AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD "
						xSql = xSql & "   )  "
					end if
				else
					xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD <> 0 "
				end if
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				if cint(apintHanseihinRecipeTani) = P_CON_HANSEIHIN_RECIPETANI_TENPO Then
					xSql = xSql & " AND M_店舗.店舗CD = ? "
					Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
				end if
				if vGyotaiMenuRegistPhase = P_CON_TENPOMENU then
				'業態ﾒﾆｭｰ 業態/店舗 のﾃﾞｰﾀ登録用 
					xSql = xSql & " AND 設定単位 = ? "
					Call xParameterList.AddNumeric(P_CON_RECIPEKBN_GYOTAITENPO, 1, 0)	'ﾚｼﾋﾟ設定区分:業態/店舗
					xSql = xSql & "   AND EXISTS "
					xSql = xSql & "   ( "
					xSql = xSql & "   SELECT * FROM M_店舗ﾒﾆｭｰ "
					xSql = xSql & "   WHERE WTM_ﾚｼﾋﾟ単一明細.企業CD=M_店舗ﾒﾆｭｰ.企業CD "
					xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD "
					xSql = xSql & "   AND WTM_ﾚｼﾋﾟ単一明細.コード=M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
					xSql = xSql & "   ) "
					xSql = xSql & "   AND NOT EXISTS "
					xSql = xSql & "   ( "
					xSql = xSql & "   SELECT * FROM M_店舗ﾚｼﾋﾟ "
					xSql = xSql & "   WHERE WTM_ﾚｼﾋﾟ単一明細.企業CD=M_店舗ﾚｼﾋﾟ.企業CD "
					xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾚｼﾋﾟ.店舗CD "
					xSql = xSql & "   AND WTM_ﾚｼﾋﾟ単一明細.コード=M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD   "
					xSql = xSql & "   ) "
				end if
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■		
				'業態の場合
				if vMenuPhase = P_CON_GYOTAIMENU then
					Dim xGyotaiList
					xGyotaiList = split(request("hidSelGyotaiList"),",")
					if cint(xGyotaiList(0)) <> 0 then
						for xIdx = 0 to ubound(xGyotaiList)
							if xIdx=0 then
								xSql = xSql & "   AND M_業態.業態CD in (?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							else
								xSql = xSql & ",?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							end if
						next
						xSql = xSql & ") "
					end if	
					
					if vGyotaiMenuRegistPhase = P_CON_TENPOMENU then
						xSql = xSql & "   AND EXISTS "
						xSql = xSql & "   ( "
						xSql = xSql & "   SELECT * FROM M_ﾚｼﾋﾟ AS EXISTSﾚｼﾋﾟ "
						xSql = xSql & "   	WHERE WTM_ﾚｼﾋﾟ複数明細.企業CD = EXISTSﾚｼﾋﾟ.企業CD "
						xSql = xSql & "   	AND M_業態.業態CD = EXISTSﾚｼﾋﾟ.業態CD "
						xSql = xSql & "   	AND WTM_ﾚｼﾋﾟ複数明細.コード = EXISTSﾚｼﾋﾟ.ﾒﾆｭｰCD "
						xSql = xSql & " 	AND EXISTSﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 1 "
						xSql = xSql & " 	AND NOT EXISTS "
						xSql = xSql & " 	( "
						xSql = xSql & "   SELECT * FROM M_ﾚｼﾋﾟ "
						xSql = xSql & "   	WHERE EXISTSﾚｼﾋﾟ.企業CD = M_ﾚｼﾋﾟ.企業CD "
						xSql = xSql & "   	AND EXISTSﾚｼﾋﾟ.業態CD = M_ﾚｼﾋﾟ.業態CD "
						xSql = xSql & "   	AND EXISTSﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾚｼﾋﾟ.ﾒﾆｭｰCD "
						xSql = xSql & " 	AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 0 "
						xSql = xSql & " 	) "
						xSql = xSql & "   ) "
						xSql = xSql & "   AND EXISTS (  "
						xSql = xSql & "     SELECT "
						xSql = xSql & "       *  "
						xSql = xSql & "     FROM "
						xSql = xSql & "       M_店舗ﾒﾆｭｰ  "
						xSql = xSql & "     WHERE "
						xSql = xSql & "       WTM_ﾚｼﾋﾟ複数明細.企業CD = M_店舗ﾒﾆｭｰ.企業CD  "
						xSql = xSql & "       AND M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD  "
						xSql = xSql & "       AND WTM_ﾚｼﾋﾟ複数明細.コード = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
						xSql = xSql & "   )  "
						xSql = xSql & "   AND NOT EXISTS (  "
						xSql = xSql & "     SELECT "
						xSql = xSql & "       *  "
						xSql = xSql & "     FROM "
						xSql = xSql & "       M_店舗ﾚｼﾋﾟ  "
						xSql = xSql & "     WHERE "
						xSql = xSql & "       WTM_ﾚｼﾋﾟ複数明細.企業CD = M_店舗ﾚｼﾋﾟ.企業CD  "
						xSql = xSql & "       AND M_店舗.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD  "
						xSql = xSql & "       AND WTM_ﾚｼﾋﾟ複数明細.コード = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD "
						xSql = xSql & "   )  "
					end if
				else
				'店舗の場合
					Dim xTenpoList
					xTenpoList = split(request("hidSelTenpoList"),",")
					if cint(xTenpoList(0)) <> 0 then
						for xIdx = 0 to ubound(xTenpoList)
							if xIdx=0 then
								xSql = xSql & "   AND 店舗CD in (?"
								Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
							else
								xSql = xSql & ",?"
								Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
							end if
						next
						xSql = xSql & ") "
					end if
				end if
		end select
	end if
	
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsWMGenka(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'EXE起動のためのフラグを立てる
	if xCnt > 0 then
		rTorokuFlg = 1
	end if
		
	afInsWMGenka = true
end function

function afCreateWkMulti
'************************************************************************
'*	ファイル名	: Sub afCreateWkMulti
'*	版数		: 001
'*	機能概要	: 明細複数画面用ワーク作成
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*	              (レシピダウンロード)
'*	                recipe_csvDownload.asp afSelectMeisai_SHORI_MODE_MEISAI_MULTI
'*  更新履歴    : Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xGyotai	'選択業態（配列）
Dim xTenpo	'選択店舗（配列）
Dim xMenuGroup
Dim xMenuBumon
Dim xMenuBunrui1
Dim xMenuBunrui2

	afCreateWkMulti = False

	on error resume next

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO WTM_ﾚｼﾋﾟ複数明細 "
	xSql = xSql & "(SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",コード"
	xSql = xSql & ",名称"
	xSql = xSql & ",利用店舗数"
	xSql = xSql & ",更新対象ﾌﾗｸﾞ)"
	xSql = xSql & " "

	
	If apintMeisaiTani = P_CON_MENUTANI_GYOTAI Then
	'業態メニュー
		xSql = xSql & " SELECT"
		xSql = xSql & " ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.企業CD"
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD"
		xSql = xSql & ",MIN(ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名称) AS ﾒﾆｭｰ名称"
		xSql = xSql & ",COUNT(ﾒﾆｭｰﾏｽﾀ.店舗CD) AS 利用店舗数"
		xSql = xSql & ",0 as 更新対象ﾌﾗｸﾞ"
		xSql = xSql & " FROM "
	
		xSql = xSql & " (SELECT M_ﾒﾆｭｰ.企業CD "
		xSql = xSql & " ,ﾒﾆｭｰCD "
		xSql = xSql & " ,ISNULL(ﾒﾆｭｰ名称,'') AS ﾒﾆｭｰ名称 "
		xSql = xSql & " ,M_店舗.店舗CD "
		xSql = xSql & " FROM ( "		
		xSql = xSql & " SELECT  "
		xSql = xSql & " M_ﾒﾆｭｰ.企業CD,業態CD,ﾒﾆｭｰCD "
		xSql = xSql & "   ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "   THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD  "
		xSql = xSql & "   ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "   THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称  "
		xSql = xSql & "   ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "   THEN 新原価 ELSE 原価 END ELSE 原価 END AS 原価  "
		xSql = xSql & "   ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "   THEN 新売価 ELSE 売価 END ELSE 売価 END AS 売価  "
		xSql = xSql & "   ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "   THEN 新原価率 ELSE 原価率 END ELSE 原価率 END AS 原価率  "
		xSql = xSql & "   ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "   THEN 新予約日 ELSE 予約日 END ELSE 予約日 END AS 予約日  "
		xSql = xSql & "   ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "   THEN 1 ELSE 0 END ELSE 0 END AS 新旧区分  "
		xSql = xSql & " FROM M_ﾒﾆｭｰ  "
		xSql = xSql & " WHERE  "
		xSql = xSql & " M_ﾒﾆｭｰ.企業CD=?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
		xSql = xSql & " AND 予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND ISNULL(終了日,'9999/99/99') >= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " ) M_ﾒﾆｭｰ "
		
		xSql = xSql & " INNER JOIN M_店舗 "
		xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD = M_店舗.企業CD "
		xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD = M_店舗.業態CD "
		xSql = xSql & " AND NOT EXISTS "
		xSql = xSql & " (SELECT * FROM M_店舗ﾒﾆｭｰ "
		xSql = xSql & " WHERE M_店舗ﾒﾆｭｰ.企業CD = M_店舗.企業CD "
		xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD "
		xSql = xSql & " ) "
		xSql = xSql & " INNER JOIN MT_店舗選択表示 "
		xSql = xSql & " ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD "
		xSql = xSql & " AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD  "
		xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
		xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ?  "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		
		xSql = xSql & " WHERE 1=1 "
		

		if aplngGyotaiCd <> "" then
			xGyotai = split(aplngGyotaiCd,",")
			if cint(xGyotai(0)) <> 0 then
				for xIdx = 0 to ubound(xGyotai)
					if xIdx=0 then
						xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD in (?"
						Call xParameterList.AddNumeric(right(trim(xGyotai(xIdx)),4), 4, 0)	'業態CD
					else
						xSql = xSql & ",?"
						Call xParameterList.AddNumeric(right(trim(xGyotai(xIdx)),4), 4, 0)	'業態CD
					end if
				next
				xSql = xSql & ") "
			end if
		end if
		
		xSql = xSql & afMeisaiSqlWhere(xParameterList,apMenuSiyoFlg,"M_ﾒﾆｭｰ")
		
		xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_GYOTAIMENU,"M_ﾒﾆｭｰ",1)
		
		xSql = xSql & " ) AS ﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & "  "
			
		xSql = xSql & " WHERE 1=1 "
		xSql = xSql & " GROUP BY 企業CD,ﾒﾆｭｰCD "
		
	else
	'店舗メニュー
		xSql = xSql & " SELECT"
		xSql = xSql & " ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.企業CD"
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD"
		xSql = xSql & ",ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名称"
		xSql = xSql & ",利用店舗数"
		xSql = xSql & ",0 as 更新対象ﾌﾗｸﾞ"
		xSql = xSql & " FROM "

		xSql = xSql & " "
		xSql = xSql & " (SELECT 企業CD "
		xSql = xSql & " ,ﾒﾆｭｰCD "
		xSql = xSql & " ,MIN(ﾒﾆｭｰ名称) AS ﾒﾆｭｰ名称 "
		xSql = xSql & " ,COUNT(店舗CD) AS 利用店舗数 "
		xSql = xSql & " FROM "
		xSql = xSql & " (SELECT M_店舗ﾒﾆｭｰ.企業CD,M_店舗ﾒﾆｭｰ.店舗CD,ﾒﾆｭｰCD,ISNULL(ﾒﾆｭｰ名称,'') AS ﾒﾆｭｰ名称 "
		xSql = xSql & " FROM ("
		xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新原価 ELSE 原価 END ELSE 原価 END AS 原価 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新売価 ELSE 売価 END ELSE 売価 END AS 売価 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新原価率 ELSE 原価率 END ELSE 原価率 END AS 原価率 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 新予約日 ELSE 予約日 END ELSE 予約日 END AS 予約日 "
		xSql = xSql & " ,CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " THEN 1 ELSE 0 END ELSE 0 END AS 新旧区分 "
		xSql = xSql & " FROM M_店舗ﾒﾆｭｰ"
		xSql = xSql & " INNER JOIN MT_店舗選択表示 "
		xSql = xSql & " ON M_店舗ﾒﾆｭｰ.企業CD = MT_店舗選択表示.表示企業CD "
		xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD = MT_店舗選択表示.表示店舗CD  "
		xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
		xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ?  "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " WHERE  "
		xSql = xSql & " M_店舗ﾒﾆｭｰ.企業CD=?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
		xSql = xSql & " AND 予約日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND ISNULL(終了日,'9999/99/99') >= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日

		if aplngTenpoCd <> "" then
			xTenpo = split(aplngTenpoCd,",")
			if cint(xTenpo(0)) <> 0 then
				for xIdx = 0 to ubound(xTenpo)
					if xIdx=0 then
						xSql = xSql & "   AND MT_店舗選択表示.表示順 in (?"
						Call xParameterList.AddNumeric(right(trim(xTenpo(xIdx)),4), 4, 0)	'店舗CD
					else
						xSql = xSql & ",?"
						Call xParameterList.AddNumeric(right(trim(xTenpo(xIdx)),4), 4, 0)	'店舗CD
					end if
				next
				xSql = xSql & ") "
			end if
		end if
		xSql = xSql & " ) AS M_店舗ﾒﾆｭｰ "
		xSql = xSql & " WHERE 1=1  "
	
		xSql = xSql & afMeisaiSqlWhere(xParameterList,apMenuSiyoFlg,"M_店舗ﾒﾆｭｰ")
		
		xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_TENPOMENU,"M_店舗ﾒﾆｭｰ",1)
	
		xSql = xSql & ") AS M_店舗ﾒﾆｭｰ "
		xSql = xSql & " GROUP BY M_店舗ﾒﾆｭｰ.企業CD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
		xSql = xSql & " ) AS ﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & "  "			
		xSql = xSql & " WHERE 1=1 "
		
	end if
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afCreateWkMulti(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
	End If
		
	afCreateWkMulti = true
end function	

function afGetWkMultiData(xHanseihinDelDataFlg)
'************************************************************************
'*	ファイル名	: Sub afGetWkMultiData
'*	版数		: 001
'*	機能概要	: 複数画面用ワークデータ取得
'*	備考		: xHanseihinDelDataFlg 1 更新対象ﾌﾗｸﾞのﾃﾞｰﾀのみ (ワークチェック用)
'*  更新履歴    : Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afGetWkMultiData = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = "SELECT SESSIONID,作成日時,企業CD,コード,名称,利用店舗数,更新対象ﾌﾗｸﾞ"
	xSql = xSql & " FROM WTM_ﾚｼﾋﾟ複数明細 "
	xSql = xSql & " WHERE SESSIONID = ?"	
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & " AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
	xSql = xSql & " AND 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD

	if xHanseihinDelDataFlg = 1 then
	'更新対象ﾌﾗｸﾞのﾃﾞｰﾀのみ (ワークチェック用)
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
	end if
	
	xSql = xSql & " ORDER BY コード,名称 "

	if xHanseihinDelDataFlg = 1 then
		apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,xListCnt, xListTbl,"afGetWkMultiData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	else
		apSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintHyojiKensu,aplngRecNum, xListCnt, xListTbl,"afGetWkMultiData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	end if
	
	Set xParameterList = Nothing
	select case apSearchResult
	case SQL_NG
		Response.Write("err")
		apintErrFlg = SQL_NG
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Write("data_none")
		Exit function
	case SQL_SUCCESS
	end select
		
	afGetWkMultiData = true
end function

function afCreateWkGyotaiTenpo
'************************************************************************
'*	ファイル名	: Sub afCreateWkGyotaiTenpo
'*	版数		: 001
'*	機能概要	: 業態/店舗画面用ワーク作成
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*	              (レシピダウンロード)
'*	                recipe_csvDownload.asp afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 23.3.17  V2A9-557【保守対応】レシピマスタでエラーが表示される(help-9210) by 末永
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xTenpo
Dim xGyotai
Dim xMenuGroup
Dim xMenuBumon
Dim xMenuBunrui1
Dim xMenuBunrui2
Dim xWhere

	afCreateWkGyotaiTenpo = False

	on error resume next


	Set xParameterList = New ParameterList
	
	'■業態登録
	xSql = ""
	xSql = xSql & "INSERT INTO WTM_ﾚｼﾋﾟ業態店舗明細 "
	xSql = xSql & "(SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",業態CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",名称"
	xSql = xSql & ",ﾒﾆｭｰ数"
	xSql = xSql & ",ﾚｼﾋﾟ済ﾒﾆｭｰ数"
	xSql = xSql & ",更新対象ﾌﾗｸﾞ"
	xSql = xSql & ",ﾒﾆｭｰ使用判断ﾌﾗｸﾞ)"
	xSql = xSql & " "
	
	xSql = xSql & " SELECT"
	xSql = xSql & " ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時
	xSql = xSql & ",M_業態.企業CD"
	xSql = xSql & ",M_業態.業態CD"
	xSql = xSql & ",0 AS 店舗CD"
	xSql = xSql & ",M_業態.業態名称"
	xSql = xSql & ",SUM(CASE WHEN ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD IS NULL THEN 0 ELSE 1 END) AS ﾒﾆｭｰ数"
	xSql = xSql & ",SUM(CASE WHEN M_ﾚｼﾋﾟ.ﾒﾆｭｰCD IS NULL THEN 0 ELSE 1 END) AS ﾚｼﾋﾟ済ﾒﾆｭｰ数"
	xSql = xSql & ",0 AS 更新対象ﾌﾗｸﾞ"
	xSql = xSql & ",0 AS ﾒﾆｭｰ使用判断ﾌﾗｸﾞ"

	xSql = xSql & " FROM "
	xSql = xSql & " (SELECT M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 FROM M_業態 "
	xSql = xSql & " INNER JOIN M_店舗 "
	xSql = xSql & " ON M_店舗.企業CD = M_業態.企業CD "
	xSql = xSql & " AND M_店舗.業態CD = M_業態.業態CD "
	xSql = xSql & " INNER JOIN MT_店舗選択表示 "
	xSql = xSql & " ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD "
	xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
	xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	
	xSql = xSql & " WHERE M_業態.企業CD=?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD

	if aplngGyotaiCd <> "" then
		xGyotai = split(aplngGyotaiCd,",")
		if cint(xGyotai(0)) <> 0 then
			for xIdx = 0 to ubound(xGyotai)
				if xIdx=0 then
					xSql = xSql & "   AND M_業態.業態CD in (?"
					Call xParameterList.AddNumeric(right(trim(xGyotai(xIdx)),4), 4, 0)	'業態CD
				else
					xSql = xSql & ",?"
					Call xParameterList.AddNumeric(right(trim(xGyotai(xIdx)),4), 4, 0)	'業態CD
				end if
			next
			xSql = xSql & ") "
		end if
	end if
	if aplngTenpoCd <> "" then
		xTenpo = split(aplngTenpoCd,",")
		if cint(xTenpo(0)) <> 0 then
			for xIdx = 0 to ubound(xTenpo)
				if xIdx=0 then
					xSql = xSql & "   AND MT_店舗選択表示.表示順 in (?"
					Call xParameterList.AddNumeric(right(trim(xTenpo(xIdx)),4), 4, 0)	'店舗CD
				else
					xSql = xSql & ",?"
					Call xParameterList.AddNumeric(right(trim(xTenpo(xIdx)),4), 4, 0)	'店舗CD
				end if
			next
			xSql = xSql & ") "
		end if
	end if	
		
	xSql = xSql & " GROUP BY M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 "
	xSql = xSql & " ) M_業態 "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT 企業CD,業態CD,ﾒﾆｭｰCD, "
	xSql = xSql & "  CASE WHEN ? >= 新予約日 THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称, "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xSql = xSql & "  CASE WHEN ? >= 新予約日 THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD, "
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xSql = xSql & "  予約日,終了日"
    xSql = xSql & " FROM M_ﾒﾆｭｰ "
	xSql = xSql & " )as ﾒﾆｭｰﾏｽﾀ "
	xSql = xSql & " ON M_業態.企業CD=ﾒﾆｭｰﾏｽﾀ.企業CD "
	xSql = xSql & " AND M_業態.業態CD=ﾒﾆｭｰﾏｽﾀ.業態CD "
	xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_GYOTAIMENU,"ﾒﾆｭｰﾏｽﾀ",1)
	xSql = xSql & " LEFT JOIN  "
	xSql = xSql & " (SELECT 企業CD,業態CD,ﾒﾆｭｰCD "
	xSql = xSql & " FROM M_ﾚｼﾋﾟ "
	xSql = xSql & " WHERE 企業CD=?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
	xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分=0 "
	xSql = xSql & " AND M_ﾚｼﾋﾟ.新旧区分=0 "
	xSql = xSql & " AND (M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分=0 OR M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分=1) "
	xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_GYOTAIMENU,"M_ﾚｼﾋﾟ",1)
	xSql = xSql & " GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD "
	xSql = xSql & " ) AS M_ﾚｼﾋﾟ "
	xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD=M_ﾚｼﾋﾟ.企業CD "
	xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.業態CD=M_ﾚｼﾋﾟ.業態CD "
	xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD=M_ﾚｼﾋﾟ.ﾒﾆｭｰCD "
	xSql = xSql & "  "

	xSql = xSql & " WHERE 予約日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xSql = xSql & " AND ISNULL(終了日,'9999/99/99') >= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	
	xSql = xSql & afMeisaiSqlWhere(xParameterList,P_CON_GYOTAIMENU,"ﾒﾆｭｰﾏｽﾀ")
	
	xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_GYOTAIMENU,"M_業態",0)
		
	xSql = xSql & " GROUP BY  "
	xSql = xSql & "  M_業態.企業CD "
	xSql = xSql & " ,M_業態.業態CD "
	xSql = xSql & " ,M_業態.業態名称"
		
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt,cfRequestToCInt("hidMeisaiTani",0) &  "afCreateWkGyotaiTenpo(meisai_ajax_search.asp):業態登録", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
	End If
	
	'■店舗登録(M_店舗ﾒﾆｭｰ使用)
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "INSERT INTO WTM_ﾚｼﾋﾟ業態店舗明細 "
	xSql = xSql & "(SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",業態CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",名称"
	xSql = xSql & ",ﾒﾆｭｰ数"
	xSql = xSql & ",ﾚｼﾋﾟ済ﾒﾆｭｰ数"
	xSql = xSql & ",更新対象ﾌﾗｸﾞ"
	xSql = xSql & ",ﾒﾆｭｰ使用判断ﾌﾗｸﾞ)"
	xSql = xSql & " "	
	xSql = xSql & " SELECT "
	xSql = xSql & " ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)	'ｾｯｼｮﾝID
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)	'作成日時
	xSql = xSql & ",M_店舗.企業CD "
	xSql = xSql & ",M_店舗.業態CD "
	xSql = xSql & ",M_店舗.店舗CD "
	xSql = xSql & ",M_店舗.店舗名称 "
	xSql = xSql & ",ISNULL(COUNT(ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD),0) AS ﾒﾆｭｰ数 "
	xSql = xSql & ",SUM(CASE WHEN 第一ﾚｼﾋﾟ_共通.企業CD IS NOT NULL "
	xSql = xSql & " THEN 1 ELSE (CASE WHEN 第二ﾚｼﾋﾟ_共通.企業CD IS NOT NULL THEN 1 ELSE 0 END) END) AS ﾚｼﾋﾟ済ﾒﾆｭｰ数 "
	xSql = xSql & ",0 AS 更新対象ﾌﾗｸﾞ"
	xSql = xSql & ",1 AS ﾒﾆｭｰ使用判断ﾌﾗｸﾞ"
	xSql = xSql & " "
	xSql = xSql & " FROM M_店舗 "
     xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT 企業CD,店舗CD,ﾒﾆｭｰCD, "
	xSql = xSql & "  CASE WHEN ? >= 新予約日 THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称, "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xSql = xSql & "  CASE WHEN ? >= 新予約日 THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD, "
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xSql = xSql & "  予約日,終了日"
    xSql = xSql & " FROM M_店舗ﾒﾆｭｰ "
	xSql = xSql & " )as ﾒﾆｭｰﾏｽﾀ "
	xSql = xSql & " ON M_店舗.企業CD = ﾒﾆｭｰﾏｽﾀ.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = ﾒﾆｭｰﾏｽﾀ.店舗CD "
	xSql = xSql & " INNER JOIN MT_店舗選択表示 "
	xSql = xSql & " ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD "
	xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
	xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	
	xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_TENPOMENU,"ﾒﾆｭｰﾏｽﾀ",1)
	xSql = xSql & " LEFT JOIN  "
		'業態/店舗ﾚｼﾋﾟ
	xSql = xSql & " (SELECT 企業CD "
	xSql = xSql & "  ,業態CD "
	xSql = xSql & "  ,ﾒﾆｭｰCD "
	xSql = xSql & "  FROM M_ﾚｼﾋﾟ   "
	xSql = xSql & "  WHERE ﾚｼﾋﾟ区分=1   "
	xSql = xSql & "  AND ﾒﾆｭｰ区分 = 0   "
	xSql = xSql & "  AND 新旧区分 = 0   "
	xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_GYOTAIMENU,"M_ﾚｼﾋﾟ",1)
	xSql = xSql & "  GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD  "
	xSql = xSql & " ) AS 第二ﾚｼﾋﾟ_共通  "
	xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第二ﾚｼﾋﾟ_共通.企業CD  "
	xSql = xSql & " AND M_店舗.業態CD = 第二ﾚｼﾋﾟ_共通.業態CD  "
	xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第二ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD  "
	xSql = xSql & " LEFT JOIN  "
		'店舗ﾚｼﾋﾟ
	xSql = xSql & " (SELECT 企業CD "
	xSql = xSql & "  ,店舗CD "
	xSql = xSql & "  ,ﾒﾆｭｰCD "
	xSql = xSql & "  FROM M_店舗ﾚｼﾋﾟ   "
	xSql = xSql & "  WHERE ﾒﾆｭｰ区分 = 0   "
	xSql = xSql & "  AND 新旧区分 = 0  "
	xSql = xSql & afMeisaiSyokuzaiSqlWhere2(xParameterList,P_CON_TENPOMENU,"M_店舗ﾚｼﾋﾟ",1)
	xSql = xSql & "  GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD  "
	xSql = xSql & " ) AS 第一ﾚｼﾋﾟ_共通  "
	xSql = xSql & " ON ﾒﾆｭｰﾏｽﾀ.企業CD = 第一ﾚｼﾋﾟ_共通.企業CD  "
	xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.店舗CD = 第一ﾚｼﾋﾟ_共通.店舗CD  "
	xSql = xSql & " AND ﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰCD = 第一ﾚｼﾋﾟ_共通.ﾒﾆｭｰCD  "
	xSql = xSql & "  "
	xSql = xSql & " WHERE M_店舗.企業CD=? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
	
	if aplngGyotaiCd <> "" then
		xGyotai = split(aplngGyotaiCd,",")
		if cint(xGyotai(0)) <> 0 then
			for xIdx = 0 to ubound(xGyotai)
				if xIdx=0 then
					xSql = xSql & "   AND M_店舗.業態CD in (?"
					Call xParameterList.AddNumeric(right(trim(xGyotai(xIdx)),4), 4, 0)	'業態CD
				else
					xSql = xSql & ",?"
					Call xParameterList.AddNumeric(right(trim(xGyotai(xIdx)),4), 4, 0)	'業態CD
				end if
			next
			xSql = xSql & ") "
		end if
	end if
	if aplngTenpoCd <> "" then
		xTenpo = split(aplngTenpoCd,",")
		if cint(xTenpo(0)) <> 0 then
			for xIdx = 0 to ubound(xTenpo)
				if xIdx=0 then
					xSql = xSql & "   AND MT_店舗選択表示.表示順 in (?"
					Call xParameterList.AddNumeric(right(trim(xTenpo(xIdx)),4), 4, 0)	'店舗CD
				else
					xSql = xSql & ",?"
					Call xParameterList.AddNumeric(right(trim(xTenpo(xIdx)),4), 4, 0)	'店舗CD
				end if
			next
			xSql = xSql & ") "
		end if
	end if
		
	xSql = xSql & " AND 予約日 <= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	xSql = xSql & " AND ISNULL(終了日,'9999/99/99') >= ?"
	Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
	
	xSql = xSql & afMeisaiSqlWhere(xParameterList,P_CON_TENPOMENU,"ﾒﾆｭｰﾏｽﾀ")
				
	xSql = xSql & " GROUP BY M_店舗.企業CD "
	xSql = xSql & " ,M_店舗.業態CD "
	xSql = xSql & " ,M_店舗.店舗CD "
	xSql = xSql & " ,M_店舗.店舗名称 "		
		
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afCreateWkGyotaiTenpo(meisai_ajax_search.asp):店舗登録(店舗ﾒﾆｭｰ)", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
	End If
	
		
	afCreateWkGyotaiTenpo = true
end function	

function afGetWkGyotaiTenpoData(xHanseihinDelDataFlg)
'************************************************************************
'*	ファイル名	: Sub afGetWkGyotaiTenpoData
'*	版数		: 001
'*	機能概要	: 業態/店舗画面用ワークデータ取得
'*	備考		: xHanseihinDelDataFlg 1 更新対象ﾌﾗｸﾞのﾃﾞｰﾀのみ (ワークチェック用)
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afGetWkGyotaiTenpoData = False

	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = "SELECT SESSIONID,作成日時,WTM_ﾚｼﾋﾟ業態店舗明細.企業CD,WTM_ﾚｼﾋﾟ業態店舗明細.業態CD,WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD,名称,ﾒﾆｭｰ数,ﾚｼﾋﾟ済ﾒﾆｭｰ数,更新対象ﾌﾗｸﾞ,ﾒﾆｭｰ使用判断ﾌﾗｸﾞ "
	xSql = xSql & " ,業態名称 "
	xSql = xSql & " FROM WTM_ﾚｼﾋﾟ業態店舗明細 "
	xSql = xSql & "   LEFT JOIN M_業態 "
	xSql = xSql & "   ON WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = M_業態.企業CD "
	xSql = xSql & "   AND WTM_ﾚｼﾋﾟ業態店舗明細.業態CD = M_業態.業態CD "
	xSql = xSql & " WHERE SESSIONID = ?"	
	Call xParameterList.AddVarchar(apstrSessionId, 20)			'ｾｯｼｮﾝID
	xSql = xSql & " AND 作成日時 = ?"	
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)			'作成日時
	xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD	

	'更新対象ﾌﾗｸﾞのﾃﾞｰﾀのみ (ワークチェック用)
	if xHanseihinDelDataFlg = 1 then
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
	end if
	
	xSql = xSql & " ORDER BY 企業CD,業態CD,店舗CD "

	if xHanseihinDelDataFlg = 1 then
		apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,xListCnt, xListTbl,"afGetWkGyotaiTenpoData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	else
		apSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintHyojiKensu,aplngRecNum, xListCnt, xListTbl,"afGetWkGyotaiTenpoData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	end if
	
	select case apSearchResult
	case SQL_NG
		Response.Write("err")
		apintErrFlg = SQL_NG
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Write("data_none")
		exit function
	case SQL_SUCCESS
	end select
		
	afGetWkGyotaiTenpoData = true
end function

function afMeisaiSqlWhere(xParameterList,xMenuFlg,xTableNm)
'************************************************************************
'*	ファイル名	: Sub afMeisaiSqlWhere
'*	版数		: 001
'*	機能概要	: 明細画面用共通条件SQL作成
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xTenpo
Dim xGyotai
Dim xMenuGroup
Dim xMenuBumon
Dim xMenuBunrui1
Dim xMenuBunrui2
Dim xWhere
Dim xMenuCodeMulti

	on error resume next
	
	xWhere = " "
		
	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	if apselMenuGroupList <> "" then
		xMenuGroup = split(apselMenuGroupList,",")
		if cint(xMenuGroup(0)) <> 0 then
			If xMenuFlg = P_CON_GYOTAIMENU Then
			'業態メニュー
				xWhere = xWhere & " AND EXISTS "
				xWhere = xWhere & "(SELECT * FROM M_ﾒﾆｭｰ部門"
				xWhere = xWhere & " WHERE " & xTableNm & ".企業CD=M_ﾒﾆｭｰ部門.企業CD"
				xWhere = xWhere & " AND " & xTableNm & ".業態CD=M_ﾒﾆｭｰ部門.業態CD"
				xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
				for xIdx = 0 to ubound(xMenuGroup)
					if xIdx=0 then
						xWhere = xWhere & "   AND M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD in (?"
						Call xParameterList.AddNumeric(trim(xMenuGroup(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
					else
						xWhere = xWhere & ",?"
						Call xParameterList.AddNumeric(trim(xMenuGroup(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
					end if
				next
				xWhere = xWhere & ")) "				
			else
			'店舗メニュー
				xWhere = xWhere & " AND EXISTS "
				xWhere = xWhere & "(SELECT * FROM M_店舗ﾒﾆｭｰ部門"
				xWhere = xWhere & " WHERE " & xTableNm & ".企業CD=M_店舗ﾒﾆｭｰ部門.企業CD"
				xWhere = xWhere & " AND " & xTableNm & ".店舗CD=M_店舗ﾒﾆｭｰ部門.店舗CD"
				xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰ部門CD=M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
				for xIdx = 0 to ubound(xMenuGroup)
					if xIdx=0 then
						xWhere = xWhere & "   AND M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD in (?"
						Call xParameterList.AddNumeric(trim(xMenuGroup(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
					else
						xWhere = xWhere & ",?"
						Call xParameterList.AddNumeric(trim(xMenuGroup(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
					end if
				next
				xWhere = xWhere & ")) "
			end if
		end if
	end if
	
	'ﾒﾆｭｰ部門
	if apselMenuBumonList <> "" then
		xMenuBumon = split(apselMenuBumonList,",")
		if cint(xMenuBumon(0)) <> 0 then
			for xIdx = 0 to ubound(xMenuBumon)
				if xIdx=0 then
					xWhere = xWhere & "   AND " & xTableNm & ".ﾒﾆｭｰ部門CD in (?"
					Call xParameterList.AddNumeric(trim(xMenuBumon(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
				else
					xWhere = xWhere & ",?"
					Call xParameterList.AddNumeric(trim(xMenuBumon(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
				end if
			next
			xWhere = xWhere & ") "
		end if
	end if
			
	'ﾒﾆｭｰ分類1
	if apselMenuBunrui1List <> "" then
		xMenuBunrui1 = split(apselMenuBunrui1List,",")
		if cint(xMenuBunrui1(0)) <> 0 then
			xWhere = xWhere & " AND EXISTS "
			xWhere = xWhere & "(SELECT * FROM M_ﾒﾆｭｰ分類選択 WITH(NOLOCK)"
			xWhere = xWhere & " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & xTableNm & ".企業CD"
			xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1"
			If xMenuFlg = P_CON_GYOTAIMENU Then
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (0,2)"
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.KeyCD = " & xTableNm & ".業態CD"
			Else
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (1,2)"
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.KeyCD = " & xTableNm & ".店舗CD"
			End If
			xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD = " & xTableNm & ".ﾒﾆｭｰCD"		
			for xIdx = 0 to ubound(xMenuBunrui1)
				if xIdx=0 then
					xWhere = xWhere & " AND ﾒﾆｭｰ分類CD in (?"
				else
					xWhere = xWhere & ",?"
				end if
				Call xParameterList.AddNumeric(trim(xMenuBunrui1(xIdx)), 4, 0)	'ﾒﾆｭｰ分類1
			next
			xWhere = xWhere & ")) "
		end if
	end if
	
	'ﾒﾆｭｰ分類2
	if apselMenuBunrui2List <> "" then
		xMenuBunrui2 = split(apselMenuBunrui2List,",")
		if cint(xMenuBunrui2(0)) <> 0 then
			xWhere = xWhere & " AND EXISTS "
			xWhere = xWhere & "(SELECT * FROM M_ﾒﾆｭｰ分類選択 WITH(NOLOCK)"
			xWhere = xWhere & " WHERE M_ﾒﾆｭｰ分類選択.企業CD = " & xTableNm & ".企業CD"
			xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2"
			If xMenuFlg = P_CON_GYOTAIMENU Then
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (0,2)"
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.KeyCD = " & xTableNm & ".業態CD"
			Else
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.Key区分 IN (1,2)"
				xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.KeyCD = " & xTableNm & ".店舗CD"
			End If
			xWhere = xWhere & " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD = " & xTableNm & ".ﾒﾆｭｰCD"		
			for xIdx = 0 to ubound(xMenuBunrui2)
				if xIdx=0 then
					xWhere = xWhere & " AND ﾒﾆｭｰ分類CD in (?"
				else
					xWhere = xWhere & ",?"
				end if
				Call xParameterList.AddNumeric(trim(xMenuBunrui2(xIdx)), 4, 0)	'ﾒﾆｭｰ分類1
			next
			xWhere = xWhere & ")) "	
		end if
	end if
	

	'ﾒﾆｭｰｺｰﾄﾞ指定
	select case apselMenuCodeSearchKbn
		case P_CON_SEARCH_KUBUN_CODE_SINGLE
		'値指定
			if apstrMenuCodeFrom <> "" then
				xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰCD = ?"
				Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)	'ﾒﾆｭｰｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_MULTI
		'複数指定
			if apstrMenuCodeMulti <> "" then
				xMenuCodeMulti = split(apstrMenuCodeMulti,",")
				for xIdx = 0 to ubound(xMenuCodeMulti)
					if xIdx=0 then
						xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰCD in (?"
					else
						xWhere = xWhere & ",?"
					end if
					Call xParameterList.AddVarchar(trim(xMenuCodeMulti(xIdx)), 20)	'ﾒﾆｭｰｺｰﾄﾞMulti
				next
				xWhere = xWhere & ") "
			end if
		case P_CON_SEARCH_KUBUN_CODE_FORWARD
		'前方一致
			if apstrMenuCodeFrom <> "" then
				xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰCD like ?"
				Call xParameterList.AddVarchar(apstrMenuCodeFrom & "%", 20)	'ﾒﾆｭｰｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_RANGE
		'範囲指定
			if apstrMenuCodeFrom <> "" and apstrMenuCodeTo <> "" then
				xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰCD between ? and ?"
				Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)	'ﾒﾆｭｰｺｰﾄﾞFrom
				Call xParameterList.AddVarchar(apstrMenuCodeTo, 20)		'ﾒﾆｭｰｺｰﾄﾞTo
			else
				if apstrMenuCodeFrom <> "" then
					xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰCD >= ? "
					Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)		'ﾒﾆｭｰｺｰﾄﾞFrom
				else
					if apstrMenuCodeTo <> "" then
						xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰCD <= ? "
						Call xParameterList.AddVarchar(apstrMenuCodeTo, 20)		'ﾒﾆｭｰｺｰﾄﾞTo
					end if
				end if
			end if
	end select
	
	'ﾒﾆｭｰ名称
	if apstrSearchMenuNm <> "" then
		xWhere = xWhere & "   AND " & xTableNm & ".ﾒﾆｭｰ名称 like ?"
		Call xParameterList.AddVarchar("%" & apstrSearchMenuNm & "%", 50)		'ﾒﾆｭｰ名称
	end if

	afMeisaiSqlWhere = xWhere

end function

function afMeisaiSyokuzaiSqlWhere(xParameterList,xMenuFlg,xTableNm)
'************************************************************************
'*	ファイル名	: Sub afMeisaiSyokuzaiSqlWhere
'*	版数		: 001
'*	機能概要	: 明細画面用食材条件共通条件SQL作成
'*	備考		: ﾒﾆｭｰﾚｼﾋﾟのみ
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xTenpo
Dim xGyotai
Dim xMenuGroup
Dim xMenuBumon
Dim xMenuBunrui1
Dim xMenuBunrui2
Dim xWhere
Dim xWhere2
Dim xSyokuzaiCodeMulti
Dim xWhereFlg

	on error resume next
	
	xWhereFlg = 0
	
	'食材ｺｰﾄﾞ指定
	select case apselSyokuzaiCodeSearchKbn
		case P_CON_SEARCH_KUBUN_CODE_SINGLE
		'値指定
			if apstrSyokuzaiCodeFrom <> "" then
				xWhereFlg = 1
			end if
		case P_CON_SEARCH_KUBUN_CODE_MULTI
		'複数指定
			if apstrSyokuzaiCodeMulti <> "" then
				xWhereFlg = 1
			end if
		case P_CON_SEARCH_KUBUN_CODE_FORWARD
		'前方一致
			if apstrSyokuzaiCodeFrom <> "" then
				xWhereFlg = 1
			end if
		case P_CON_SEARCH_KUBUN_CODE_RANGE
		'範囲指定
			if apstrSyokuzaiCodeFrom <> "" or apstrSyokuzaiCodeTo <> "" then
				xWhereFlg = 1
			end if
	end select
	
	if xWhereFlg = 1 or apstrSyokuzaiShiteiCd <> "" or apstrSearchSyokuzaiNm <> "" then
		xWhere2 = " INNER JOIN "

		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xWhere2 = xWhere2 & " (SELECT M_ﾚｼﾋﾟ.企業CD,M_ﾚｼﾋﾟ.業態CD,M_ﾚｼﾋﾟ.ﾒﾆｭｰCD FROM M_ﾚｼﾋﾟ "
		else
		'店舗メニュー
			xWhere2 = xWhere2 & " (SELECT M_店舗ﾚｼﾋﾟ.企業CD,M_店舗ﾚｼﾋﾟ.店舗CD,M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD FROM M_店舗ﾚｼﾋﾟ "
		end if			

		if apstrSearchSyokuzaiNm <> "" then
			xWhere2 = xWhere2 & " INNER JOIN  "
			If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
			'業態メニュー
				xWhere2 = xWhere2 & " VM_企業業態食材"
				xWhere2 = xWhere2 & " ON VM_企業業態食材.企業CD = M_ﾚｼﾋﾟ.企業CD "
				xWhere2 = xWhere2 & " AND VM_企業業態食材.業態CD = M_ﾚｼﾋﾟ.業態CD "
				xWhere2 = xWhere2 & " AND VM_企業業態食材.企業食材CD = M_ﾚｼﾋﾟ.食材CD "
			else
			'店舗メニュー
				xWhere2 = xWhere2 & " VM_店舗使用食材一覧"
				xWhere2 = xWhere2 & " ON VM_店舗使用食材一覧.企業CD = M_店舗ﾚｼﾋﾟ.企業CD "
				xWhere2 = xWhere2 & " AND VM_店舗使用食材一覧.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD "
				xWhere2 = xWhere2 & " AND VM_店舗使用食材一覧.企業食材CD = M_店舗ﾚｼﾋﾟ.食材CD "
			
			end if
			'食材名称
			xWhere2 = xWhere2 & " AND 企業食材名称 like ?"
			Call xParameterList.AddVarchar("%" & apstrSearchSyokuzaiNm & "%", 50)		'食材名称
			xWhere2 = xWhere2 & " "
		end if
		
		xWhere2 = xWhere2 & "  WHERE 1=1 "
		
		'食材指定有りの場合
		if apstrSyokuzaiShiteiCd <> "" then
			If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
			'業態メニュー
				xWhere2 = xWhere2 & " AND M_ﾚｼﾋﾟ.食材CD = ? "
			else
			'店舗メニュー
				xWhere2 = xWhere2 & " AND M_店舗ﾚｼﾋﾟ.食材CD = ? "
			end if
			Call xParameterList.AddVarchar(apstrSyokuzaiShiteiCd, 13)		'指定食材コード
		end if
	end if
	
	xWhere = ""
			
	'食材ｺｰﾄﾞ指定
	select case apselSyokuzaiCodeSearchKbn
		case P_CON_SEARCH_KUBUN_CODE_SINGLE
		'値指定
			if apstrSyokuzaiCodeFrom <> "" then
				If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
				'業態メニュー
					xWhere = xWhere & " AND M_ﾚｼﾋﾟ.食材CD = ?"
				else
				'店舗メニュー
					xWhere = xWhere & " AND M_店舗ﾚｼﾋﾟ.食材CD = ?"
				end if
				Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)	'食材ｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_MULTI
		'複数指定
			if apstrSyokuzaiCodeMulti <> "" then
				xSyokuzaiCodeMulti = split(apstrSyokuzaiCodeMulti,",")
				for xIdx = 0 to ubound(xSyokuzaiCodeMulti)
					if xIdx=0 then
						If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
						'業態メニュー
							xWhere = xWhere & " AND M_ﾚｼﾋﾟ.食材CD in (?"
						else
						'店舗メニュー
							xWhere = xWhere & " AND M_店舗ﾚｼﾋﾟ.食材CD in (?"
						end if
					else
						xWhere = xWhere & ",?"
					end if
					Call xParameterList.AddVarchar(trim(xSyokuzaiCodeMulti(xIdx)), 13)	'食材ｺｰﾄﾞMulti
				next
				xWhere = xWhere & ") "
			end if
		case P_CON_SEARCH_KUBUN_CODE_FORWARD
		'前方一致
			if apstrSyokuzaiCodeFrom <> "" then
				If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
				'業態メニュー
					xWhere = xWhere & " AND M_ﾚｼﾋﾟ.食材CD like ?"
				else
				'店舗メニュー
					xWhere = xWhere & " AND M_店舗ﾚｼﾋﾟ.食材CD like ?"
				end if
				Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom & "%", 13)	'食材ｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_RANGE
		'範囲指定
			if apstrSyokuzaiCodeFrom <> "" and apstrSyokuzaiCodeTo <> "" then
				If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
				'業態メニュー
					xWhere = xWhere & " AND M_ﾚｼﾋﾟ.食材CD between ? and ?"
				else
				'店舗メニュー
					xWhere = xWhere & " AND M_店舗ﾚｼﾋﾟ.食材CD between ? and ?"
				end if
				Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)	'食材ｺｰﾄﾞFrom
				Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)		'食材ｺｰﾄﾞTo
			else
				if apstrSyokuzaiCodeFrom <> "" then
					If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
					'業態メニュー
						xWhere = xWhere & " AND M_ﾚｼﾋﾟ.食材CD >= ? "
					else
					'店舗メニュー
						xWhere = xWhere & " AND M_店舗ﾚｼﾋﾟ.食材CD >= ? "
					end if
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)		'食材ｺｰﾄﾞFrom
				else
					if apstrSyokuzaiCodeTo <> "" then
						If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
						'業態メニュー
							xWhere = xWhere & " AND M_ﾚｼﾋﾟ.食材CD <= ? "
						else
						'店舗メニュー
							xWhere = xWhere & " AND M_店舗ﾚｼﾋﾟ.食材CD <= ? "
						end if
						Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)		'食材ｺｰﾄﾞTo
					end if
				end if
			end if
	end select
	
	
	if xWhere <> "" or apstrSyokuzaiShiteiCd <> "" or apstrSearchSyokuzaiNm <> "" then

		xWhere2 = xWhere2 & xWhere
		
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xWhere2 = xWhere2 & " GROUP BY M_ﾚｼﾋﾟ.企業CD,M_ﾚｼﾋﾟ.業態CD,M_ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
		else
		'店舗メニュー
			xWhere2 = xWhere2 & " GROUP BY M_店舗ﾚｼﾋﾟ.企業CD,M_店舗ﾚｼﾋﾟ.店舗CD,M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
		end if			
		
		xWhere2 = xWhere2 & ") ﾚｼﾋﾟﾏｽﾀ"
		xWhere2 = xWhere2 & " ON " & xTableNm & ".企業CD = ﾚｼﾋﾟﾏｽﾀ.企業CD "
		If apMenuSiyoFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xWhere2 = xWhere2 & " AND " & xTableNm & ".業態CD = ﾚｼﾋﾟﾏｽﾀ.業態CD "
		else
		'店舗メニュー
			xWhere2 = xWhere2 & " AND " & xTableNm & ".店舗CD = ﾚｼﾋﾟﾏｽﾀ.店舗CD "
		end if			
		xWhere2 = xWhere2 & " AND " & xTableNm & ".ﾒﾆｭｰCD = ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD "
	end if
	
	afMeisaiSyokuzaiSqlWhere = xWhere2

end function

function afMeisaiHanseihinSyokuzaiSqlWhere(xParameterList)
'************************************************************************
'*	ファイル名	: Sub afMeisaiHanseihinSyokuzaiSqlWhere
'*	版数		: 001
'*	機能概要	: 明細画面用食材条件共通条件SQL作成（半製品用）
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xWhere
Dim xDaibunrui	'選択大分類（配列）
Dim xChubunrui	'選択中分類（配列）
Dim xMenuCodeMultiTbl

	on error resume next
	
	xWhere = ""


	'食材CD指定
	select case apselMenuCodeSearchKbn
		case P_CON_SEARCH_KUBUN_CODE_SINGLE
		'値指定
			if apstrMenuCodeFrom <> "" then
				xWhere = xWhere & " AND マスタ.企業食材CD = ?"
				Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)	'ﾒﾆｭｰｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_MULTI
		'複数指定
			if apstrMenuCodeMulti <> "" then
				xMenuCodeMultiTbl = split(apstrMenuCodeMulti,",")
				for xIdx = 0 to ubound(xMenuCodeMultiTbl)
					if xIdx=0 then
						xWhere = xWhere & " AND マスタ.企業食材CD in (?"
					else
						xWhere = xWhere & ",?"
					end if
					Call xParameterList.AddVarchar(trim(xMenuCodeMultiTbl(xIdx)), 20)	'ﾒﾆｭｰｺｰﾄﾞMulti
				next
				xWhere = xWhere & ") "
			end if
		case P_CON_SEARCH_KUBUN_CODE_FORWARD
		'前方一致
			if apstrMenuCodeFrom <> "" then
				xWhere = xWhere & " AND マスタ.企業食材CD like ?"
				Call xParameterList.AddVarchar(apstrMenuCodeFrom & "%", 20)	'ﾒﾆｭｰｺｰﾄﾞFrom
			end if
		case P_CON_SEARCH_KUBUN_CODE_RANGE
		'範囲指定
			if apstrMenuCodeFrom <> "" and apstrMenuCodeTo <> "" then
				xWhere = xWhere & " AND マスタ.企業食材CD between ? and ?"
				Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)	'ﾒﾆｭｰｺｰﾄﾞFrom
				Call xParameterList.AddVarchar(apstrMenuCodeTo, 20)		'ﾒﾆｭｰｺｰﾄﾞTo
			else
				if apstrMenuCodeFrom <> "" then
					xWhere = xWhere & " AND マスタ.企業食材CD >= ? "
					Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)		'ﾒﾆｭｰｺｰﾄﾞFrom
				else
					if apstrMenuCodeTo <> "" then
						xWhere = xWhere & " AND マスタ.企業食材CD <= ? "
						Call xParameterList.AddVarchar(apstrMenuCodeTo, 20)		'ﾒﾆｭｰｺｰﾄﾞTo
					end if
				end if
			end if
	end select
	
	'半製品食材名称
	if apstrSearchMenuNm <> "" then
		xWhere = xWhere & "   AND マスタ.企業食材名称 like ?"
		Call xParameterList.AddVarchar("%" & apstrSearchMenuNm & "%", 50)		'半製品名称
	end if
	
	'大分類
	xDaibunrui = split(apselDaiBunruiList,",")
	if cint(right(xDaibunrui(0),4)) <> 0 then
		for xIdx = 0 to ubound(xDaibunrui)
			if xIdx=0 then
				xWhere = xWhere & "   AND マスタ.大分類CD in (?"
				Call xParameterList.AddNumeric(cint(right(xDaibunrui(xIdx),4)), 4, 0)	'大分類CD
			else
				xWhere = xWhere & ",?"
				Call xParameterList.AddNumeric(cint(right(xDaibunrui(xIdx),4)), 4, 0)	'大分類CD
			end if
		next
		xWhere = xWhere & ") "
	end if
	'中分類
	xChubunrui = split(apselChuBunruiList,",")
	if cint(right(xChubunrui(0),4)) <> 0 then
		for xIdx = 0 to ubound(xChubunrui)
			if xIdx=0 then
				xWhere = xWhere & "   AND ((マスタ.大分類CD = ? AND マスタ.中分類CD = ?) "
				Call xParameterList.AddNumeric(cint(left(xChubunrui(xIdx),4)), 4, 0)	'大分類CD
				Call xParameterList.AddNumeric(cint(right(xChubunrui(xIdx),4)), 4, 0)	'中分類CD
			else
				xWhere = xWhere & " OR (マスタ.大分類CD = ? AND マスタ.中分類CD = ?)"
				Call xParameterList.AddNumeric(cint(left(xChubunrui(xIdx),4)), 4, 0)	'大分類CD
				Call xParameterList.AddNumeric(cint(right(xChubunrui(xIdx),4)), 4, 0)	'中分類CD
			end if
		next
		xWhere = xWhere & ") "
	end if
	
	'配送部門
	select case apHaisoBumonKbn
		case 1	'設定有
			xWhere = xWhere & "   AND (マスタ.配送部門CD > 0 OR マスタ.配送区分 = 1)"
		case 2	'設定無
			xWhere = xWhere & "   AND (マスタ.配送部門CD = 0 AND マスタ.配送区分 = 0) "
		case else	'全て			
	end select
		
	
	afMeisaiHanseihinSyokuzaiSqlWhere = xWhere

end function
function afMeisaiSyokuzaiSqlWhere2(xParameterList,xMenuFlg,xTableNm,xMenuJoinFlg)
'************************************************************************
'*	ファイル名	: Sub afMeisaiSyokuzaiSqlWhere2
'*	版数		: 001
'*	機能概要	: 明細画面用食材条件共通条件SQL作成2
'*	備考		: ﾒﾆｭｰﾚｼﾋﾟのみ
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xTenpo
Dim xGyotai
Dim xMenuGroup
Dim xMenuBumon
Dim xMenuBunrui1
Dim xMenuBunrui2
Dim xWhere
Dim xWhere2
Dim xSyokuzaiCodeMulti

	on error resume next
	
	xWhere = ""
	
	'食材ｺｰﾄﾞ指定
	if apstrSyokuzaiCodeFrom <> "" or apstrSyokuzaiCodeMulti <> "" or apstrSyokuzaiCodeTo <> "" or apstrSyokuzaiShiteiCd <> "" or apstrSearchSyokuzaiNm <> "" then
		
		xWhere = xWhere & " AND EXISTS"
		xWhere = xWhere & " (SELECT * FROM "
		If xMenuFlg = P_CON_GYOTAIMENU Then
		'業態ﾒﾆｭｰ
			xWhere = xWhere & " M_ﾚｼﾋﾟ AS ﾚｼﾋﾟﾏｽﾀ "
			
			xWhere = xWhere & " INNER JOIN M_ﾒﾆｭｰ AS 予約日抽出TBL"
			xWhere = xWhere & " ON  ﾚｼﾋﾟﾏｽﾀ.企業CD = 予約日抽出TBL.企業CD"
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.業態CD = 予約日抽出TBL.業態CD"
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 予約日抽出TBL.ﾒﾆｭｰCD"
			
			xWhere = xWhere & " INNER JOIN  "
			xWhere = xWhere & " (SELECT 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分 "
			if apintMeisaiTani = P_CON_MENUTANI_GYOTAITENPO then
				xWhere = xWhere & "  ,ﾚｼﾋﾟ区分 AS 設定単位 "
			else
				xWhere = xWhere & "  ,MIN(ﾚｼﾋﾟ区分) AS 設定単位 "
			end if
			xWhere = xWhere & "  FROM M_ﾚｼﾋﾟ AS 設定単位判断ﾚｼﾋﾟ "
			if apintMeisaiTani = P_CON_MENUTANI_GYOTAITENPO then
				xWhere = xWhere & " WHERE ﾚｼﾋﾟ区分 IN (0, 1) "
    			xWhere = xWhere & "  GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
            else
    			xWhere = xWhere & "  GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分 "
			end if

			xWhere = xWhere & " ) AS 設定単位判断ﾚｼﾋﾟ "
			xWhere = xWhere & " ON ﾚｼﾋﾟﾏｽﾀ.企業CD = 設定単位判断ﾚｼﾋﾟ.企業CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.業態CD = 設定単位判断ﾚｼﾋﾟ.業態CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 設定単位判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分 = 設定単位判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ区分 = 設定単位判断ﾚｼﾋﾟ.設定単位 "
			
			xWhere = xWhere & " INNER JOIN  "
			xWhere = xWhere & " (SELECT 企業CD,業態CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xWhere = xWhere & " ,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xWhere = xWhere & " FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xWhere = xWhere & " GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xWhere = xWhere & " ON ﾚｼﾋﾟﾏｽﾀ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.業態CD = 新旧判断ﾚｼﾋﾟ.業態CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
		else
		'店舗ﾒﾆｭｰ
			xWhere = xWhere & "( SELECT M_ﾚｼﾋﾟ.企業CD , 店舗CD , ﾒﾆｭｰCD , 新旧区分 , 0 AS ﾒﾆｭｰ区分 , ﾚｼﾋﾟ区分 , 食材CD "
			xWhere = xWhere & "  FROM M_ﾚｼﾋﾟ "
			xWhere = xWhere & "  LEFT JOIN M_店舗 "
			xWhere = xWhere & "  ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
			xWhere = xWhere & "  AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD "
			xWhere = xWhere & "  WHERE  "
			xWhere = xWhere & "   ﾚｼﾋﾟ区分 = 1  "
			xWhere = xWhere & "  AND ﾒﾆｭｰ区分 = 0  "
			xWhere = xWhere & " UNION "
			xWhere = xWhere & "  SELECT  M_店舗ﾚｼﾋﾟ.企業CD , M_店舗ﾚｼﾋﾟ.店舗CD , ﾒﾆｭｰCD , 新旧区分 , 0 AS ﾒﾆｭｰ区分 , 2 AS ﾚｼﾋﾟ区分 , 食材CD "
			xWhere = xWhere & "  FROM M_店舗ﾚｼﾋﾟ  "
			xWhere = xWhere & "  WHERE "
			xWhere = xWhere & "   ﾒﾆｭｰ区分 = 0  "		
			xWhere = xWhere & " ) AS ﾚｼﾋﾟﾏｽﾀ "
			
			xWhere = xWhere & " INNER JOIN M_店舗ﾒﾆｭｰ AS 予約日抽出TBL"
			xWhere = xWhere & " ON  ﾚｼﾋﾟﾏｽﾀ.企業CD = 予約日抽出TBL.企業CD"
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.店舗CD = 予約日抽出TBL.店舗CD"
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 予約日抽出TBL.ﾒﾆｭｰCD"
			
			xWhere = xWhere & " INNER JOIN "
			xWhere = xWhere & "( SELECT  "
			xWhere = xWhere & "  企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,MAX(設定単位) AS 設定単位 "
			xWhere = xWhere & " FROM "
			xWhere = xWhere & " ( SELECT M_ﾚｼﾋﾟ.企業CD, M_店舗.店舗CD, ﾒﾆｭｰCD, 新旧区分, 0 AS ﾒﾆｭｰ区分, 1 AS 設定単位, 食材CD "
			xWhere = xWhere & "  FROM M_ﾚｼﾋﾟ "
			xWhere = xWhere & "  LEFT JOIN M_店舗 "
			xWhere = xWhere & "  ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
			xWhere = xWhere & "  AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD "
			xWhere = xWhere & "  WHERE  "
			xWhere = xWhere & "   ﾚｼﾋﾟ区分 = 1  "
			xWhere = xWhere & "  AND ﾒﾆｭｰ区分 = 0  "
			xWhere = xWhere & " UNION "
			xWhere = xWhere & "  SELECT M_店舗ﾚｼﾋﾟ.企業CD, M_店舗ﾚｼﾋﾟ.店舗CD, ﾒﾆｭｰCD, 新旧区分, 0 AS ﾒﾆｭｰ区分, 2 AS 設定単位, 食材CD "
			xWhere = xWhere & "  FROM M_店舗ﾚｼﾋﾟ  "
			xWhere = xWhere & "  WHERE "
			xWhere = xWhere & "   ﾒﾆｭｰ区分 = 0  "
			xWhere = xWhere & " ) W_店舗ﾚｼﾋﾟ "
			xWhere = xWhere & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分 "
			xWhere = xWhere & " ) 設定単位判断ﾚｼﾋﾟ "
			xWhere = xWhere & " ON ﾚｼﾋﾟﾏｽﾀ.企業CD = 設定単位判断ﾚｼﾋﾟ.企業CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.店舗CD = 設定単位判断ﾚｼﾋﾟ.店舗CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 設定単位判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分 = 設定単位判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ区分 = 設定単位判断ﾚｼﾋﾟ.設定単位 "
			
			xWhere = xWhere & " INNER JOIN "
			xWhere = xWhere & "( SELECT  "
			xWhere = xWhere & "  企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,MAX(新旧区分) AS MAX新旧区分,ﾚｼﾋﾟ区分 "
			xWhere = xWhere & " FROM "
			xWhere = xWhere & " ( SELECT M_ﾚｼﾋﾟ.企業CD, M_店舗.店舗CD, ﾒﾆｭｰCD, 0 AS ﾒﾆｭｰ区分, 新旧区分, 1 AS ﾚｼﾋﾟ区分, 食材CD "
			xWhere = xWhere & "  FROM M_ﾚｼﾋﾟ "
			xWhere = xWhere & "  LEFT JOIN M_店舗 "
			xWhere = xWhere & "  ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
			xWhere = xWhere & "  AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD "
			xWhere = xWhere & "  WHERE  "
			xWhere = xWhere & "   ﾚｼﾋﾟ区分 = 1  "
			xWhere = xWhere & "  AND ﾒﾆｭｰ区分 = 0  "
			xWhere = xWhere & " UNION "
			xWhere = xWhere & "  SELECT M_店舗ﾚｼﾋﾟ.企業CD, M_店舗ﾚｼﾋﾟ.店舗CD, ﾒﾆｭｰCD, 0 AS ﾒﾆｭｰ区分, 新旧区分, 2 AS ﾚｼﾋﾟ区分, 食材CD "
			xWhere = xWhere & "  FROM M_店舗ﾚｼﾋﾟ  "
			xWhere = xWhere & "  WHERE "
			xWhere = xWhere & "   ﾒﾆｭｰ区分 = 0  "
			xWhere = xWhere & " ) W_店舗ﾚｼﾋﾟ "
			xWhere = xWhere & " GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xWhere = xWhere & " ) 新旧判断ﾚｼﾋﾟ "
			xWhere = xWhere & " ON ﾚｼﾋﾟﾏｽﾀ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
		end if
		
		if apstrSearchSyokuzaiNm <> "" then
		'食材名称
			xWhere = xWhere & " INNER JOIN "
			If xMenuFlg = P_CON_GYOTAIMENU Then
			'業態メニュー
				xWhere = xWhere & " (SELECT 企業CD,業態CD,企業食材CD,大分類CD,中分類CD,調理単位CD,調理倍率,企業食材名称,業者食材CD "
				xWhere = xWhere & "  ,規格 "
				xWhere = xWhere & "  ,仕入先CD "
				xWhere = xWhere & "  FROM "
				
				xWhere = xWhere & " (SELECT  "
				xWhere = xWhere & " M_企業食材.企業CD "
				if apintRecipePhase = P_CON_SHORI_MODE_MENU then
					xWhere = xWhere & " ,M_業態.業態CD "
				end if
				xWhere = xWhere & " ,M_企業食材.企業食材CD "
				xWhere = xWhere & " ,M_企業食材.企業食材名称 "
				xWhere = xWhere & " ,M_企業食材.大分類CD "
				xWhere = xWhere & " ,M_企業食材.中分類CD "
				xWhere = xWhere & " ,M_企業食材.調理単位CD "
				xWhere = xWhere & " ,M_企業食材.調理倍率 "
				xWhere = xWhere & " ,M_業者企業食材.業者食材CD "
				xWhere = xWhere & " ,M_業者企業食材.業者CD AS 仕入先CD "
				xWhere = xWhere & " ,M_業者企業食材.規格 "
				xWhere = xWhere & " ,新単価開始日 "
				xWhere = xWhere & " ,新半製品開始日 "
				xWhere = xWhere & " ,半製品区分 "
				xWhere = xWhere & " FROM M_企業食材 "
				if apintRecipePhase = P_CON_SHORI_MODE_MENU then
					xWhere = xWhere & " LEFT JOIN M_業態 "
					xWhere = xWhere & " ON M_業態.企業CD = M_企業食材.企業CD "
				end if
				xWhere = xWhere & " LEFT JOIN M_業者企業食材 "
				xWhere = xWhere & " ON M_業者企業食材.企業CD = M_企業食材.企業CD "
				xWhere = xWhere & " AND M_業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
				Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				
				if apintRecipePhase = P_CON_SHORI_MODE_MENU then
					xWhere = xWhere & " LEFT JOIN "
					xWhere = xWhere & "    (SELECT * FROM M_使用食材選択 WHERE 区分=0) WK_業態食材 "
					xWhere = xWhere & " ON M_企業食材.企業CD = WK_業態食材.企業CD "
					xWhere = xWhere & " AND M_業態.業態CD = WK_業態食材.KeyCD "
					xWhere = xWhere & " AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD "
					
					xWhere = xWhere & " WHERE WK_業態食材.企業CD IS NULL "
				end if
				
				xWhere = xWhere & " ) W_業態食材 "
				xWhere = xWhere & " ) WK_企業食材 "
				xWhere = xWhere & " ON WK_企業食材.企業CD = ﾚｼﾋﾟﾏｽﾀ.企業CD "
				xWhere = xWhere & " AND WK_企業食材.業態CD = ﾚｼﾋﾟﾏｽﾀ.業態CD "
				xWhere = xWhere & " AND WK_企業食材.企業食材CD = ﾚｼﾋﾟﾏｽﾀ.食材CD "
			else
			'店舗メニュー
				xWhere = xWhere & " VM_店舗使用食材一覧"
				xWhere = xWhere & " ON VM_店舗使用食材一覧.企業CD = ﾚｼﾋﾟﾏｽﾀ.企業CD "
				xWhere = xWhere & " AND VM_店舗使用食材一覧.店舗CD = ﾚｼﾋﾟﾏｽﾀ.店舗CD "
				xWhere = xWhere & " AND VM_店舗使用食材一覧.企業食材CD = ﾚｼﾋﾟﾏｽﾀ.食材CD "
			
			end if
			'食材名称
			xWhere = xWhere & " AND 企業食材名称 like ?"
			Call xParameterList.AddVarchar("%" & apstrSearchSyokuzaiNm & "%", 50)		'食材名称
			xWhere = xWhere & " "
		end if
		
		xWhere = xWhere & " WHERE " & xTableNm & ".企業CD = ﾚｼﾋﾟﾏｽﾀ.企業CD "
		If xMenuFlg = P_CON_GYOTAIMENU Then
		'業態メニュー
			xWhere = xWhere & " AND " & xTableNm & ".業態CD = ﾚｼﾋﾟﾏｽﾀ.業態CD "
		else
		'店舗メニュー
			xWhere = xWhere & " AND " & xTableNm & ".店舗CD = ﾚｼﾋﾟﾏｽﾀ.店舗CD "	
		end if
		
		xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分 = 0 "	
		xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.新旧区分 = CASE WHEN 予約日抽出TBL.新予約日 > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		
		if xMenuJoinFlg = 1 then
			xWhere = xWhere & " AND " & xTableNm & ".ﾒﾆｭｰCD = ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD "
		end if
		
		
		select case apselSyokuzaiCodeSearchKbn
			case P_CON_SEARCH_KUBUN_CODE_SINGLE
			'値指定
				if apstrSyokuzaiCodeFrom <> "" then
					xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD = ?"
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)	'食材ｺｰﾄﾞFrom
				end if
			case P_CON_SEARCH_KUBUN_CODE_MULTI
			'複数指定
				if apstrSyokuzaiCodeMulti <> "" then
					xSyokuzaiCodeMulti = split(apstrSyokuzaiCodeMulti,",")
					for xIdx = 0 to ubound(xSyokuzaiCodeMulti)
						if xIdx=0 then
							xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD in (?"
						else
							xWhere = xWhere & ",?"
						end if
						Call xParameterList.AddVarchar(trim(xSyokuzaiCodeMulti(xIdx)), 13)	'食材ｺｰﾄﾞMulti
					next
					xWhere = xWhere & ") "
				end if
			case P_CON_SEARCH_KUBUN_CODE_FORWARD
			'前方一致
				if apstrSyokuzaiCodeFrom <> "" then
					xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD like ?"
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom & "%", 13)	'食材ｺｰﾄﾞFrom
				end if
			case P_CON_SEARCH_KUBUN_CODE_RANGE
			'範囲指定
				if apstrSyokuzaiCodeFrom <> "" and apstrSyokuzaiCodeTo <> "" then
					xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD between ? and ?"
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)	'食材ｺｰﾄﾞFrom
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)		'食材ｺｰﾄﾞTo
				else
					if apstrSyokuzaiCodeFrom <> "" then
						xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD >= ? "
						Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)		'食材ｺｰﾄﾞFrom
					else
						if apstrSyokuzaiCodeTo <> "" then
							xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD <= ? "
							Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)		'食材ｺｰﾄﾞTo
						end if
					end if
				end if
		end select
		
		'食材指定有りの場合
		if apstrSyokuzaiShiteiCd <> "" then
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD = ? "
			Call xParameterList.AddVarchar(apstrSyokuzaiShiteiCd, 13)		'食材指定ｺｰﾄﾞ
		end if			
		
		xWhere = xWhere & ") "
	end if

	afMeisaiSyokuzaiSqlWhere2 = xWhere

end function

function afMeisaiHanseihinSyokuzaiSqlWhere2(xParameterList)
'************************************************************************
'*	ファイル名	: Sub afMeisaiHanseihinSyokuzaiSqlWhere2
'*	版数		: 001
'*	機能概要	: 明細画面用食材条件共通条件SQL作成2
'*	備考		: 半製品のみ
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xTenpo
Dim xGyotai
Dim xMenuGroup
Dim xMenuBumon
Dim xMenuBunrui1
Dim xMenuBunrui2
Dim xWhere
Dim xWhere2
Dim xSyokuzaiCodeMulti

	on error resume next
	
	xWhere = ""

	'食材ｺｰﾄﾞ指定
	if apstrSyokuzaiCodeFrom <> "" or apstrSyokuzaiCodeMulti <> "" or apstrSyokuzaiCodeTo <> "" or apstrSyokuzaiShiteiCd <> "" or apstrSearchSyokuzaiNm <> "" then
		
		xWhere = xWhere & " AND EXISTS"
		xWhere = xWhere & " (SELECT * FROM "
		If apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then
			xWhere = xWhere & " M_ﾚｼﾋﾟ AS ﾚｼﾋﾟﾏｽﾀ "			

			xWhere = xWhere & " 	INNER JOIN (SELECT 企業CD,企業食材CD,半製品区分,新半製品開始日 FROM M_企業食材) AS 予約日抽出TBL"
			xWhere = xWhere & " 	ON  ﾚｼﾋﾟﾏｽﾀ.企業CD = 予約日抽出TBL.企業CD"
			xWhere = xWhere & " 	AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 予約日抽出TBL.企業食材CD"
			xWhere = xWhere & "     AND 予約日抽出TBL.半製品区分 = 1"
			
			xWhere = xWhere & " 	LEFT JOIN  "
			xWhere = xWhere & " 	(SELECT 企業CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xWhere = xWhere & " 	,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xWhere = xWhere & " 	FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xWhere = xWhere & " 	GROUP BY 企業CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xWhere = xWhere & "     ON ﾚｼﾋﾟﾏｽﾀ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xWhere = xWhere & "     AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xWhere = xWhere & "     AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xWhere = xWhere & "     AND ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
		else
			xWhere = xWhere & " M_店舗ﾚｼﾋﾟ AS ﾚｼﾋﾟﾏｽﾀ "
			
			xWhere = xWhere & " 	INNER JOIN (SELECT 企業CD,企業食材CD,半製品区分,新半製品開始日 FROM M_企業食材) AS 予約日抽出TBL"
			xWhere = xWhere & " 	ON  ﾚｼﾋﾟﾏｽﾀ.企業CD = 予約日抽出TBL.企業CD"
			xWhere = xWhere & " 	AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 予約日抽出TBL.企業食材CD"
			xWhere = xWhere & "     AND 予約日抽出TBL.半製品区分 = 1"
			
			xWhere = xWhere & " 	LEFT JOIN  "
			xWhere = xWhere & " 	(SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xWhere = xWhere & " 	,ﾒﾆｭｰ区分 "
			xWhere = xWhere & " 	FROM M_店舗ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xWhere = xWhere & " 	GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xWhere = xWhere & "     ON ﾚｼﾋﾟﾏｽﾀ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xWhere = xWhere & "     AND ﾚｼﾋﾟﾏｽﾀ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xWhere = xWhere & "     AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xWhere = xWhere & "     AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		end if
		
		if apstrSearchSyokuzaiNm <> "" then
		'食材名称
			xWhere = xWhere & " INNER JOIN "
			xWhere = xWhere & " VM_店舗使用食材一覧"
			xWhere = xWhere & " ON VM_店舗使用食材一覧.企業CD = ﾚｼﾋﾟﾏｽﾀ.企業CD "
			xWhere = xWhere & " AND VM_店舗使用食材一覧.企業食材CD = ﾚｼﾋﾟﾏｽﾀ.食材CD "
			'食材名称
			xWhere = xWhere & " AND 企業食材名称 like ?"
			Call xParameterList.AddVarchar("%" & apstrSearchSyokuzaiNm & "%", 50)		'食材名称
			xWhere = xWhere & " "
		end if
		
		xWhere = xWhere & " WHERE マスタ.企業CD = ﾚｼﾋﾟﾏｽﾀ.企業CD "
		If apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.業態CD = 0 "
		else
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.店舗CD = MT_店舗選択表示.表示店舗CD "
		end if
		xWhere = xWhere & " AND マスタ.企業食材CD = ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰCD "
		xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.ﾒﾆｭｰ区分=1 "
		xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.新旧区分 = CASE WHEN ISNULL(予約日抽出TBL.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
				
		select case apselSyokuzaiCodeSearchKbn
			case P_CON_SEARCH_KUBUN_CODE_SINGLE
			'値指定
				if apstrSyokuzaiCodeFrom <> "" then
					xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD = ?"
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)	'食材ｺｰﾄﾞFrom
				end if
			case P_CON_SEARCH_KUBUN_CODE_MULTI
			'複数指定
				if apstrSyokuzaiCodeMulti <> "" then
					xSyokuzaiCodeMulti = split(apstrSyokuzaiCodeMulti,",")
					for xIdx = 0 to ubound(xSyokuzaiCodeMulti)
						if xIdx=0 then
							xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD in (?"
						else
							xWhere = xWhere & ",?"
						end if
						Call xParameterList.AddVarchar(trim(xSyokuzaiCodeMulti(xIdx)), 13)	'食材ｺｰﾄﾞMulti
					next
					xWhere = xWhere & ") "
				end if
			case P_CON_SEARCH_KUBUN_CODE_FORWARD
			'前方一致
				if apstrSyokuzaiCodeFrom <> "" then
					xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD like ?"
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom & "%", 13)	'食材ｺｰﾄﾞFrom
				end if
			case P_CON_SEARCH_KUBUN_CODE_RANGE
			'範囲指定
				if apstrSyokuzaiCodeFrom <> "" and apstrSyokuzaiCodeTo <> "" then
					xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD between ? and ?"
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)	'食材ｺｰﾄﾞFrom
					Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)		'食材ｺｰﾄﾞTo
				else
					if apstrSyokuzaiCodeFrom <> "" then
						xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD >= ? "
						Call xParameterList.AddVarchar(apstrSyokuzaiCodeFrom, 13)		'食材ｺｰﾄﾞFrom
					else
						if apstrSyokuzaiCodeTo <> "" then
							xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD <= ? "
							Call xParameterList.AddVarchar(apstrSyokuzaiCodeTo, 13)		'食材ｺｰﾄﾞTo
						end if
					end if
				end if
		end select
		
		'食材指定有りの場合
		if apstrSyokuzaiShiteiCd <> "" then
			xWhere = xWhere & " AND ﾚｼﾋﾟﾏｽﾀ.食材CD = ? "
			Call xParameterList.AddVarchar(apstrSyokuzaiShiteiCd, 13)		'食材指定ｺｰﾄﾞ
		end if			
		
		xWhere = xWhere & ") "
	end if

	afMeisaiHanseihinSyokuzaiSqlWhere2 = xWhere

end function

function afUpdRecipe
'************************************************************************
'*	ファイル名	: Sub afUpdRecipe
'*	版数		: 001
'*	機能概要	: レシピマスタ更新 （食材変更時）
'*	備考		:
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xGyotaiList
Dim xTenpoList

	afUpdRecipe = False

	on error resume next
	
	
	
	'SQL文	
	if apMenuSiyoFlg = P_CON_GYOTAIMENU or apintMeisaiPhase = P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
	'■■■M_ﾚｼﾋﾟ(始)■■■

	'◆変更後食材がすでに存在している場合 ACT1
		Set xParameterList = New ParameterList
	
		xSql = "UPDATE M_ﾚｼﾋﾟ "
		xSql = xSql & " SET レシピ登録数使用数量 = M_ﾚｼﾋﾟ.レシピ登録数使用数量 + 変更前食材使用数量TBL.レシピ登録数使用数量 "
		xSql = xSql & ",使用数量 = M_ﾚｼﾋﾟ.使用数量 + 変更前食材使用数量TBL.使用数量 "
		xSql = xSql & ",ﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
		xSql = xSql & ",更新日付 = ?"
		Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
		xSql = xSql & " FROM M_ﾚｼﾋﾟ"
		xSql = xSql & " INNER JOIN"
		
		'JOIN テーブル
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " WTM_ﾚｼﾋﾟ業態店舗明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ業態店舗明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = WTM_ﾚｼﾋﾟ業態店舗明細.業態CD"
				xSql = xSql & " "
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ単一明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = WTM_ﾚｼﾋﾟ単一明細.業態CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ単一明細.コード"
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ複数明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ複数明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ複数明細.コード"
				xSql = xSql & " "
		end select
		

		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ"
			xSql = xSql & " ON  M_ﾚｼﾋﾟ.企業CD = M_ﾒﾆｭｰ.企業CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_ﾒﾆｭｰ.業態CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,業態CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xSql = xSql & " 	FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.業態CD = 新旧判断ﾚｼﾋﾟ.業態CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
			
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON  M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD"
			xSql = xSql & " AND M_企業食材.半製品区分 = 1"
			xSql = xSql & " AND M_企業食材.企業食材CD <> ?"
			Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xSql = xSql & " 	FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
		end if
		
		
		xSql = xSql & " INNER JOIN "
		xSql = xSql & " ( "
		xSql = xSql & " SELECT 企業CD,業態CD,新旧区分,ﾒﾆｭｰCD,食材CD,使用数量,レシピ登録数使用数量 "
		xSql = xSql & " FROM M_ﾚｼﾋﾟ "
		xSql = xSql & " WHERE 食材CD = ? "
		Call xParameterList.AddVarchar(apstrChangeBeforeSyokuzaiCd, 13)	'変更前食材CD
		xSql = xSql & " ) 変更前食材使用数量TBL "
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " ON  変更前食材使用数量TBL.企業CD = M_ﾒﾆｭｰ.企業CD "
			xSql = xSql & " AND 変更前食材使用数量TBL.業態CD = M_ﾒﾆｭｰ.業態CD "
			xSql = xSql & " AND 変更前食材使用数量TBL.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD "
			xSql = xSql & " AND 変更前食材使用数量TBL.新旧区分 = M_ﾚｼﾋﾟ.新旧区分 "
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " ON  変更前食材使用数量TBL.企業CD = M_企業食材.企業CD "
			xSql = xSql & " AND 変更前食材使用数量TBL.業態CD = 0 "
			xSql = xSql & " AND 変更前食材使用数量TBL.ﾒﾆｭｰCD = M_企業食材.企業食材CD "
			xSql = xSql & " AND 変更前食材使用数量TBL.新旧区分 = M_ﾚｼﾋﾟ.新旧区分 "
		end if
		
		xSql = xSql & " WHERE SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
		xSql = xSql & " AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'作成日時
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
		xSql = xSql & " AND M_ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
	
		'各条件
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then
				'■■■半製品ﾚｼﾋﾟ■■■
					xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.業態CD = 0"
				end if
				
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = 0"

			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
					xGyotaiList = split(request("hidSelGyotaiList"),",")
					if cint(xGyotaiList(0)) <> 0 then
						for xIdx = 0 to ubound(xGyotaiList)
							if xIdx=0 then
								xSql = xSql & "   AND M_ﾚｼﾋﾟ.業態CD in (?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							else
								xSql = xSql & ",?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							end if
						next
						xSql = xSql & ") "
					end if
		end select



		xSql = xSql & " AND EXISTS "
		xSql = xSql & " (SELECT * FROM M_ﾚｼﾋﾟ "
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE M_ﾚｼﾋﾟ.企業CD = M_ﾒﾆｭｰ.企業CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.業態CD = M_ﾒﾆｭｰ.業態CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD "
			xSql = xSql & "  AND M_ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.業態CD = 0 "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "  AND M_ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?)"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
		
		
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdRecipe(meisai_ajax_search.asp):ACT1", apstrLogName, apblnConst_DebugMode)) Then
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
	
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	'◆変更後食材が存在していない場合 ACT2
	
		Set xParameterList = New ParameterList
	
		xSql = "UPDATE M_ﾚｼﾋﾟ "
		xSql = xSql & " SET 食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		xSql = xSql & ",ﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
		xSql = xSql & ",更新日付 = ?"
		Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
		xSql = xSql & " FROM M_ﾚｼﾋﾟ"
		xSql = xSql & " INNER JOIN"
		
		'JOIN テーブル
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " WTM_ﾚｼﾋﾟ業態店舗明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ業態店舗明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = WTM_ﾚｼﾋﾟ業態店舗明細.業態CD"
				xSql = xSql & " "
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ単一明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = WTM_ﾚｼﾋﾟ単一明細.業態CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ単一明細.コード"
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ複数明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ複数明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ複数明細.コード"
				xSql = xSql & " "
		end select
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ"
			xSql = xSql & " ON  M_ﾚｼﾋﾟ.企業CD = M_ﾒﾆｭｰ.企業CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_ﾒﾆｭｰ.業態CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,業態CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xSql = xSql & " 	FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.業態CD = 新旧判断ﾚｼﾋﾟ.業態CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
			
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON  M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD"
			xSql = xSql & " AND M_企業食材.半製品区分 = 1"
			xSql = xSql & " AND M_企業食材.企業食材CD <> ?"
			Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xSql = xSql & " 	FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
		end if
		
		xSql = xSql & " WHERE SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
		xSql = xSql & " AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'作成日時
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
		xSql = xSql & " AND M_ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeBeforeSyokuzaiCd, 13)	'変更前食材CD
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
	
		'各条件
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then
				'■■■半製品ﾚｼﾋﾟ■■■
					xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.業態CD = 0"
				end if
				
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
					xGyotaiList = split(request("hidSelGyotaiList"),",")
					if cint(xGyotaiList(0)) <> 0 then
						for xIdx = 0 to ubound(xGyotaiList)
							if xIdx=0 then
								xSql = xSql & "   AND M_ﾚｼﾋﾟ.業態CD in (?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							else
								xSql = xSql & ",?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							end if
						next
						xSql = xSql & ") "
					end if
		end select
		
		xSql = xSql & " AND NOT EXISTS "
		xSql = xSql & " (SELECT * FROM M_ﾚｼﾋﾟ "
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE M_ﾚｼﾋﾟ.企業CD = M_ﾒﾆｭｰ.企業CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.業態CD = M_ﾒﾆｭｰ.業態CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD "
			xSql = xSql & "  AND M_ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.業態CD = 0 "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "  AND M_ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?)"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
		
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdRecipe(meisai_ajax_search.asp):ACT2", apstrLogName, apblnConst_DebugMode)) Then
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If

		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)

		
		'変更後食材がすでに存在している場合 変更前食材のﾃﾞｰﾀを削除 ACT3
		Set xParameterList = New ParameterList
	
		xSql = "DELETE FROM M_ﾚｼﾋﾟ "
		xSql = xSql & " FROM M_ﾚｼﾋﾟ "
		xSql = xSql & " INNER JOIN"
		'JOIN テーブル
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " WTM_ﾚｼﾋﾟ業態店舗明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ業態店舗明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = WTM_ﾚｼﾋﾟ業態店舗明細.業態CD"
				xSql = xSql & " "
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ単一明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = WTM_ﾚｼﾋﾟ単一明細.業態CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ単一明細.コード"
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ複数明細"
				xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ複数明細.企業CD"
				xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ複数明細.コード"
				xSql = xSql & " "
		end select
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ"
			xSql = xSql & " ON  M_ﾚｼﾋﾟ.企業CD = M_ﾒﾆｭｰ.企業CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_ﾒﾆｭｰ.業態CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,業態CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xSql = xSql & " 	FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.業態CD = 新旧判断ﾚｼﾋﾟ.業態CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON  M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD"
			xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD"
			xSql = xSql & " AND M_企業食材.半製品区分 = 1"
			xSql = xSql & " AND M_企業食材.企業食材CD <> ?"
			Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分 "
			xSql = xSql & " 	FROM M_ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分,ﾚｼﾋﾟ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			xSql = xSql & "     AND M_ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 = 新旧判断ﾚｼﾋﾟ.ﾚｼﾋﾟ区分 "
		end if
		
		xSql = xSql & " WHERE SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
		xSql = xSql & " AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'作成日時
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
		xSql = xSql & " AND M_ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeBeforeSyokuzaiCd, 13)	'変更前食材CD
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
	
		'各条件
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD = 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then
				'■■■半製品ﾚｼﾋﾟ■■■
					xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.業態CD = 0"
				end if
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD = 0"

			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
					xGyotaiList = split(request("hidSelGyotaiList"),",")
					if cint(xGyotaiList(0)) <> 0 then
						for xIdx = 0 to ubound(xGyotaiList)
							if xIdx=0 then
								xSql = xSql & "   AND M_ﾚｼﾋﾟ.業態CD in (?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							else
								xSql = xSql & ",?"
								Call xParameterList.AddNumeric(right(trim(xGyotaiList(xIdx)),4), 4, 0)	'業態CD
							end if
						next
						xSql = xSql & ") "
					end if
		end select
		
		

		xSql = xSql & " AND EXISTS "
		xSql = xSql & " (SELECT * FROM M_ﾚｼﾋﾟ "
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE M_ﾚｼﾋﾟ.企業CD = M_ﾒﾆｭｰ.企業CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.業態CD = M_ﾒﾆｭｰ.業態CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD "
			xSql = xSql & "  AND M_ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE M_ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.業態CD = 0 "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD "
			xSql = xSql & "  AND M_ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "  AND M_ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		xSql = xSql & "  AND M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?)"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
		
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdRecipe(meisai_ajax_search.asp):ACT3", apstrLogName, apblnConst_DebugMode)) Then
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
		
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
		
		
	'■■■M_ﾚｼﾋﾟ(終)■■■
	end if
		
	
	
	if (apMenuSiyoFlg = P_CON_TENPOMENU or apintMeisaiPhase = P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO) or (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPETANI_TENPO)  then
	'■■■M_店舗ﾚｼﾋﾟ(始)■■■

	'◆変更後食材がすでに存在している場合 ACT4
		Set xParameterList = New ParameterList
	
		xSql = "UPDATE M_店舗ﾚｼﾋﾟ "
		xSql = xSql & " SET レシピ登録数使用数量 = M_店舗ﾚｼﾋﾟ.レシピ登録数使用数量 + 変更前食材使用数量TBL.レシピ登録数使用数量 "
		xSql = xSql & ",使用数量 = M_店舗ﾚｼﾋﾟ.使用数量 + 変更前食材使用数量TBL.使用数量 "
		xSql = xSql & ",ﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
		xSql = xSql & ",更新日付 = ?"
		Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
		xSql = xSql & " FROM M_店舗ﾚｼﾋﾟ"
		xSql = xSql & " INNER JOIN"
		
		'JOIN テーブル
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " WTM_ﾚｼﾋﾟ業態店舗明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ業態店舗明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD"
				xSql = xSql & " "
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ単一明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = WTM_ﾚｼﾋﾟ単一明細.店舗CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ単一明細.コード"
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ複数明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ複数明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ複数明細.コード"
				xSql = xSql & " "
		end select
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_店舗ﾒﾆｭｰ"
			xSql = xSql & " ON  M_店舗ﾚｼﾋﾟ.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分 "
			xSql = xSql & " 	FROM M_店舗ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_店舗ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON  M_店舗ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD"
			xSql = xSql & " AND M_企業食材.半製品区分 = 1"
			xSql = xSql & " AND M_企業食材.企業食材CD <> ?"
			Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分 "
			xSql = xSql & " 	FROM M_店舗ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_店舗ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		end if

		xSql = xSql & " INNER JOIN MT_店舗選択表示 "
		xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = MT_店舗選択表示.表示企業CD "
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = MT_店舗選択表示.表示店舗CD "
		xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
		xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			
		xSql = xSql & " INNER JOIN "
		xSql = xSql & " ( "
		xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,新旧区分,食材CD,使用数量,レシピ登録数使用数量,ﾒﾆｭｰ区分 "
		xSql = xSql & " FROM M_店舗ﾚｼﾋﾟ "
		xSql = xSql & " WHERE 食材CD = ? "
		Call xParameterList.AddVarchar(apstrChangeBeforeSyokuzaiCd, 13)	'変更前食材CD
		xSql = xSql & " ) 変更前食材使用数量TBL "
		
		xSql = xSql & " ON  変更前食材使用数量TBL.企業CD = M_店舗ﾚｼﾋﾟ.企業CD "
		xSql = xSql & " AND 変更前食材使用数量TBL.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD "
		xSql = xSql & " AND 変更前食材使用数量TBL.ﾒﾆｭｰCD = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD "
		xSql = xSql & " AND 変更前食材使用数量TBL.新旧区分 = M_店舗ﾚｼﾋﾟ.新旧区分 "
		xSql = xSql & " AND 変更前食材使用数量TBL.ﾒﾆｭｰ区分 = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
			
		
		xSql = xSql & " WHERE SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
		xSql = xSql & " AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'作成日時
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_店舗ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_店舗ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
	
		'各条件
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD <> 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD <> 0"

			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
					xTenpoList = split(request("hidSelTenpoList"),",")
					if cint(xTenpoList(0)) <> 0 then
						for xIdx = 0 to ubound(xTenpoList)
							if xIdx=0 then
								xSql = xSql & "   AND MT_店舗選択表示.表示順 in (?"
								Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'業態CD
							else
								xSql = xSql & ",?"
								Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'業態CD
							end if
						next
						xSql = xSql & ") "
					end if
		end select

		xSql = xSql & " AND EXISTS "
		xSql = xSql & " (SELECT * FROM M_店舗ﾚｼﾋﾟ AS EXISTS店舗ﾚｼﾋﾟ "
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE EXISTS店舗ﾚｼﾋﾟ.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_店舗ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE EXISTS店舗ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		end if
		xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.食材CD = 変更前食材使用数量TBL.食材CD"
		xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 変更前食材使用数量TBL.ﾒﾆｭｰ区分)"
		
		
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdRecipe(meisai_ajax_search.asp):ACT4", apstrLogName, apblnConst_DebugMode)) Then
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
		
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	
	
	'◆変更後食材が存在していない ACT5
		Set xParameterList = New ParameterList
		
		xSql = "UPDATE M_店舗ﾚｼﾋﾟ "
		xSql = xSql & " SET 食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		xSql = xSql & ",ﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(Session("LogonID"), 8)	'ﾕｰｻﾞID
		xSql = xSql & ",更新日付 = ?"
		Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)	'更新日付
		xSql = xSql & " FROM M_店舗ﾚｼﾋﾟ"
		xSql = xSql & " INNER JOIN"
		
		'JOIN テーブル
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " WTM_ﾚｼﾋﾟ業態店舗明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ業態店舗明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD"
				xSql = xSql & " "
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ単一明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = WTM_ﾚｼﾋﾟ単一明細.店舗CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ単一明細.コード"
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ複数明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ複数明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ複数明細.コード"
		end select
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_店舗ﾒﾆｭｰ"
			xSql = xSql & " ON  M_店舗ﾚｼﾋﾟ.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分 "
			xSql = xSql & " 	FROM M_店舗ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_店舗ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON  M_店舗ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD"
			xSql = xSql & " AND M_企業食材.半製品区分 = 1"
			xSql = xSql & " AND M_企業食材.企業食材CD <> ?"
			Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分 "
			xSql = xSql & " 	FROM M_店舗ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_店舗ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		end if		

		xSql = xSql & " INNER JOIN MT_店舗選択表示 "
		xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = MT_店舗選択表示.表示企業CD "
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = MT_店舗選択表示.表示店舗CD "
		xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
		xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		
		xSql = xSql & " WHERE SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
		xSql = xSql & " AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'作成日時
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
		xSql = xSql & " AND 食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeBeforeSyokuzaiCd, 13)	'変更前食材CD

		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_店舗ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_店舗ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) ELSE 0 END) END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日		
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
		
		'各条件
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD <> 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD <> 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
				xTenpoList = split(request("hidSelTenpoList"),",")
				if cint(xTenpoList(0)) <> 0 then
					for xIdx = 0 to ubound(xTenpoList)
						if xIdx=0 then
							xSql = xSql & "   AND MT_店舗選択表示.表示順 in (?"
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						else
							xSql = xSql & ",?"
							Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
						end if
					next
					xSql = xSql & ") "
				end if
		end select
		
		xSql = xSql & " AND NOT EXISTS "
		xSql = xSql & " (SELECT * FROM M_店舗ﾚｼﾋﾟ AS EXISTS店舗ﾚｼﾋﾟ "
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE EXISTS店舗ﾚｼﾋﾟ.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_店舗ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE EXISTS店舗ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		end if
		xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.食材CD = ?)"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdRecipe(meisai_ajax_search.asp):ACT5", apstrLogName, apblnConst_DebugMode)) Then
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If	
		
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
		
		
		'変更後食材がすでに存在している場合 変更前食材のﾃﾞｰﾀを削除 ACT6
		Set xParameterList = New ParameterList
	
		xSql = "DELETE FROM M_店舗ﾚｼﾋﾟ "
		xSql = xSql & " FROM M_店舗ﾚｼﾋﾟ "
		xSql = xSql & " INNER JOIN"		
		'JOIN テーブル
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " WTM_ﾚｼﾋﾟ業態店舗明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ業態店舗明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD"
				xSql = xSql & " "
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ単一明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ単一明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = WTM_ﾚｼﾋﾟ単一明細.店舗CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ単一明細.コード"
			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
				xSql = xSql & " WTM_ﾚｼﾋﾟ複数明細"
				xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = WTM_ﾚｼﾋﾟ複数明細.企業CD"
				xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = WTM_ﾚｼﾋﾟ複数明細.コード"
				xSql = xSql & " "
		end select
		
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_店舗ﾒﾆｭｰ"
			xSql = xSql & " ON  M_店舗ﾚｼﾋﾟ.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分 "
			xSql = xSql & " 	FROM M_店舗ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_店舗ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " INNER JOIN M_企業食材"
			xSql = xSql & " ON  M_店舗ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD"
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD"
			xSql = xSql & " AND M_企業食材.半製品区分 = 1"
			xSql = xSql & " AND M_企業食材.企業食材CD <> ?"
			Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
			
			xSql = xSql & " 	LEFT JOIN  "
			xSql = xSql & " 	(SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,MAX(新旧区分) AS MAX新旧区分 "
			xSql = xSql & " 	,ﾒﾆｭｰ区分 "
			xSql = xSql & " 	FROM M_店舗ﾚｼﾋﾟ AS 新旧判断ﾚｼﾋﾟ "
			xSql = xSql & " 	GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ区分) AS 新旧判断ﾚｼﾋﾟ	 "
			xSql = xSql & "     ON M_店舗ﾚｼﾋﾟ.企業CD = 新旧判断ﾚｼﾋﾟ.企業CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.店舗CD = 新旧判断ﾚｼﾋﾟ.店舗CD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰCD  "
			xSql = xSql & "     AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 新旧判断ﾚｼﾋﾟ.ﾒﾆｭｰ区分 "
		end if

		xSql = xSql & " INNER JOIN MT_店舗選択表示 "
		xSql = xSql & " ON M_店舗ﾚｼﾋﾟ.企業CD = MT_店舗選択表示.表示企業CD "
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = MT_店舗選択表示.表示店舗CD "
		xSql = xSql & " AND MT_店舗選択表示.表示店舗区分 = 0  "
		xSql = xSql & " AND MT_店舗選択表示.表示切替日 >= ? "
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日

		xSql = xSql & " WHERE SESSIONID = ?"
		Call xParameterList.AddVarchar(apstrSessionId, 20)				'ｾｯｼｮﾝID
		xSql = xSql & " AND 作成日時 = ?"
		Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'作成日時
		xSql = xSql & " AND 更新対象ﾌﾗｸﾞ = 1"
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.食材CD = ?"
		Call xParameterList.AddVarchar(apstrChangeBeforeSyokuzaiCd, 13)	'変更前食材CD
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_店舗ﾒﾆｭｰ.予約日 <= ?"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_店舗ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE (CASE WHEN 新旧判断ﾚｼﾋﾟ.MAX新旧区分 = 2 THEN 2 ELSE 0 END) END"
		end if
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = ?"
		Call xParameterList.AddNumeric(apintRecipePhase, 1, 0)	'ﾒﾆｭｰ区分
	
		'各条件
		select case apintMeisaiPhase
			case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO
			'■■■WTM_ﾚｼﾋﾟ業態店舗明細■■■		
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ業態店舗明細.店舗CD <> 0"
				
			case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
			'■■■WTM_ﾚｼﾋﾟ単一明細■■■
				xSql = xSql & " AND WTM_ﾚｼﾋﾟ単一明細.店舗CD <> 0"

			case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
			'■■■WTM_ﾚｼﾋﾟ複数明細■■■
					xTenpoList = split(request("hidSelTenpoList"),",")
					if cint(xTenpoList(0)) <> 0 then
						for xIdx = 0 to ubound(xTenpoList)
							if xIdx=0 then
								xSql = xSql & "   AND MT_店舗選択表示.表示順 in (?"
								Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
							else
								xSql = xSql & ",?"
								Call xParameterList.AddNumeric(trim(xTenpoList(xIdx)), 4, 0)	'店舗CD
							end if
						next
						xSql = xSql & ") "
					end if
		end select
		
		xSql = xSql & " AND EXISTS "
		xSql = xSql & " (SELECT * FROM M_店舗ﾚｼﾋﾟ AS EXISTS店舗ﾚｼﾋﾟ "
		if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE EXISTS店舗ﾚｼﾋﾟ.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN M_店舗ﾒﾆｭｰ.新予約日 > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		else
		'■■■半製品ﾚｼﾋﾟ■■■
			xSql = xSql & "  WHERE EXISTS店舗ﾚｼﾋﾟ.企業CD = M_企業食材.企業CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.店舗CD = M_店舗ﾚｼﾋﾟ.店舗CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD = M_企業食材.企業食材CD "
			xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.新旧区分 = CASE WHEN ISNULL(M_企業食材.新半製品開始日,'9999/99/99') > ? THEN 0 ELSE 新旧判断ﾚｼﾋﾟ.MAX新旧区分 END"
			Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		end if
		xSql = xSql & "  AND EXISTS店舗ﾚｼﾋﾟ.食材CD = ?)"
		Call xParameterList.AddVarchar(apstrChangeAfterSyokuzaiCd, 13)	'変更後食材CD
		
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdRecipe(meisai_ajax_search.asp):ACT6", apstrLogName, apblnConst_DebugMode)) Then
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing
			Response.Write("err")
			Exit Function
		End If
		
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCnt)
	

	'■■■M_店舗ﾚｼﾋﾟ(終)■■■
	end if
		
		
	afUpdRecipe = true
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
	
	if afGetWkTanituData(1) = false then		
		exit function
	end if
	
	
	For xIdx = 0 To ubound(xListTbl,2)
	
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
			.Parameters.Append .CreateParameter("strKigyoFoodCd",200,1,13,cstr(xListTbl(P_CON_CODE,xIdx)))	'半製品企業食材CD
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
			call csOutputSqlLogError("afCallRecipeDll","afDelTMPHanseihinRecipe(meisai_ajax_search.asp) ErrCd:" & ErrCd)
			Exit function
		End if
	next

	afDelTMPHanseihinRecipe = true
end function

function afUpdSyokuzaiChange()
'************************************************************************
'*	ファイル名	: function afUpdSyokuzaiChange
'*	版数		: 001
'*	機能概要	: 食材変更更新処理
'*	備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afUpdSyokuzaiChange = False

	on error resume next
	
	if (apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPETANI_TENPO) then
		aplngSeiTenpoCd = aplngTenpoCd
	else
		aplngSeiTenpoCd = 0
	end if
	
	'▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
		'レシピマスタ更新
		if afUpdRecipe()=false then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			exit function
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
			if afDelTMPHanseihinRecipe()=false then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				exit function
			end if
		end if
		
	'***** ｺﾐｯﾄ *****
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
				
	
	afUpdSyokuzaiChange = true
end function

function afWkChkKakunin()
'************************************************************************
'*	ファイル名	: function afWkChkKakunin
'*	版数		: 001
'*	機能概要	: ワークチェック確認（原価更新、食材指定変更）
'*	備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	afWkChkKakunin = False

	on error resume next
	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		select case apintPhase		
			case P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO		
				'業態/店舗ワークデータ取得
				if afGetWkGyotaiTenpoData(1)=false then
					exit function
				end if			
			case P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU
				'単一ワークデータ取得
				if afGetWkTanituData(1)=false then
					exit function
				end if		
			case P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI
				'複数ワークデータ取得
				if afGetWkMultiData(1)=false then
					exit function
				end if
			case P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE
			'食材指定変更
				select case apintMeisaiPhase
					case P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO	
						'業態/店舗ワークデータ取得
						if afGetWkGyotaiTenpoData(1)=false then
							exit function
						end if			
					case P_CON_SHORI_MODE_MEISAIPHASE_TANITU
						'単一ワークデータ取得
						if afGetWkTanituData(1)=false then
							exit function
						end if					
					case P_CON_SHORI_MODE_MEISAIPHASE_MULTI
						'複数ワークデータ取得
						if afGetWkMultiData(1)=false then
							exit function
						end if
				end select
		end select
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		'原価更新
		if afGetWkTanituData(1)=false then
			exit function
		end if
	end if
	
	afWkChkKakunin = true
end function

Function afExecuteTWP320(ByVal vExeMode())
'************************************************************************
'*  関数名      : afExecuteTWP320()
'*  機能概要    : バッチ起動処理
'*  引数        : vExeMode : 実行するExeの種類（業態/店舗のとき２つ同時指定可）
'*  戻り値      : 成功:True  失敗:False
'*  備考        : 
'*  更新履歴    : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
	Dim xExe
    Dim xIdx
    Dim wshShell

    afExecuteTWP320 = False

    on error resume next

    For xIdx = 0 To 1
        If vExeMode(xIdx) <> "" Then
            'バッチ起動用のコマンド生成
            xExe = "TWP320.exe"
            xExe = xExe & " """ & vExeMode(xIdx) & """"                 '実行区分文字列
            xExe = xExe & " """ & apstrSessionId & """"                 'SessionId
	        xExe = xExe & " """ & apstrSyoriTime & """"                 '作成日時
	        xExe = xExe & " """ & Session("wk_ComCD") & """"            '対象企業CD

	        Select Case vExeMode(xIdx)
		        Case "UpdateGenka_GyotaiMenu"
		        '業態ﾒﾆｭｰ
                    If apintPhase = P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU Then
                        xExe = xExe & " """ & aplngGyotaiCd & """"      '対象業態CD
                    Else
			            xExe = xExe & " """""                           '対象業態CD(指定無し)
                    End If
			        xExe = xExe & " """""                               '対象メニューCD
                Case "UpdateGenka_TenpoMenu"
                '店舗ﾒﾆｭｰ
			        If apintPhase = P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU Then
                        xExe = xExe & " """ & aplngSeiTenpoCd & """"    '対象店舗CD
                    Else
			            xExe = xExe & " """""                           '対象店舗CD(指定無し)
                    End If
			        xExe = xExe & " """""                               '対象メニューCD
		        Case "UpdateGenka_Hanseihin"
		        '半製品
			        xExe = xExe & " """""                               '対象企業食材CD
	        End Select

            xExe = xExe & " ""1"""                                      '派生更新フラグ
	        xExe = xExe & " """ & Session("PROCID") & """"              'プログラムID
            xExe = xExe & " """ & aplngGenkaKoushinShoriId(xIdx) & """" '処理ID
            xExe = xExe & " """ & cfGetServerName() & """"              'サーバ名
	
	        'バッチ起動
	        Set wshShell = Server.CreateObject("WScript.Shell")

	        If wshShell.Run(SERVER_EXEPATH & "BATCH\TWP320\" & xExe) <> 0 Then
                '起動失敗
                Response.Write("err_bat")
                Call asUpdateGenkaKoushinLog(P_CON_SHORI_STATUS_EXECUTE_NG, aplngGenkaKoushinShoriId(xIdx))
            Else
                afExecuteTWP320 = True
            End If
        End If
    Next
    Set wshShell = Nothing
End Function
%>
