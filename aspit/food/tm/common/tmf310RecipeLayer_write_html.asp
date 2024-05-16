<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: tmf310RecipeLayer_write_html.asp
'*  機能概要	: レイヤ表示部分作成Ajax
'*  備考		: 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_write_const.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : tmf310_syokuzai_ajax_write_html.asp
'*  機能概要    : レイヤ表示部分作成Ajax
'*  備考		: 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************    
    Dim apRequestDataMap
    Dim apSelMenuCd
    Dim apMenuSiyoFlg
    Dim apPhase
    Dim apLogName
    Dim apSyoriTime
    Dim apSelKigyoCd
    Dim apSelGyotaiCd
    Dim apSelTenpo
    Dim apMenuPhase
    Dim apHanseihinRecipeTani
    Dim apKitenbi
    Dim apGetsudoTo
    Dim apTaisyobi
    Dim apGyotaiTenpoTransitionFlg
    Dim apMenuMeisai_DisplayCount
    Dim apLngDebugMode
    Dim apChkMenuGenkaKoshinFlg
    Dim apIntZeiHyojiKbn
    Dim apStrNewReserveDay
    Const P_CON_TMF310_LAYER_DEBUG_MODE_FALSE = 0

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If  


    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apSelMenuCd                 = apRequestDataMap.GetStr("hidMenuCd")
    apMenuSiyoFlg               = apRequestDataMap.GetLng("hidMenuSiyoFlg", P_CON_TMF310_LAYER_MENU_SIYO_FLG_GYOTAI)
    apPhase                     = apRequestDataMap.GetLng("hidPhase", P_CON_TMF310_LAYER_SHORI_MODE_MEISAI)
    apLogName                   = apRequestDataMap.GetStr("hidLogName")
    apSyoriTime                 = apRequestDataMap.GetStr("hidSyoriTime")
    apSelKigyoCd                = apRequestDataMap.GetStr("hidSelKigyoCd")
    apSelGyotaiCd               = apRequestDataMap.GetStr("hidSelGyotaiCd")
    apSelTenpo                  = apRequestDataMap.GetStr("hidSelTenpo")
    apMenuPhase                 = apRequestDataMap.GetLng("hidMenuPhase", P_CON_TMF310_LAYER_SHORI_MODE_MENU)
    apHanseihinRecipeTani       = apRequestDataMap.GetLng("hidHanseihinRecipeTani", P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO)
    apKitenbi                   = apRequestDataMap.GetStr("hidKitenbi")
    apGetsudoTo                 = apRequestDataMap.GetStr("hidGetsudoTo")
    apTaisyobi                  = apRequestDataMap.GetStr("hidTaisyobi")
    apGyotaiTenpoTransitionFlg  = apRequestDataMap.GetLng("hidGyotaiTenpoTransitionFlg", P_CON_TMF310_LAYER_GYOTAI_TENPO_SENI_FLG_SENI)
    apMenuMeisai_DisplayCount   = apRequestDataMap.GetLng("hidMenuMeisai_DisplayCount", P_CON_TMF310_LAYER_MAX_COUNT_DEFAULT)
	apLngDebugMode              = apRequestDataMap.GetLng("hidDebugMode", P_CON_TMF310_LAYER_DEBUG_MODE_FALSE)
    apChkMenuGenkaKoshinFlg     = apRequestDataMap.GetStr("hidChkMenuGenkaKoshinFlg")   
    apIntZeiHyojiKbn            = apRequestDataMap.GetInt("hidZeiHyojiKbn", 0)
    apStrNewReserveDay          = apRequestDataMap.GetStr("hidNewReserveDay")
    
    Set apRequestDataMap = Nothing

    Response.Clear()
    call asTMF310LayerTMF310_Layer_Create_registLayer()


Sub asTMF310LayerTMF310_Layer_Create_registLayer()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJSON_registLayer()
'*  機能概要    : レイヤ表示HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    :  Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

Dim xTitle                  'タイトル
Dim xRecipeLayerWidth

    If CLng(apMenuPhase) = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
        xTitle = "メニューレシピ設定"
        xRecipeLayerWidth = 1000
    Else
        xTitle = "半製品レシピ設定"
        xRecipeLayerWidth = 1150    
    End If

%>


<div id="divTMF310LayerRecipeAllFrame">
    <div id="divTMF310LayerRecipeSetteiFrame" class="PopupWrapper" >
        <div class="common_search_div_title" style="width:<%cwStr(xRecipeLayerWidth)%>px;">
            <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
            <div style="float: left;"><%cwStr(xTitle)%></div>
            <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;" onclick="cfClosePopup();">
        </div>
        <%'***** メッセージ表示部 *****%>
        <div id="divTMF310LayerRacipeSetteiLayer_DisplayMessage" style="display:none; width:<%cwStr(xRecipeLayerWidth)%>px;">
	        <table width="100%" height="100%">
	        <tr>
		        <td class="forMessage TMF310LayerMessage cell_center" style="vertical-align:middle;" id="idTMF310LayerRacipeSetteiLayer_DisplayMessage">
		        </td>
	        </tr>
	        </table>
        </div>

        <div id="idTMF310LayerMeisaiTestLayer"></div>
    </div>

    <%'食材変更レイヤー%>
    <div id="divTMF310LayerRecipeChangeFrame" class="PopupWrapper divTMF310LayerFrameClass">
        <div id="divTMF310LayerRecipeChangeTitle">
            <div class="common_search_div_title" style="width:900px;">
                <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
                <div style="float: left;">レシピ変更食材選択</div>
                <img src="<%cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" id="imgTMF310LayerSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
            </div>
        </div>
        <div id="idTMF310LayerRecipeChangeLayer" style="padding:10px 20px 10px 20px;">	
        </div>
    </div>

    <div>
    
        <input type="hidden" aspitignore="true" id="hidTMF310LayerPhase"                       value="<%cwStr(apPhase)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerLogName"                     value="'<%cwStr(apLogName)%>'">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerStrSyoriTime"                value="<%cwStr(apSyoriTime)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerSelKigyoCd"                  value="<%cwStr(apSelKigyoCd)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerSelGyotaiCd"                 value="<%cwStr(apSelGyotaiCd)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerSelTenpoCd"                  value="<%cwStr(apSelTenpo)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerMenuSiyoFlg"                 value="<%cwStr(apMenuSiyoFlg)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerMenuPhase"                   value="<%cwStr(apMenuPhase)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerSelMenuCd"                   value="<%cwStr(apSelMenuCd)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerHanseihinRecipeTani"         value="<%cwStr(apHanseihinRecipeTani)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerKitenbi"                     value="'<%cwStr(apKitenbi)%>'">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerGetsudoTo"                   value="'<%cwStr(apGetsudoTo)%>'">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerTaisyobi"                    value="<%cwStr(apTaisyobi)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerGyotaiTenpoTransitionFlg"    value="<%cwStr(apGyotaiTenpoTransitionFlg)%>">
        <input type="hidden" aspitignore="true" id="selTMF310LayerMenuMeisai_DisplayCount"     value="<%cwStr(apMenuMeisai_DisplayCount)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerDebugMode"                   value="<%cwStr(apLngDebugMode)%>">
        <input type="hidden" aspitignore="true" id="hidChkMenuGenkaKoshinFlg"                  value="<%cwStr(apChkMenuGenkaKoshinFlg)%>">
        <input type="hidden" aspitignore="true" id="hidZeiHyojiKbn"                            value="<%cwStr(apIntZeiHyojiKbn)%>">
        <input type="hidden" aspitignore="true" id="hidTMF310LayerNewReserveDay"               value="<%cwStr(apStrNewReserveDay)%>">

        <div style="visibility:hidden">
        <img src="<%cwStr(G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA)%>" id="idTMF310LayerSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right" onclick="asTMF310LayerChangeKensakuDisplay();">
        </div>
    </div>
</div>

<%
End Sub
%>
