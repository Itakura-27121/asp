<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<%
'************************************************************************
'*  ファイル名  : tenpo.asp
'*  機能概要    : 店舗検索レイヤのHTMLを返却する(ajax用)
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
    Dim apRequestDataMap    'パラメータリスト取得用
    
    agstrLogName   = "searchLayer"
    agblnDebugMode = False
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Set apRequestDataMap = New RequestDataMap
        Call csAjaxMain()
        Set apRequestDataMap = Nothing
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Err.Raise 9999, , "DBConnect Error"
    End If
    
'************************************************************************
'*  関数名      : Sub csAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csAjaxMain()
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call csCreateHtml()
    
End Sub


'************************************************************************
'*  関数名      : Sub csCreateHtml()
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csCreateHtml()
    Dim xPageLimitTbl()
    Dim xPageLimitCnt
    xPageLimitCnt = 5
    ReDim xPageLimitTbl(0, xPageLimitCnt - 1)
    xPageLimitTbl(0, 0) = 5
    xPageLimitTbl(0, 1) = 10
    xPageLimitTbl(0, 2) = 15
    xPageLimitTbl(0, 3) = 20
    xPageLimitTbl(0, 4) = 25
%>
<div id="divSearchTenpoLayer" style="width: 460px;">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">店舗検索</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right img_layer_closer" alt="閉じる" title="閉じる">
    </div>
    
    <div id="divSearchTenpoLayerMain">
        <form id="searchTenpoForm" onsubmit="return false;">
            <%'検索条件入力ブロック'%>
            <div id="divSearchTenpoLayerCriteria" style="margin-top: 10px">
                <table id="tblSearchTenpoLayerCriteria" class="tbl_border" style="width: 100%">
                <tbody>
                <tr>
                    <td class="common_search_cell_header" colspan="2">
                        店舗検索
                    </td>
                </tr>
                <tr style="width: 80px;">
                    <td class="common_search_cell_header">
                        表示件数
                    </td>
                    <td class="common_search_cell_field" nowrap>
                        <select name="lngPageLimit" class="selNum2">
                        <% Call csMakeTblList(xPageLimitTbl, xPageLimitCnt, 0, 0, 10) %>
                        </select>件
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header">
                        コード
                    </td>
                    <td class="common_search_cell_field" nowrap>
                        <input type="text" name="strCodeFrom" maxlength="4" class="txtNum4"/>
                        ～
                        <input type="text" name="strCodeTo" maxlength="4" class="txtNum4"/>
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header">
                        名称
                    </td>
                    <td class="common_search_cell_field" nowrap>
                        ＊<input type="text" name="strName" maxlength="30" style="width:300px"/>＊
                    </td>
                </tr>
                </tbody>
                </table>
            </div>
            <%'抽出条件引継用'%>
            <input type="hidden" name="lngFcMode" value="<% cwStr(apRequestDataMap.GetStr("lngFcMode")) %>"/>
            <input type="hidden" name="lngTenpoKubun" value="<% cwStr(apRequestDataMap.GetStr("lngTenpoKubun")) %>"/>
            <input type="hidden" name="strBaseDate" value="<% cwStr(apRequestDataMap.GetStr("strBaseDate")) %>"/>
            <input type="hidden" name="lngKigyoCode" value="<% cwStr(apRequestDataMap.GetStr("lngKigyoCode")) %>"/>
            <input type="hidden" name="strChikuPkey" value="<% cwStr(apRequestDataMap.GetStr("strChikuPkey")) %>"/>
            <input type="hidden" name="strChikuCode" value="<% cwStr(apRequestDataMap.GetStr("strChikuCode")) %>"/>
            <input type="hidden" name="strGyotaiPkey" value="<% cwStr(apRequestDataMap.GetStr("strGyotaiPkey")) %>"/>
            <input type="hidden" name="strGyotaiCode" value="<% cwStr(apRequestDataMap.GetStr("strGyotaiCode")) %>"/>
            <input type="hidden" name="blnHacchuBunruiDefined" value="<% cwStr(apRequestDataMap.GetStr("blnHacchuBunruiDefined")) %>"/>
            <input type="hidden" name="lngFilterTankaKubun" value="<% cwStr(apRequestDataMap.GetStr("lngFilterTankaKubun")) %>"/>
            <input type="hidden" name="lngKigyoDataFilterKubun" value="<% cwStr(apRequestDataMap.GetStr("lngKigyoDataFilterKubun")) %>"/>
            <%'セレクトボックス情報'%>
            <input type="hidden" name="selector" value="<% cwStr(apRequestDataMap.GetStr("selector")) %>"/>
            <input type="hidden" name="valueKey" value="<% cwStr(apRequestDataMap.GetStr("valueKey")) %>"/>
            <input type="hidden" name="textKey" value="<% cwStr(apRequestDataMap.GetStr("textKey")) %>"/>
            <input type="hidden" name="layerLevel" value="<% cwStr(apRequestDataMap.GetStr("layerLevel")) %>"/>
            <input type="hidden" name="multiple" value="<% cwStr(apRequestDataMap.GetStr("multiple")) %>"/>
        </form>
    </div>
    
    <%'明細ブロック'%>
    <div id="divSearchTenpoLayerMeisai" style="margin-top: 10px">
    </div>
    <%'ボタンブロック'%>
    <div id="divSearchTenpoLayerButtons" style="margin-top: 10px">
        <table style="width: 100%">
        <tr>
            <td style="width: 50%; text-align: center">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" class="img_button" id="img_button_SearchTenpoClear" alt="クリア" title="クリア" />
            </td>
            <td style="width: 50%; text-align: center">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" class="img_button" id="img_button_SearchTenpoSearch" alt="検索" title="検索" />
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub
%>
