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
'*  ファイル名  : bumon.asp
'*  機能概要    : 部門検索レイヤのHTMLを返却する(ajax用)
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
    Dim xstrSelectedTenpoName '選択店舗名 ※tgf480(在庫照会(在庫回転期間))向け機能
    xPageLimitCnt = 5
    ReDim xPageLimitTbl(0, xPageLimitCnt - 1)
    xPageLimitTbl(0, 0) = 5
    xPageLimitTbl(0, 1) = 10
    xPageLimitTbl(0, 2) = 15
    xPageLimitTbl(0, 3) = 20
    xPageLimitTbl(0, 4) = 25
    xstrSelectedTenpoName = apRequestDataMap.GetStr("strSelectedTenpoName")
%>
<div id="divSearchBumonLayer" style="width: 460px;">
    <div class="common_search_div_title clearfix">
        <div class="common_search_divArrow left">&gt;&gt;</div>
        <div class="left">部門検索</div>
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right img_layer_closer" alt="閉じる" title="閉じる">
    </div>
    
    <div id="divSearchBumonLayerMain">
        <form id="searchBumonForm" onsubmit="return false;">
            <%'検索条件入力ブロック'%>
            <div id="divSearchBumonLayerCriteria" style="margin-top: 10px">
                <table id="tblSearchBumonLayerCriteria" class="tbl_border" style="width: 100%">
                <tbody>
                <tr>
                    <td class="common_search_cell_header" colspan="2">
                        部門検索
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
                <% If xstrSelectedTenpoName <> "" Then %>
                <tr>
                    <td class="common_search_cell_header">
                        選択店舗
                    </td>
                    <td class="common_search_cell_field" nowrap>
                        <% cwStr(xstrSelectedTenpoName) %>
                    </td>
                </tr>
                <% End If %>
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
                        ＊<input type="text" name="strName" maxlength="20" style="width:300px"/>＊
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
            <input type="hidden" name="strTenpoIndex" value="<% cwStr(apRequestDataMap.GetStr("strTenpoIndex")) %>"/>
            <input type="hidden" name="blnDistinct" value="<% cwStr(apRequestDataMap.GetStr("blnDistinct")) %>"/>
            <input type="hidden" name="strBumonBaseDate" value="<% cwStr(apRequestDataMap.GetStr("strBumonBaseDate")) %>"/>
            <%'セレクトボックス情報'%>
            <input type="hidden" name="selector" value="<% cwStr(apRequestDataMap.GetStr("selector")) %>"/>
            <input type="hidden" name="valueKey" value="<% cwStr(apRequestDataMap.GetStr("valueKey")) %>"/>
            <input type="hidden" name="textKey" value="<% cwStr(apRequestDataMap.GetStr("textKey")) %>"/>
            <input type="hidden" name="layerLevel" value="<% cwStr(apRequestDataMap.GetStr("layerLevel")) %>"/>
            <input type="hidden" name="multiple" value="<% cwStr(apRequestDataMap.GetStr("multiple")) %>"/>
        </form>
    </div>
    
    <%'明細ブロック'%>
    <div id="divSearchBumonLayerMeisai" style="margin-top: 10px">
    </div>
    <%'ボタンブロック'%>
    <div id="divSearchBumonLayerButtons" style="margin-top: 10px">
        <table style="width: 100%">
        <tr>
            <td style="width: 50%; text-align: center">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" class="img_button" id="img_button_SearchBumonClear" alt="クリア" title="クリア" />
            </td>
            <td style="width: 50%; text-align: center">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" class="img_button" id="img_button_SearchBumonSearch" alt="検索" title="検索" />
            </td>
        </tr>
        </table>
    </div>
</div>
<%
End Sub
%>
