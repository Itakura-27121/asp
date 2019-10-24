<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************

Function afGetMessage(ByVal vlngResultCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : 結果コードに対応するメッセージを取得
'*  引数        : ByVal vlngResultCode : 結果コード(IN)
'*  戻り値      : メッセージ
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xMessage
    
    Select Case vlngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_DUPLICATE
        xMessage = "指定の案件NO、リリースフェーズの案件情報は既に登録されています。"
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        xMessage = "他ユーザーにより既に削除されています。"
    Case P_CON_RESULT_CODE_ANKEN_MASTER_NONE
        xMessage = "<br>当画面は開発環境でのみ使用可能となります。</br>現在の環境では使用できません。</br>" 
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Result()
'*  機能概要    : 処理結果HTMLの出力処理(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (CLng(apMeisaiDBResult.RecordCnt) + CLng(aplngDisplayCount) - 1) \ CLng(aplngDisplayCount)
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<form id="frmMeisai" name="frmMeisai">
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(apMeisaiDBResult.RecordCnt) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<input type="hidden" id="hidMeisaiSearchResult"        value="0" />
<input type="hidden" id="lngRecordCnt"                 value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="lngRcdNumber"                 value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="hidlngCurrentPage"            value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="lngPageHoukou"                value="<% cwStr(aplngPageHoukou) %>" />
<input type="hidden" id="hidlngMeisaiDisplayCount"     value="<% cwStr(aparrMaxCount) %>" />
<input type="hidden" id="hidstrAnkenNum_NenFrom"       value="<% cwStr(apstrAnkenNum_NenFrom) %>" />
<input type="hidden" id="hidstrAnkenNum_BangoFrom"     value="<% cwStr(apstrAnkenNum_BangoFrom) %>" />
<input type="hidden" id="hidstrAnkenNum_NenTo"         value="<% cwStr(apstrAnkenNum_NenTo) %>" />
<input type="hidden" id="hidstrAnkenNum_BangoTo"       value="<% cwStr(apstrAnkenNum_BangoTo) %>" />
<input type="hidden" id="hidlngAnkenKanriCodeMethod"   value="<% cwStr(aplngAnkenKanriCodeMethod) %>" />
<input type="hidden" id="hidstrReleasePhase"           value="<% cwStr(apstrReleasePhase) %>" />
<input type="hidden" id="hidstrAnkenName"              value="<% cwStr(apstrAnkenName) %>" />
<input type="hidden" id="hidstrTantoName"              value="<% cwStr(apstrTantoName) %>" />
<input type="hidden" id="hidlngKintoneID"              value="<% cwStr(aplngKintoneID) %>" />
<input type="hidden" id="hidblnKaihatuOnly"            value="<% cwStr(cfIIf(apblnKaihatuOnly,1,0)) %>" />
<input type="hidden" id="hidblnKetugouOnly"            value="<% cwStr(cfIIf(apblnKetugouOnly,1,0)) %>" />
<input type="hidden" id="hidblnTestOnly"               value="<% cwStr(cfIIf(apblnTestOnly,1,0)) %>" />
<input type="hidden" id="hidblnHonbanOnly"             value="<% cwStr(cfIIf(apblnHonbanOnly,1,0)) %>" />
</form>
<%
End Sub

Function afMaxAnkenNum()  
'************************************************************************
'*  関数名      : Function afMaxAnkenNum() 
'*  機能概要    : 案件Noから最大の通番を抽出する
'*  戻り値      : True(正常)  False(異常)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xDBResult
    Dim xSql
    Dim xParameterList

    afMaxAnkenNum = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT Max(right([案件NO],3)) "
    xSql = xSql & "FROM 管理_案件マスタ WITH(NOLOCK) "
    xSql = xSql & "WHERE left([案件NO], 2) like ? "
    Call xParameterList.addVarchar(apstrSaisyuAnkenNum & "%",3)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afMaxAnkenNum(kensakuAjax_registLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afMaxAnkenNum = True
        If IsNull(xDBResult.FirstData) Then
            apstrSaisyuAnkentuban = ""
        Else
            apstrSaisyuAnkentuban = Cstr(xDBResult.FirstData)
        End If
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Case Else
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Sub asCreateHtml_KensakuInsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuInsertLayer()
'*  機能概要    : 案件管理レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xIdx
%>
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3 divTitleBox3_ta">案件管理情報</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert" class="forMessage" style="width:100%;text-align:center;"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_SinkiOnly" style="margin-top: 10px; margin-top: 10px;">
    <form id="frmInsert" name="frmInsert">
        <table class="tbl_radius tbl_shadow tbl_border">
            <table>
        <tr>
            <td class="cell_header">
                    最終案件No
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strSaisyuAnkenNum_Layer" class="txtNum3" maxlength="2" value = <% cwStr(P_CON_MAX_ANKEN_NUM) %> >
                _<label id="lblSaisyuAnkentuban"></label>               
            </td>
            <td>
                <img src="<% cwStr(G_CON_IMG_BTN_REDISPLAY) %>" name="imgRedisplay" class="img_button" onclick="<% cwStr(P_CON_MAX_ANKEN_NUM) %>"/>
            </td>
            </table>
        </tr>
        </table>
    </form>    
    </div>

    <div width="100%" >
       <table style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_Insert" class="img_button right" style="margin-top: 10px;"
             alt="入力リセット" title="入力リセット" />
       </table>
    </div>
        
    <div id="divMain_Layer" style="margin-top: 10px;">
        <form id="frmRegist" name="frmRegist">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header">
                    案件No
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strAnkenNumText_Layer" class="txtName txtWidth" maxlength="6"
                 value="" />
                <label id="strNyuryokuex">入力例) 17_012 &nbsp; ※西暦年_通番</label>
            <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" name="imgHissu_Icon" class="img_icon" />
            <div id="lblAnkenNumText_Layer">
            </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    リリースフェーズ
            </td>
            <td class="cell_field" nowrap>
            <select id="lngReleasePhase_Layer" class="selNum3">
            <% For xIdx = 0 To UBound(aparrReleasePhaseLayer) %>
                <option value="<% cwStr(aparrReleasePhaseLayer(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngReleasePhase_Layer, aparrReleasePhase(xIdx))) %>><% cwStr(aparrReleasePhaseLayer(xIdx)) %></option>
            <% Next %>
            </select>
            <div id="lblReleasePhase_Layer">
                <%cwStr(aplngReleasePhase_Layer)%>
            </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    KintoneID
            </td>
            <td class="cell_field cell_left" nowrap>        
                <input type="text" id="strKintoneID_Layer" class=" txtName8　" maxlength="6"
                 value="<%cwStr(apstrKintoneID_Layer)%>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    案件名
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strAnkenName_Layer" class="txtName" maxlength="100"
                 value="<%cwStr(apstrAnkenName_Layer)%>" />
                (全角50文字まで)
     <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" name="imgHissu_Icon_AnkenName" class="img_icon" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    主担当者名
            </td>
            <td class="cell_field" nowrap>
                <input type="text" id="strTantoName_Layer" class="txtName8" maxlength="20"
                 value="<%cwStr(apstrTantoName_Layer)%>" />
                (全角10文字まで)
            <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" name="imgHissu_Icon_TantouName" class="img_icon" 
            </td>   
        </tr>
        <tr>
            <td class="cell_header">
                案件保守区分
            </td>

            <td class="cell_field" nowrap>
                <span id="lngAnkenHoshuKubun_Layer">
                <label for="lngAnkenHoshuKubun_Layer_<% cwStr(P_CON_ANKENHOSHU_ANKEN) %>">
                    <input type="radio" name="lngAnkenHoshuKubun_Layer" id="lngAnkenHoshuKubun_Layer_<% cwStr(P_CON_ANKENHOSHU_ANKEN) %>" value="<% cwStr(P_CON_ANKENHOSHU_ANKEN) %>"
                     />案件
                </label>
                <label for="lngAnkenHoshuKubun_Layer_<% cwStr(P_CON_ANKENHOSHU_HOSHU) %>">
                    <input type="radio" name="lngAnkenHoshuKubun_Layer" id="lngAnkenHoshuKubun_Layer_<% cwStr(P_CON_ANKENHOSHU_HOSHU) %>" value="<% cwStr(P_CON_ANKENHOSHU_HOSHU) %>"
                     />保守
                </label>
                </span>
            </td>

        </tr>
        <tr>
            <td class="cell_header">
                    案件内容説明
            </td>
            <td class="cell_field" style="height:80px">
                <textarea id="strAnkenNaiyou_Layer" class="txtName" maxlength="400" cols="65" rows="5" 
                 value="<%cwStr(apstrAnkenNaiyou_Layer)%>" /></textarea>
                (全角200文字まで)
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                標準個別区分
            </td>
            <td class="cell_field" nowrap>
                <span id="lngHyoujyunKobetsuKubun_Layer">
                <label for="lngHyoujyunKobetsuKubun_Layer_<% cwStr(P_CON_HYOUJYUNKOBETU_HYOUJYUN)%>">
                    <input type="radio" name="lngHyoujyunKobetsuKubun_Layer" id="lngHyoujyunKobetsuKubun_Layer_<% cwStr(P_CON_HYOUJYUNKOBETU_HYOUJYUN)%>" value="<% cwStr(P_CON_HYOUJYUNKOBETU_HYOUJYUN)%>"
                     />標準
                </label>
                <label for="lngHyoujyunKobetsuKubun_Layer_<% cwStr(P_CON_HYOUJYUNKOBETU_KOBETU)%>">
                    <input type="radio" name="lngHyoujyunKobetsuKubun_Layer" id="lngHyoujyunKobetsuKubun_Layer_<% cwStr(P_CON_HYOUJYUNKOBETU_KOBETU)%>" value="<% cwStr(P_CON_HYOUJYUNKOBETU_KOBETU)%>"                   
                     />個別
                </label>
                </span>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    結合リリース日
            </td>
        <td class="cell_field" colspan="3" id="strKetugouDay_Layer">
            <select id="Ketugou_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apKetugouDate), "")%>
            </select>年
            <select id="Ketugou_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apKetugouDate), "") %>
            </select>月
            <select id="Ketugou_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apKetugouDate), "") %>
            </select>日
            <span id="Ketugou_W">　</span>
            <img src="<% cwStr(G_CON_IMG_CALENDER) %>" name="img_KetugouCalender" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" 
            </td>
        </tr>
        <tr>
            <td class="cell_header">
               テストリリース日     
            </td>
         <td class="cell_field" colspan="3" id="strTestDay_Layer">
            <select id="Test_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apTestDate), "") %>
            </select>年
            <select id="Test_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apTestDate), "") %>
            </select>月
            <select id="Test_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apTestDate), "") %>
            </select>日
            <span id="Test_W">　</span>
            <img src="<% cwStr(G_CON_IMG_CALENDER) %>" name="img_TestCalender" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    デモリリース日
            </td>
        <td class="cell_field" colspan="3" id="strDemoDay_Layer">
            <select id="Demo_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apDemoDate), "") %>
            </select>年
            <select id="Demo_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apDemoDate), "") %>
            </select>月
            <select id="Demo_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apDemoDate), "") %>
            </select>日
            <span id="Demo_W">　</span>
            <img src="<% cwStr(G_CON_IMG_CALENDER) %>" name="img_DemoCalender"class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                    本番リリース日
            </td>
        <td class="cell_field" colspan="3" is="strHonbanDay_Layer">
            <select id="Honban_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apHonbanDate), "") %>
            </select>年
            <select id="Honban_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apHonbanDate), "") %>
            </select>月
            <select id="Honban_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apHonbanDate), "") %>
            </select>日
            <span id="Honban_W">　</span>
            <img src="<% cwStr(G_CON_IMG_CALENDER) %>" name="img_HonbanCalender" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" /> 
            </td>
        </tr>
        </table>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgInsert_Layer" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="登録" title="登録" />
        </div>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgUpdate_Layer" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="更新" title="更新" />
        </div>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgDelete_Layer" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="削除" title="削除" />
        </div>
            <input type="hidden" id="hidlblAnkenNumText_Layer" />
            <input type="hidden" id="hidlblReleasePhase_Layer" />
            <input type="hidden" id="hidlngRcdNumber_Layer"             value="<% cwStr(aplngRcdNumber) %>" />
            <input type="hidden" id="hidlngCurrentPage_Layer"           value="<% cwStr(aplngCurrentPage) %>" />
            <input type="hidden" id="hidlngPageHoukou_Layer"            value="<% cwStr(aplngPageHoukou) %>" />
            <input type="hidden" id="hidlngMeisaiDisplayCount_Layer"    value="<% cwStr(aplngDisplayCount) %>" />
            <input type="hidden" id="hidstrAnkenNum_NenFrom_Layer"      value="<% cwStr(apstrAnkenNum_NenFrom) %>" />
            <input type="hidden" id="hidstrAnkenNum_BangoFrom_Layer"    value="<% cwStr(apstrAnkenNum_BangoFrom) %>" />
            <input type="hidden" id="hidstrAnkenNum_NenTo_Layer"        value="<% cwStr(apstrAnkenNum_NenTo) %>" />
            <input type="hidden" id="hidstrAnkenNum_BangoTo_Layer"      value="<% cwStr(apstrAnkenNum_BangoTo) %>" />
            <input type="hidden" id="hidlngAnkenKanriCodeMethod_Layer"  value="<% cwStr(aplngAnkenKanriCodeMethod) %>" />
            <input type="hidden" id="hidstrReleasePhase_Layer"          value="<% cwStr(apstrReleasePhase) %>" />
            <input type="hidden" id="hidstrAnkenName_Layer"             value="<% cwStr(apstrAnkenName) %>" />
            <input type="hidden" id="hidstrTantoName_Layer"             value="<% cwStr(apstrTantoName) %>" />
            <input type="hidden" id="hidstrKintoneID_Layer"             value="<% cwStr(apstrKintoneID) %>" />
            <input type="hidden" id="hidblnKaihatuOnly_Layer"           value="<% cwStr(apblnKaihatuOnly) %>" />
            <input type="hidden" id="hidblnKetugouOnly_Layer"           value="<% cwStr(apblnKetugouOnly) %>" />
            <input type="hidden" id="hidblnTestOnly_Layer"              value="<% cwStr(apblnTestOnly) %>" />
            <input type="hidden" id="hidblnHonbanOnly_Layer"            value="<% cwStr(apblnHonbanOnly) %>" />
            <input type="hidden" id="hidlngShoriModeFlg"/>
        </form>
        </div>                        
<%
End Sub

Sub asCreateHtml_KensakuRegistLayer_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuRegistLayer_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidRegistLayerResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidRegistLayerResultMessage" value="<% cwStr(aplngResultMessage) %>" />
<%  
End Sub

Function afExistsAnkenKanriMaster()
'************************************************************************
'*  関数名      : Function afExistsAnkenKanriMaster
'*  機能概要    : 案件_管理マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [管理_案件マスタ].[案件NO] "
    xSql = xSql & ",[管理_案件マスタ].[リリースフェーズ] "
    xSql = xSql & " FROM [管理_案件マスタ] WITH(NOLOCK) "
    xSql = xSql & " WHERE [管理_案件マスタ].[案件NO]     = ? "
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,6)                  '案件NO, varcher(6, 0)
    xSql = xSql & "   AND [管理_案件マスタ].[リリースフェーズ]   = ? "
    Call xParameterList.addVarchar(aplngReleasePhase_Layer,1)             'リリースフェーズ, numeric(1, 0)
    
    Set afExistsAnkenKanriMaster = cfIsExistData(xSql, xParameterList, "afExistsAnkenKanriMaster(default_vbsfunction.asp)")
    Set xParameterList = Nothing

End Function

Function afGetAnkenNameAnkenKanriObjMaster()
'************************************************************************
'*  関数名      : Function afGetAnkenNameAnkenKanriObjMaster
'*  機能概要    : 管理_案件オブジェクトマスタから案件名を取得する
'*  引数        : 無し
'*  戻り値      : True(正常)  False(異常)
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Set xParameterList = New ParameterList
    afGetAnkenNameAnkenKanriObjMaster = False

    xSql = ""
    xSql = xSql & " SELECT [管理_案件マスタ].[案件名]"
    xSql = xSql & " FROM   [管理_案件マスタ] WITH(NOLOCK) "
    xSql = xSql & " WHERE  [管理_案件マスタ].[案件NO] = ?"
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,6)                  '案件NO, varcher(6, 0)
    xSql = xSql & " AND    [管理_案件マスタ].[リリースフェーズ]   = ? "
    Call xParameterList.addVarchar(aplngReleasePhase_Layer,1)             'リリースフェーズ, numeric(1, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetAnkenNameAnkenKanriObjMaster(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrAnkenName_Layer = xDBResult.FirstData
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xDBResult.RecordCnt)
        Set xParameterList = Nothing
        Exit Function
    End Select   
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xDBResult.RecordCnt)
	Set xParameterList = Nothing
       
    afGetAnkenNameAnkenKanriObjMaster = True
    
End Function

Function afGetAnkenKanriObjMaster()
'************************************************************************
'*  関数名      : Function afGetAnkenKanriObjMaster
'*  機能概要    : 管理_案件オブジェクトマスタからデータを取得する
'*  引数        : 無し
'*  戻り値      : True(正常)  False(異常)
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetAnkenKanriObjMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL([管理_案件オブジェクトマスタ].[オブジェクト区分],'') オブジェクト区分 "
    xSql = xSql & ",ISNULL([管理_案件オブジェクトマスタ].[オブジェクト名],'') オブジェクト名"
    xSql = xSql & ",[管理_案件オブジェクトマスタ].[新規登録フラグ] 新規区分 "
    xSql = xSql & ",ISNULL([管理_案件オブジェクトマスタ].[変更内容],'') 変更内容"
    xSql = xSql & " FROM [管理_案件オブジェクトマスタ] WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN [管理_案件マスタ] WITH(NOLOCK) "
    xSql = xSql & " ON [管理_案件オブジェクトマスタ].[案件NO] = [管理_案件マスタ].[案件NO] "
    xSql = xSql & " AND [管理_案件オブジェクトマスタ].[リリースフェーズ] = [管理_案件マスタ].[リリースフェーズ] "
    xSql = xSql & " WHERE [管理_案件マスタ].[案件NO] = ?"
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,6)                  '案件NO, varcher(6, 0)
    xSql = xSql & "   AND [管理_案件マスタ].[リリースフェーズ]   = ? "
    Call xParameterList.addVarchar(aplngReleasePhase_Layer,1)             'リリースフェーズ, numeric(1, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetAnkenKanriObjMaster(default_vbsfunction.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        aplngAnkenObjRecordTotal = apMeisaiDBResult.RecordCnt
    Case SQL_DATA_NONE
        aplngObjKubun_ObjLayer           = ""
        apstrObjName_ObjLayer            = ""
        aplngSinkiTourokuflg_ObjLayer    = 0
        apstrHenkouNaiyou_ObjLayer       = ""
        aplngAnkenObjRecordTotal         = 0
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,apMeisaiDBResult.RecordCnt)
        Set xParameterList = Nothing
        Exit Function
    End Select   
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,apMeisaiDBResult.RecordCnt)
	Set xParameterList = Nothing        
    afGetAnkenKanriObjMaster = True
       
End Function

Function afDelete_AnkenObjMaster()
'************************************************************************
'*  関数名      : Function afDelete_AnkenObjMaster
'*  機能概要    : 管理_案件オブジェクトマスタの削除処理
'*  引数        : 無し
'*  戻り値      : True(正常)  False(異常)
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList

    afDelete_AnkenObjMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE"
    xSql = xSql & " FROM [管理_案件オブジェクトマスタ]"
    xSql = xSql & " WHERE [管理_案件オブジェクトマスタ].[案件NO] = ? "
    Call xParameterList.addVarchar(apstrAnkenNum_Layer,6)                  '案件NO, varcher(6, 0)
    xSql = xSql & "   AND [管理_案件オブジェクトマスタ].[リリースフェーズ] = ? "
    Call xParameterList.addVarchar(aplngReleasePhase_Layer,1)             'リリースフェーズ, numeric(1, 0)
    
    Set apMeisaiDBResult = cfExecuteSql(xSql, xParameterList, "afDelete_AnkenObjMaster(default_vbsfunction.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,apMeisaiDBResult.RecordCnt)
        Set xParameterList = Nothing
        Exit Function
    End Select   
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,apMeisaiDBResult.RecordCnt)
    Set xParameterList = Nothing
    afDelete_AnkenObjMaster = True
    
End Function

Function afInsert_AnkenObjMaster()
'************************************************************************
'*  関数名      : Function afInsert_AnkenObjMaster
'*  機能概要    : 管理_案件オブジェクトマスタの登録処理
'*  引数        : 無し
'*  戻り値      : True(正常)  False(異常)
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngObjKubun_ObjLayer
    Dim xstrObjName_ObjLayer
    Dim xlngSinkiTourokuflg_ObjLayer
    Dim xstrHenkouNaiyou_ObjLayer
    Dim xlngDeleteNum_ObjLayer

    afInsert_AnkenObjMaster = False

    For xIdx =  0 To apAddAnkenObjRecord
        xlngObjKubun_ObjLayer         = apRequestDataMap.GetLng("strObjKubun_ObjLayer" & xIdx,0)
        xstrObjName_ObjLayer          = apRequestDataMap.GetStr("strObjName_ObjLayer" & xIdx)
        xlngSinkiTourokuflg_ObjLayer  = apRequestDataMap.GetLng("blnSinkiKubun_ObjLayer" & xIdx,0)
        xstrHenkouNaiyou_ObjLayer     = apRequestDataMap.GetStr("strHenkouNaiyou_ObjLayer" & xIdx)
        xlngDeleteNum_ObjLayer        = apRequestDataMap.GetLng("hidChangeClickNum_" & xIdx,0)

        '空白行を除く
        If ( xlngObjKubun_ObjLayer <> 0 or xstrObjName_ObjLayer <> "" or xlngSinkiTourokuflg_ObjLayer <> 0 or xstrHenkouNaiyou_ObjLayer <> "" ) Then           
            '削除対象行以外をINSERT
            If xlngDeleteNum_ObjLayer = P_CON_INSERT_FLG Then 
                Set xParameterList = New ParameterList
                xSql = ""
                xSql = xSql & "INSERT INTO [管理_案件オブジェクトマスタ]"
                xSql = xSql & "     ([案件NO]"
                xSql = xSql & "     ,[リリースフェーズ]"
                xSql = xSql & "     ,[オブジェクト区分]"
                xSql = xSql & "     ,[オブジェクト名]"
                xSql = xSql & "     ,[新規登録フラグ]"
                xSql = xSql & "     ,[変更内容]"
                xSql = xSql & "     ) "
                xSql = xSql & "VALUES"
                xSql = xSql & "     (?"
                xSql = xSql & "     ,?"
                xSql = xSql & "     ,?"
                xSql = xSql & "     ,ISNULL(?,'')"
                xSql = xSql & "     ,?"
                xSql = xSql & "     ,ISNULL(?,''))"
                Call xParameterList.addVarchar(apstrAnkenNum_Layer,10)                       '案件No, varchar(10)    
                Call xParameterList.addNumeric(aplngReleasePhase_Layer, 1, 0)                'リリースフェーズ, numeric(1, 0)    
                Call xParameterList.addNumeric(xlngObjKubun_ObjLayer,1,0)                    'オブジェクト区分, numeric(1, 0)    
                Call xParameterList.addVarchar(xstrObjName_ObjLayer,500)                     'オブジェクト名, varchar(500)    
                Call xParameterList.addNumeric(xlngSinkiTourokuflg_ObjLayer,1,0)             '新規登録ﾌﾗｸﾞ, numeric(1, 0)    
                Call xParameterList.addVarchar(xstrHenkouNaiyou_ObjLayer,200)                '変更内容, varchar(200)   

                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_AnkenObjMaster(default_vbsfunction.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If xDBResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xDBResult.RecordCnt)
                    Set xParameterList = Nothing
                    Exit Function
                End Select   
                Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xDBResult.RecordCnt)
	            Set xParameterList = Nothing
            End If
        End If
    Next
        
    afInsert_AnkenObjMaster = True

End Function

Sub asCreateHtml_AnkenKanriObj()
'************************************************************************
'*  関数名      : Sub asCreateHtml_AnkenKanriObj()
'*  機能概要    : 案件管理レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xIdx
%>
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser" onclick="cfClosePopup()">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3 divTitleBox3_ta">案件管理オブジェクト情報</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="divObjMsgBlock" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="divObjMsg" class="forMessage" style="width:100%;text-align:center;"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divObjMainHead" style="margin-top: 10px; margin-top: 10px;">
    <form id="frmAnkenObjHead" name="frmAnkenObj">
        <table class="tbl_radius tbl_shadow tbl_border" >
        <tr>
            <td class="cell_header">
                    案件No
            </td>
            <td class="cell_field" nowrap>
            <div id="strAnkenNum_ObjLayer">
                <%cwStr(apstrAnkenNum_Layer)%>
            </div>
            </td>
            <td class="cell_header">
                    リリースフェーズ
            </td>
            <td class="cell_field" nowrap>
            <div id="lngReleasePhase_ObjLayer">
                <%cwStr(aplngReleasePhase_Layer)%>
            </div>
            </td>
            <td class="cell_header">
                    案件名
            </td>
            <td class="cell_field">
            <div id="strAnkenName_ObjLayer">
                <%cwStr(apstrAnkenName_Layer)%>
            </div>
            <input type="hidden" id="hidstrAnkenNum_ObjLayer" value="<%cwStr(apstrAnkenNum_Layer)%>" />
            <input type="hidden" id="hidlngReleasePhase_ObjLayer" value="<%cwStr(aplngReleasePhase_Layer)%>" />
        </table>
        </form>
    </div>
    <div id="divObjMain" style="margin-top: 10px; margin-top: 10px;">
    <form id="frmAnkenObj" name="frmAnkenObj">
      <table class="tbl_radius tbl_shadow tbl_border" width="900px">
<%
    Call asCreateHtml_AnkenKanriObjHeader()
%>
    <div>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_ADD_ROW) %>" name="imgGyouAdd_ObjLayer"　alt="行追加" title="行追加" class="img_button right" onclick="asAddRow();"/>
    </div>
<%
    If apMeisaiDBResult.RecordCnt > 0 Then
    'データ有る場合に入るループ    
        For xIdx = 0 To (apMeisaiDBResult.RecordCnt-1)
            Call asCreateHtml_AnkenKanriObjRecord(xIdx)
        Next 
        Call asCreateHtml_AnkenKanriObjNoDateRecord(xIdx)
    End If

    If aplngAnkenObjRecordTotal = 0 Then 
        For xIdx = 0 To aplngAnkenObjRecordTotal
         'データが無い場合、行追加ボタンが押された場合に通る
         Call asCreateHtml_AnkenKanriObjNoDateRecord(xIdx)
        Next
    End if
%>
        </table>
            <input type="hidden" id="hidAnkenSetteiResult"              value="<% cwStr(aplngResultCode) %>" />
            <input type="hidden" id="hidlngRcdNumber_Layer"             value="<% cwStr(aplngRcdNumber) %>" />
            <input type="hidden" id="hidlngCurrentPage_Layer"           value="<% cwStr(aplngCurrentPage) %>" />
            <input type="hidden" id="hidlngPageHoukou_Layer"            value="<% cwStr(aplngPageHoukou) %>" />
            <input type="hidden" id="hidlngMeisaiDisplayCount_Layer"    value="<% cwStr(aplngDisplayCount) %>" />
     </form>
     </div>  
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgUpdate_ObjLayer" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="更新" title="更新" />
        </div>
<%
End Sub

Sub asCreateHtml_AnkenKanriObjHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_AnkenKanriObjHeader()
'*  機能概要    : 案件管理レイヤの行追加レコードのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
      <tr>
         <td class="cell_header cell_center" width="100px" nowrap>オブジェクト区分</td>
         <td class="cell_header cell_center" width="26px" nowrap>オブジェクト名</td>
         <td class="cell_header cell_center" width="55px" nowrap>新規区分</td>
         <td class="cell_header cell_center" width="200px" nowrap>変更内容</td>
         <td class="cell_header cell_center" width="55px"></td>
      </tr>          
<%
End Sub

Sub asCreateHtml_AnkenKanriObjNoDateRecord(vCntId)
'************************************************************************
'*  関数名      : Sub asCreateHtml_AnkenKanriObjNoDateRecord()
'*  機能概要    : 案件管理レイヤの行追加レコードのHTMLを出力する
'*  引数        : vCntId:行追加された分のカウント数
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xIdx
%>
        <tr id="lngRecordIdNum_<%cwStr(vCntId)%>">
         <td class="cell_field">
         <select id="strObjKubun_ObjLayer<%cwStr(vCntId)%>" class="selNum10">
                <option value=""></option>
                <% For xIdx = 1 To UBound(aparrObjKubun) %>
                    <option value="<% cwStr(xIdx) %>"><% cwStr(aparrObjKubun(xIdx)) %></option>
                <% Next %>
          </select>
          </td>
            <td class="cell_field">
               <input type="text" id="strObjName_ObjLayer<%cwStr(vCntId)%>" class="" size ="46" maxlength="100"
                value="<%cwStr(apstrObjName_ObjLayer)%>" />
            </td>
            <td class="cell_field cell_center">
            <label for="blnSinkiKubun_ObjLayer">
                <input type="checkbox" id="blnSinkiKubun_ObjLayer<%cwStr(vCntId)%>" value= 1 <% cwStr(cfIIf(aplngSinkiTourokuflg_ObjLayer, "checked", 0)) %> />
            </label>
            </td>
            <td class="cell_field" nowrap>
                <input type ="text" id="strHenkouNaiyou_ObjLayer<%cwStr(vCntId)%>" class="txtName" maxlength="100"  
                 value="<%cwStr(apstrHenkouNaiyou_ObjLayer)%>" />
            </td>
            <td class="cell_field">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE2) %>" name ="imgDeleteRecord_ObjLayer" alt="削除" title="削除" class="img_button" onclick="asDeleteRecordRow(<%cwStr(vCntId)%>)">               
            </td>          
              <input type="hidden" id="hidChangeClickNum_<%cwStr(vCntId)%>" value="1"/>                  
              <input type="hidden" id="hidRecordNum" value="<%cwStr(vCntId)%>"/>        
        </tr>
        <table id="idTblAnkenObjRegist" width="900px" class="tbl_radius tbl_shadow tbl_border">

        <input type="hidden" id="hidAddAnkenObjRecord"      value="<% cwStr(aplngAnkenObjRecordTotal) %>" />
        <input type="hidden" id="lngTenpoCode"              value="<%%>" />
        <input type="hidden" id="strTenpoName"              value="<% %>" />
        <input type="hidden" id="lngRegistMode"             value="<% cwStr(aplngRegistMode)%>"/> 
        <input type="hidden" id="lngFlgModify"              value="0" />
        <input type="hidden" id="hidRegistResult"           value="<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL)%>" />
        <input type="hidden" id="hidarrObjKubunSelectHtml"  value="<% cwStr(aparrObjKubunSelectHtml) %>" />
<%
End Sub

Sub asCreateHtml_AnkenKanriObjRecord(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_AnkenKanriObjRecord()
'*  機能概要    : 案件管理レイヤの明細レコードのHTMLを出力する(データ有の場合)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xIdx
    Const IDX_ANKEN_OBJ_KUBUN            = 0
    Const IDX_ANKEN_OBJ_NAME             = 1
    Const IDX_ANKEN_OBJ_SINKI_KUBUN      = 2
    Const IDX_ANKEN_OBJ_HENKOU_NAIYOU    = 3

%>      
        <tr id="lngRecordIdNum_<%cwStr(vIdx)%>">
         <td class="cell_field">
         <select id="strObjKubun_ObjLayer<%cwStr(vIdx)%>" class="selNum10">
                <% For xIdx = 0 To UBound(aparrObjKubun) %>
                    <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(IDX_ANKEN_OBJ_KUBUN, vIdx),xIdx)) %>><% cwStr(aparrObjKubun(xIdx)) %></option>
                <% Next %>
          </select>
          </td>
          <td class="cell_field">
             <input type="text" id="strObjName_ObjLayer<%cwStr(vIdx)%>" size ="46" maxlength="100"
              value="<%cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_OBJ_NAME, vIdx))%>" />
          </td>
          <td class="cell_field cell_center">
          <label for="blnSinkiKubun_ObjLayer">
              <input type="checkbox" id="blnSinkiKubun_ObjLayer<%cwStr(vIdx)%>" value= 1 <% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(IDX_ANKEN_OBJ_SINKI_KUBUN, vIdx), "checked", 0)) %> />
          </label>
          </td>
          <td class="cell_field" nowrap>
              <input type="text" id="strHenkouNaiyou_ObjLayer<%cwStr(vIdx)%>" class="txtName" maxlength="400"  
               value="<%cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_OBJ_HENKOU_NAIYOU, vIdx))%>" />
          </td>
          <td class="cell_field">
              <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE2) %>" name ="imgDeleteRecord_ObjLayer" alt="削除" title="削除" class="img_button" onclick="asDeleteRecordRow(<%cwStr(vIdx)%>)">              
          </td>         
              <input type="hidden" id="hidChangeClickNum_<%cwStr(vIdx)%>" value="1"/>         
              <input type="hidden" id="hidRecordNum" value="<%cwStr(vIdx)%>"/>
        </tr>
<%
End Sub
%>
