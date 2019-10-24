<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'************************************************************************
    Dim xIdx
    Dim xstrTenpoInitCSV

    '初回検索時（検索結果に戻る用）の店舗SELECTBOX初期値（Cookie値）ロード
    aplngSearchYetMode = csLoadCookie("SearchYetMode", P_CON_SERCH_YET_MODE_OFF)
    If cLng(aplngSearchYetMode) = P_CON_SERCH_YET_MODE_ON Then
        xstrTenpoInitCSV = csLoadCookie("idUsableTenpo", "-1")
    Else
        xstrTenpoInitCSV = "-1"
    End If

    '基点日の設定
    apstrKitenDay = Mid(cfSetDateTime(), 1, 10)
%>

<% 'CSVファイルダウンロード用フォーム' %>
<form name="frmCsvDownload" id="frmCsvDownload" action="./default.asp" method="POST" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="hidShoriModeCSV" name="hidShoriModeCSV" value="<% cwStr(P_CON_SHORI_MODE_DOWNLOAD) %>">
	<input type="hidden" name="hidCreateDate" id="hidCreateDate" value="" />
	<input type="hidden" name="hidLogName"	  id="hidLogName"	 value="<% cwStr(agstrLogName) %>" />
	<input type="hidden" name="hidYoutoCSV"	  id="hidYoutoCSV"	 value="" />
</form>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="4">
            検索条件
        </td>
    </tr>

    <tr>
        <td class="cell_header" style="padding:3px">
            一覧表示用途
        </td>
        <td class="cell_field" colspan="3" style="padding:3px">
            <input type="radio" name="nameYouto" id="idrdoYouto_0" value="<% cwStr(P_CON_YOUTO_ALL  ) %>" checked />
            <label id="idlblYouto_0" for="idrdoYouto_0">各設定状況確認（設定単位の出力）</label>
            &nbsp
            <input type="radio" name="nameYouto" id="idrdoYouto_1" value="<% cwStr(P_CON_YOUTO_KIGYO) %>" />
            <label id="idlblYouto_1" for="idrdoYouto_1">各企業の設定有無確認（企業単位の出力）</label>
        </td>
    </tr>

    <tr>
        <td id="idTdUsableKigyo" class="cell_header_search KigyoSearchAreaOpener" style="padding:3px" >
            企業名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" width="40px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="idUsableKigyo" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idUsableKigyo" class="sel_100per" size="1">
			</select>
			<input type="hidden" aspitignore="true" id="idUsableKigyo_FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" id="idUsableKigyo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
			<input type="hidden" aspitignore="true" id="idUsableKigyo_InitValue"  value="0">
            <input type="hidden" aspitignore="true" id="idUsableKigyo_ValueType"     value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="idUsableKigyo_DataFilterKubun"  value="<% cwStr(G_CON_KIGYO_DATA_FILTER_NONE) %>">
        </td>
    </tr>


	<tr>
		<td id="idTdUsableTenpo" class="cell_header_search Tenpo_tmfk10_SearchAreaOpener" >
		    店舗名
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" width="40px" height="20px" style="vertical-align: middle;">
			<input type="hidden" aspitignore="true" class="Id_SelectBox" value="idUsableTenpo" />
			<input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
    		<input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="idUsableKigyo" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idUsableTenpo" class="sel_100per" size="5" multiple="multiple"  >
			</select>
			<input type="hidden" aspitignore="true" id="idUsableTenpo_FlagNoSelect"  value="2">
			<input type="hidden" aspitignore="true" id="idUsableTenpo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
			<input type="hidden" aspitignore="true" id="idUsableTenpo_InitValue"  value="<% cwStr(xstrTenpoInitCSV) %>">
    		<input type="hidden" aspitignore="true" id="idUsableTenpo_IdKigyoSelect" value="idUsableKigyo" />
		</td>
	</tr>



    <tr>
        <td class="cell_header" width="150px" style="padding:3px">
            メーカー／フォーマット<br />検索方法
        </td>

        <td class="cell_field" style="padding: 3px;" colspan="3">
            <input type="radio" name="nameSearch" id="idrdoSearch_0" value="<% cwStr(P_CON_SERCH_CONFIG) %>" checked />
            <label id="idlblSearch_0" for="idrdoSearch_0">マスタ設定値で検索</label>
            &nbsp
            <input type="radio" name="nameSearch" id="idrdoSearch_1" value="<% cwStr(P_CON_SERCH_RECEIVE) %>" />
            <label id="idlblSearch_1" for="idrdoSearch_1">最終集信情報で検索</label>
        </td>
    </tr>

    <tr>
        <td class="cell_header" style="padding:3px;width:150px">
            ＰＯＳメーカー
        </td>
        <td class="cell_field" style="padding:3px;width:240px">
            <select id="idselMaker" class="sel_100per" multiple>
                <option value="0" selected>全てのＰＯＳメーカー</option>
                <% For xIdx = 0 To apUsableMaker.RecordCnt - 1 %>
                    <option value="<% cwStr(apUsableMaker.RecordTbl(P_CON_IDX_MAKER_MAKERCD, xIdx)) %>"><% cwStr(apUsableMaker.RecordTbl(P_CON_IDX_MAKER_MAKERNAME, xIdx)) %></option>
                <% Next %>
            </select>
        </td>

        <td class="cell_header" style="padding:3px;width:150px">
            フォーマット
            <br />
            <br />
            <div style="text-align:center">
                <img id="btnNarrowFormat" name="btnNarrowFormat" src="<% cwStr(G_CON_IMG_BTN_NARROW) %>" alt="選択メーカーで絞込み" title="選択メーカーで絞込み"/>
            </div>
        </td>
        <td class="cell_field" style="padding:3px;width:240px">
            <div id="divUsableFormat">
                 <select id="idselFormat" class="sel_100per" multiple>
                    <option value="-1" selected>全てのフォーマット</option>
                    <% For xIdx = 0 To apUsableFormat.RecordCnt - 1 %>
                        <option value="<% cwStr(apUsableFormat.RecordTbl(P_CON_IDX_FORMAT_POSTYPE, xIdx)) %>"><% cwStr(apUsableFormat.RecordTbl(P_CON_IDX_FORMAT_FORMATNAME, xIdx)) %></option>
                    <% Next %>
                </select>
            </div>
        </td>
    </tr>

    <tr>
        <td class="cell_header" style="padding:3px">
            集信経路
        </td>
        <td class="cell_field" colspan="3" style="padding:3px">
            <select id="idselKeiro" class="sel_100per">
                <option value="0">全ての集信経路</option>
                <% For xIdx = 0 To apUsableKeiro.RecordCnt - 1 %>
                    <option value="<% cwStr(apUsableKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIROCD, xIdx)) %>"><% cwStr(apUsableKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIRONAME, xIdx)) %></option>
                <% Next %>

            </select>
        </td>
    </tr>

    <tr>
        <td class="cell_header" style="padding:3px">
            最終集信日時
        </td>
        <td class="cell_field" colspan="3" style="padding:3px">
            <input type="text" id="dateLastShushinDay_Y" aspitdate="true" maxlength="4" class="txtNum4" value="" />
            年&nbsp
            <select id="dateLastShushinDay_M" aspitdate="true" class="selNum2" >
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShushinEndDay), "") %>
            </select>月&nbsp
            <select id="dateLastShushinDay_D" aspitdate="true" class="selNum2" >
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateShushinEndDay), "") %>
            </select>日&nbsp
            <img name="imgLastShusinDay_Calender" id="dateLastShushinDay_Cal" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"  />
            &nbsp
            <select id="idselBeforeAfter" class="selNum4">
                <option value="<% cwStr(P_CON_SHUSHIN_BEFORE) %>" selected>以前</option>
                <option value="<% cwStr(P_CON_SHUSHIN_AFTER ) %>"         >以後</option>
            </select>
        </td>
    </tr>

    <tr>
        <td class="cell_header" style="padding:3px">
            設定有無
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <input type="radio" name="nameConfig" id="idrdoConfig_<% cwStr(P_CON_CONDITION_CONFIGURED) %>" value="<% cwStr(P_CON_CONDITION_CONFIGURED) %>" checked />
            <label id="idlblConfig_<% cwStr(P_CON_CONDITION_CONFIGURED) %>" for="idrdoConfig_<% cwStr(P_CON_CONDITION_CONFIGURED) %>">設定済</label>
            （
            <input type="checkbox" id="idchkConfig" value="0"/>
            <label id="idlblConfgCheck" for="idchkConfig">集信終了分を含む</label>
            ）
            &nbsp
            <input type="radio" name="nameConfig" id="idrdoConfig_<% cwStr(P_CON_CONDITION_NOT_SET) %>" value="<% cwStr(P_CON_CONDITION_NOT_SET) %>" />
            <label id="idlblConfig_<% cwStr(P_CON_CONDITION_NOT_SET) %>" for="idrdoConfig_<% cwStr(P_CON_CONDITION_NOT_SET) %>">未設定</label>
            &nbsp
            <input type="radio" name="nameConfig" id="idrdoConfig_<% cwStr(P_CON_CONDITION_RESERVATION) %>" value="<% cwStr(P_CON_CONDITION_RESERVATION) %>" />
            <label id="idlblConfig_<% cwStr(P_CON_CONDITION_RESERVATION) %>" for="idrdoConfig_<% cwStr(P_CON_CONDITION_RESERVATION) %>">保留</label>
            &nbsp
            <input type="radio" name="nameConfig" id="idrdoConfig_<% cwStr(P_CON_CONDITION_ALL) %>" value="<% cwStr(P_CON_CONDITION_ALL) %>" />
            <label id="idlblConfig_<% cwStr(P_CON_CONDITION_ALL) %>" for="idrdoConfig_<% cwStr(P_CON_CONDITION_ALL) %>">全て</label>
            &nbsp
        </td>
    </tr>

    <tr>
        <td class="cell_header" style="padding:3px">
            表示順
        </td>
        <td class="cell_field" style="padding: 3px;" colspan="3">
            <input type="radio" name="nameOrder" id="idrdoOrder_0" value="0" checked />
            <label id="idlblOrder_0" for="idrdoOrder_0">企業／店舗</label>
            &nbsp
            <input type="radio" name="nameOrder" id="idrdoOrder_1" value="1" />
            <label id="idlblOrder_1" for="idrdoOrder_1">設定フォーマット／企業／店舗</label>
            &nbsp
            <input type="radio" name="nameOrder" id="idrdoOrder_2" value="2" />
            <label id="idlblOrder_2" for="idrdoOrder_2">最終集信フォーマット／企業／店舗</label>
        </td>
    </tr>

    <tr>
        <td class="cell_header" style="padding:3px">
            表示件数
        </td>
        <td class="cell_field" style="padding:3px" colspan="3">
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    

    </table>
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>

    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />

    <input type="hidden" id="idhidProcID" value="" />           <% 'プロセスIDの一時退避（POS登録の共通JS部分で使用する） %>
    <input type="hidden" id="idhidCopyLayerWait" value="0" />   <% 'コピーレイヤのウェイト情報（0：Waitなし、1：Wait） %>
    <input type="hidden" id="idCSVDownloadResultCode" value="<% cwStr(aplngCSVDownloadResultCode) %>" />    <% 'CSVダウンロード時のエラー情報設定' %>
    

</div>
</form>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'固有ポップアップレイヤ
Call csCreateKigyoSearchLayerHtml_Param(false)
Call csCreateKigyoSearchLayerHtml_Param(true)

'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
'店舗検索レイヤー用
Call csCreateTenpo_tmfk10_SearchLayerHtml_Param(false)


'--------------------------------------------------
' 集信履歴表示レイヤ
'--------------------------------------------------
Call asCreateHtml_ReceiveHistoryLayer()

'--------------------------------------------------
' POS機種登録レイヤ
'--------------------------------------------------
Call asCreateHtml_RegistrationPos()

'--------------------------------------------------
' 複写レイヤ
'--------------------------------------------------
Call asCreateHtml_CopyAtOneTimeLayer()

'--------------------------------------------------
' 資料DLレイヤ
'--------------------------------------------------
Call asCreateHtml_DownloadDocuments()    
End Sub



Sub asCreateHtml_ReceiveHistoryLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ReceiveHistoryLayer()
'*  機能概要    : 集信履歴表示レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<div id="divReceiveHistoyLayer" class="PopupWrapper common_search_background PopupMargin">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3 divTextLeft">集信履歴表示</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_History" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_History" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_History" style="margin-top: 10px;">
    <form id="frmHistory" name="frmHistory">
        <div id="divVariableField">

        </div>
    </form>
    </div>
</div>

<%
End Sub
%>

<%
Sub asCreateHtml_CopyAtOneTimeLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CopyAtOneTimeLayer()
'*  機能概要    : 複写レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<div id="divCopyAtOneTimeLayer" class="PopupWrapper common_search_background PopupMargin">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3 divTextLeft">複写登録</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_CopyAtOneTime" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_CopyAtOneTime" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_CopyAtOneTime" style="margin-top: 10px;">
    <form id="frmCopyAtOneTime" name="frmHistory">
        <div id="divVariableFieldCopy">

        </div>
        <% '処理モードは初期値を設定しておく（必要時に応じてjs側で変えること）' %>
        <input type="hidden" id="idSyoriMode" value="<% cwStr(P_CON_COPY_SYORIMODE_NORMAL) %>" />
    </form>
    </div>
</div>

<%
End Sub
%>

<%
Sub asCreateHtml_DownloadDocuments()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DownloadDocuments()
'*  機能概要    : 資料DLレイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<div id="divDownloadDocumentsLayer" class="PopupWrapper common_search_background PopupMargin">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="divTitleBox1 divTitleBox1_ta">
        <div class="divTitleBox2 divTitleBox2_ta">
            <div class="divTitleBox3 divTextLeft">マッピング資料ダウンロード</div>
        </div>
    </div>
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_DownloadDocuments" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_DownloadDocuments" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_DownloadDocuments" style="margin-top: 10px;">
    <form id="frmDownloadDocuments" name="frmHistory">
        <div id="divVariableFieldDownloadDocuments">

        </div>
    </form>
    </div>
</div>

<%
End Sub
%>

