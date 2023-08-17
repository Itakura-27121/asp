<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Zaiko()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Zaiko()
'*  機能概要    : 在庫基本マスタ画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : リリース時期考慮にて、「棚卸カレンダー使用区分」は
'*              : 一旦、非表示化(display:none)
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 18.6.27 【ASPIT要望】項目の文言変更（help-2554） by 末永
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 22.2.22 No.240  棚卸入力における半製品の評価単価自動更新（s-1100） by 川上
'*              : Rev 23.8.16 No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************
    Dim xIdx
    xIdx = 0
%>

<%
'--------------------------------------------------
' 在庫基本マスタ表示部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" style="height:auto; width:950px">

    <%If apintTranseferJudge > 0 Then%>
        <%If CLng(apintDataTransferFlg) = 0 Then%>
            <div style="width:900px; margin-top:10px; margin-bottom:10px;">
                <div class="forMessage" style="text-align:center; line-height:15px; "><% cwStr(P_CON_MSG_DATA_TRANSEFER1) %><br><% cwStr(P_CON_MSG_DATA_TRANSEFER2) %></div>
            </div>
        <%End If%>
    <%End If%>
    
    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-bottom: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" colspan="2">
            在庫締済み年月
        </td>
        <div id="idShimeYearMonth1" class="left">
        <td class="cell_field" colspan="1">
		    <%If apintShimeYmJudge > 0 Then%>
			    <label type="text" id="lblShimeYear" name="lblShimeYear"><% cwStr(apstrShimeYear) %></label>年
			    <label type="text" id="lblShimeMonth" name="lblShimeMonth"><% cwStr(apstrShimeMonth) %></label>月度
			<%Else %>
                <select id="idZaikoSimeYearNm" name="intZaikoSimeYearNm">
                    <option value="0" <% cwStr(cfCompareToSelected(0, apintShimeYIdx)) %>></option>
                    <option value="<% cwStr(apstrZaikoZennen) %>" <% cwStr(cfCompareToSelected(1, apintShimeYIdx)) %>><% cwStr(apstrZaikoZennen) %></option>
                    <option value="<% cwStr(apstrZaikoTonen) %>" <% cwStr(cfCompareToSelected(2, apintShimeYIdx)) %>><% cwStr(apstrZaikoTonen) %></option>
                </select>年
                <select id="idZaikoSimeMonthNm" name="intZaikoSimeMonthNm">
                    <option value="0" <% cwStr(cfCompareToSelected(xIdx, apintShimeMIdx)) %>></option>
                <% For xIdx = 1 To 12 %>
                    <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, apintShimeMIdx)) %>><% cwStr(xIdx) %></option>
                <% Next %>
                </select>月度
                ※在庫棚卸管理を開始したい年月の前月を指定してください。
		    <%End If%>
        </td>
        </div>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="3">
            「在庫の管理方法」に関する設定項目
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            単価再計算対象
        </td>
        <td class="cell_field" colspan="1">
            <div id="idchkTargetTankaAraigae" class="left">
            <label for="chkTargetTankaAraigae">
                <input type="checkbox" id="chkTargetTankaAraigae" name="chkTargetTankaAraigae" value="1" class="blnDeleteFlg"
                 <% cwStr(cfCompareToChecked(apintchkTargetTankaAraigae, "1")) %> />出庫単価は再計算対象外とする
                </div>
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2" rowspan="2">
            棚卸未入力食材の管理方法
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiSyokuzaiMethod" class="left">
            <label for="intTanaorosiSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_ZERO_VALUE) %>">
                <input type="radio" name="intTanaorosiSyokuzaiMethod"
                 id="intTanaorosiSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_ZERO_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_ZERO_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiSyokuzaiMethod, G_CON_TANAOROSI_ZERO_VALUE)) %>
                 />在庫締処理時に「棚卸数=0」とする
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiSyokuzaiMethod" class="left">
            <label for="intTanaorosiSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_THEORY_VALUE) %>">
                <input type="radio" name="intTanaorosiSyokuzaiMethod"
                 id="intTanaorosiSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_THEORY_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_THEORY_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiSyokuzaiMethod, G_CON_TANAOROSI_THEORY_VALUE)) %>
                 />在庫締処理時に「棚卸数=理論在庫数（但し、理論在庫数＜0の場合、棚卸数=0）」とする
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            経費科目在庫計上区分
        </td>
        <td class="cell_field" colspan="1">
            <div id="idKeihiKamokuMethod" class="left">
            <label for="intKeihiKamokuMethod_<% cwStr(G_CON_NOT_KEIJO_VALUE) %>">
                <input type="radio" name="intKeihiKamokuMethod"
                 id="intKeihiKamokuMethod_<% cwStr(G_CON_NOT_KEIJO_VALUE) %>"
                 value="<% cwStr(G_CON_NOT_KEIJO_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintKeihiKamokuMethod, G_CON_NOT_KEIJO_VALUE)) %>
                 />計上しない
            </label>
            <label for="intKeihiKamokuMethod_<% cwStr(G_CON_KEIJO_VALUE) %>">
                <input type="radio" name="intKeihiKamokuMethod"
                 id="intKeihiKamokuMethod_<% cwStr(G_CON_KEIJO_VALUE) %>"
                 value="<% cwStr(G_CON_KEIJO_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintKeihiKamokuMethod, G_CON_KEIJO_VALUE)) %>
                 />計上する
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="3">
            「棚卸の単価」に関する設定項目
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            単価計算単位
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTankaCalcUnitMethod" class="left">
            <label for="intTankaCalcUnitMethod_<% cwStr(G_CON_TANKA_BUMON_VALUE) %>">
                <input type="radio" name="intTankaCalcUnitMethod"
                 id="intTankaCalcUnitMethod_<% cwStr(G_CON_TANKA_BUMON_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_BUMON_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcUnitMethod, G_CON_TANKA_BUMON_VALUE)) %>
                 />部門単位
            </label>
            <label for="intTankaCalcUnitMethod_<% cwStr(G_CON_TANKA_TENPO_VALUE) %>">
                <input type="radio" name="intTankaCalcUnitMethod"
                 id="intTankaCalcUnitMethod_<% cwStr(G_CON_TANKA_TENPO_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_TENPO_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcUnitMethod, G_CON_TANKA_TENPO_VALUE)) %>
                 />店舗単位
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            単価計算区分(食材)
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTankaCalcKubunMethod" class="left">
            <label for="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_LAST_SHIIRE_VALUE) %>">
                <input type="radio" name="intTankaCalcKubunMethod"
                 id="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_LAST_SHIIRE_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_LAST_SHIIRE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcKubunMethod, G_CON_TANKA_LAST_SHIIRE_VALUE)) %>
                 />最終仕入単価
            </label>
            <label for="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_MONTH_AVG_VALUE) %>">
                <input type="radio" name="intTankaCalcKubunMethod"
                 id="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_MONTH_AVG_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_MONTH_AVG_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcKubunMethod, G_CON_TANKA_MONTH_AVG_VALUE)) %>
                 />月別総平均単価
            </label>
            <label for="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_SAKIIRE_SAKIDASHI_VALUE) %>">
                <input type="radio" name="intTankaCalcKubunMethod"
                 id="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_SAKIIRE_SAKIDASHI_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_SAKIIRE_SAKIDASHI_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcKubunMethod, G_CON_TANKA_SAKIIRE_SAKIDASHI_VALUE)) %>
                 />先入先出法
            </label>
            <label for="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_MASTER_VALUE) %>">
                <input type="radio" name="intTankaCalcKubunMethod"
                 id="intTankaCalcKubunMethod_<% cwStr(G_CON_TANKA_MASTER_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_MASTER_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcKubunMethod, G_CON_TANKA_MASTER_VALUE)) %>
                 />マスタ単価
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            単価計算区分(半製品)
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTankaCalcKubunHanSeihinMethod" class="left">
            <label for="intTankaCalcKubunHanSeihinMethod_<% cwStr(G_CON_TANKA_HANSEIHIN_SYOKUZAI_VALUE) %>">
                <input type="radio" name="intTankaCalcKubunHanSeihinMethod"
                 id="intTankaCalcKubunHanSeihinMethod_<% cwStr(G_CON_TANKA_HANSEIHIN_SYOKUZAI_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_HANSEIHIN_SYOKUZAI_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcKubunHanSeihinMethod, G_CON_TANKA_HANSEIHIN_SYOKUZAI_VALUE)) %>
                 />食材の設定に準拠する
            </label>
            <label for="intTankaCalcKubunHanSeihinMethod_<% cwStr(G_CON_TANKA_HANSEIHIN_MASTER_VALUE) %>">
                <input type="radio" name="intTankaCalcKubunHanSeihinMethod"
                 id="intTankaCalcKubunHanSeihinMethod_<% cwStr(G_CON_TANKA_HANSEIHIN_MASTER_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_HANSEIHIN_MASTER_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcKubunHanSeihinMethod, G_CON_TANKA_HANSEIHIN_MASTER_VALUE)) %>
                 />マスタ単価
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2" rowspan="2">
            単価計算詳細（引継期間）
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTankaCalcDetailMethodOff" class="left">
            <label for="intTankaCalcDetailMethod_<% cwStr(G_CON_TANKA_NOSET_VALUE) %>">
                <input type="radio" name="intTankaCalcDetailMethod"
                 id="intTankaCalcDetailMethod_<% cwStr(G_CON_TANKA_NOSET_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_NOSET_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcDetailMethod, G_CON_TANKA_NOSET_VALUE)) %>
                 />設定なし
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="1">
            <div id="idTankaCalcDetailMethodOn" class="left">
            <label for="intTankaCalcDetailMethod_<% cwStr(G_CON_TANKA_PASTMONTH_VALUE) %>">
                <input type="radio" name="intTankaCalcDetailMethod"
                 id="intTankaCalcDetailMethod_<% cwStr(G_CON_TANKA_PASTMONTH_VALUE) %>"
                 value="<% cwStr(G_CON_TANKA_PASTMONTH_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTankaCalcDetailMethod, G_CON_TANKA_PASTMONTH_VALUE)) %>
                 />当月を含む過去
            </label>
            </div>
            <div id="idTankaCalcDetailMonthNm" class="left">
            <select id="intTankaCalcDetailMonthNm" name="intTankaCalcDetailMonthNm" onchange="asReCalc(this);">
            <% For xIdx = 1 To 12 %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, apintTankaCalcDetailMethodMonth)) %>><% cwStr(xIdx) %></option>
            <% Next %>
            </select>
            ヶ月動きがなく、<label id="intTankaCalcDetailReMonth"><% cwStr(apstrMonthReCalc) %></label>
ヶ月前の月末棚卸も実施していない食材はマスタ単価を使用する
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header cell_center" colspan="3">
            「棚卸の画面制御」に関する設定項目
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            棚卸実施単位
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiImplementUnitMethod" class="left">
            <label for="intTanaorosiImplementUnitMethod_<% cwStr(G_CON_TANAOROSI_IMPUNIT_BUMON_VALUE) %>">
                <input type="radio" name="intTanaorosiImplementUnitMethod"
                 id="intTanaorosiImplementUnitMethod_<% cwStr(G_CON_TANAOROSI_IMPUNIT_BUMON_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_IMPUNIT_BUMON_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiImplementUnitMethod, G_CON_TANAOROSI_IMPUNIT_BUMON_VALUE)) %>
                 />部門単位で棚卸を実施する
            </label>
            <label for="intTanaorosiImplementUnitMethod_<% cwStr(G_CON_TANAOROSI_IMPUNIT_TENPO_VALUE) %>">
                <input type="radio" name="intTanaorosiImplementUnitMethod"
                 id="intTanaorosiImplementUnitMethod_<% cwStr(G_CON_TANAOROSI_IMPUNIT_TENPO_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_IMPUNIT_TENPO_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiImplementUnitMethod, G_CON_TANAOROSI_IMPUNIT_TENPO_VALUE)) %>
                 />店舗単位で棚卸を実施する
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            棚卸数集計実施区分
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiImplementKubunMethod" class="left">
            <label for="intTanaorosiImplementKubunMethod_<% cwStr(G_CON_TANAOROSI_IMPKUBUN_SHOKUZAI_VALUE) %>">
                <input type="radio" name="intTanaorosiImplementKubunMethod"
                 id="intTanaorosiImplementKubunMethod_<% cwStr(G_CON_TANAOROSI_IMPKUBUN_SHOKUZAI_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_IMPKUBUN_SHOKUZAI_VALUE) %>"
                 disabled="disabled"                 
                 <% cwStr(cfCompareToChecked(apintTanaorosiImplementKubunMethod, G_CON_TANAOROSI_IMPKUBUN_SHOKUZAI_VALUE)) %>
                 />食材ごとに棚卸数を集計する
            </label>
            <label for="intTanaorosiImplementKubunMethod_<% cwStr(G_CON_TANAOROSI_IMPKUBUN_HACHUBUNRUI_VALUE) %>">
                <input type="radio" name="intTanaorosiImplementKubunMethod"
                 id="intTanaorosiImplementKubunMethod_<% cwStr(G_CON_TANAOROSI_IMPKUBUN_HACHUBUNRUI_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_IMPKUBUN_HACHUBUNRUI_VALUE) %>"
                 disabled="disabled"                 
                 <% cwStr(cfCompareToChecked(apintTanaorosiImplementKubunMethod, G_CON_TANAOROSI_IMPKUBUN_HACHUBUNRUI_VALUE)) %>
                 />発注分類別に棚卸数を集計する
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" rowspan="5" width="10px">
            棚<br>卸<br>実<br>施<br>日
        </td>
        <td class="cell_header" width="200px">
            棚卸カレンダー使用区分
        </td>
        <td class="cell_field" colspan="1" width="*">
            <div id="idTanaorosiCalUseKubunMethod" class="left">
            <label for="intTanaorosiCalUseKubunMethod_<% cwStr(P_CON_TANAOROSI_CALENDAR_NOTUSE_VALUE) %>">
                <input type="radio" name="intTanaorosiCalUseKubunMethod"
                 id="intTanaorosiCalUseKubunMethod_<% cwStr(P_CON_TANAOROSI_CALENDAR_NOTUSE_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_CALENDAR_NOTUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiCalUseKubunMethod, P_CON_TANAOROSI_CALENDAR_NOTUSE_VALUE)) %>
                 />使用しない
            </label>
            <label for="intTanaorosiCalUseKubunMethod_<% cwStr(P_CON_TANAOROSI_CALENDAR_KIGYOUSE_VALUE) %>">
                <input type="radio" name="intTanaorosiCalUseKubunMethod"
                 id="intTanaorosiCalUseKubunMethod_<% cwStr(P_CON_TANAOROSI_CALENDAR_KIGYOUSE_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_CALENDAR_KIGYOUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiCalUseKubunMethod, P_CON_TANAOROSI_CALENDAR_KIGYOUSE_VALUE)) %>
                 />使用する(企業単位で使用する)
            </label>
            <label for="intTanaorosiCalUseKubunMethod_<% cwStr(P_CON_TANAOROSI_CALENDAR_TENPOUSE_VALUE) %>">
                <input type="radio" name="intTanaorosiCalUseKubunMethod"
                 id="intTanaorosiCalUseKubunMethod_<% cwStr(P_CON_TANAOROSI_CALENDAR_TENPOUSE_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_CALENDAR_TENPOUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiCalUseKubunMethod, P_CON_TANAOROSI_CALENDAR_TENPOUSE_VALUE)) %>
                 />使用する(店舗単位で使用する)
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            月末棚卸区分
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiEndMonthKubunMethod" class="left">
            <label for="intTanaorosiEndMonthKubunMethod_<% cwStr(P_CON_TANAOROSI_ENDMONTH_NOTPERFORM_VALUE) %>">
                <input type="radio" name="intTanaorosiEndMonthKubunMethod"
                 id="intTanaorosiEndMonthKubunMethod_<% cwStr(P_CON_TANAOROSI_ENDMONTH_NOTPERFORM_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_ENDMONTH_NOTPERFORM_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiEndMonthKubunMethod, P_CON_TANAOROSI_ENDMONTH_NOTPERFORM_VALUE)) %>
                 />実施しない
            </label>
            <label for="intTanaorosiEndMonthKubunMethod_<% cwStr(P_CON_TANAOROSI_ENDMONTH_PERFORM_VALUE) %>">
                <input type="radio" name="intTanaorosiEndMonthKubunMethod"
                 id="intTanaorosiEndMonthKubunMethod_<% cwStr(P_CON_TANAOROSI_ENDMONTH_PERFORM_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_ENDMONTH_PERFORM_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiEndMonthKubunMethod, P_CON_TANAOROSI_ENDMONTH_PERFORM_VALUE)) %>
                 />実施する
            </label>
            </div>
            <div id="idTanaorosiEndMonthOnlyMethod" class="left">(
            <label for="chkTanaorosiOnlyEndMonth">
                <input type="checkbox" id="chkTanaorosiOnlyEndMonth" name="chkTanaorosiOnlyEndMonth" 
                value="<% cwStr(P_CON_TANAOROSI_ENDMONTH_ONLY_PERFORM_VALUE) %>" class="blnDeleteFlg"
                 <% cwStr(cfCompareToChecked(apintchkTanaorosiOnlyEndMonth, P_CON_TANAOROSI_ENDMONTH_ONLY_PERFORM_VALUE)) %> />月末のみ実施
            </label>
            </div>
            <div id="idTanaorosiEndMonthFutureDayPermissionMethod" class="left">
            <label for="chkTanaorosiEndMonthFutureDayPermission">
                <input type="checkbox" id="chkTanaorosiEndMonthFutureDayPermission" 
                    name="chkTanaorosiEndMonthFutureDayPermission" 
                    value="<% cwStr(P_CON_TANAOROSI_ENDMONTH_FUTUREDAY_PERMISSION_VALUE) %>" class="blnDeleteFlg"
                 <% cwStr(cfCompareToChecked(apintTanaorosiEndMonthFutureDayPermission, P_CON_TANAOROSI_ENDMONTH_FUTUREDAY_PERMISSION_VALUE)) %> />当月末のみ未来日入力を許可
            </label>)
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            週棚卸区分
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiWeekKubunMethod" class="left">
            <label for="intTanaorosiWeekKubunMethod_<% cwStr(P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE) %>">
                <input type="radio" name="intTanaorosiWeekKubunMethod"
                 id="intTanaorosiWeekKubunMethod_<% cwStr(P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiWeekKubunMethod, P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE)) %>
                 />週棚卸に曜日指定は行わない
            </label>
            <label for="intTanaorosiWeekKubunMethod_<% cwStr(P_CON_TANAOROSI_WEEK_KOTEI_VALUE) %>">
                <input type="radio" name="intTanaorosiWeekKubunMethod"
                 id="intTanaorosiWeekKubunMethod_<% cwStr(P_CON_TANAOROSI_WEEK_KOTEI_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_WEEK_KOTEI_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiWeekKubunMethod, P_CON_TANAOROSI_WEEK_KOTEI_VALUE)) %>
                 />指定曜日の棚卸を実施する（固定）
            </label>
            <label for="intTanaorosiWeekKubunMethod_<% cwStr(P_CON_TANAOROSI_WEEK_NINI_VALUE) %>">
                <input type="radio" name="intTanaorosiWeekKubunMethod"
                 id="intTanaorosiWeekKubunMethod_<% cwStr(P_CON_TANAOROSI_WEEK_NINI_VALUE) %>"
                 value="<% cwStr(P_CON_TANAOROSI_WEEK_NINI_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiWeekKubunMethod, P_CON_TANAOROSI_WEEK_NINI_VALUE)) %>
                 />指定曜日の棚卸を実施する（任意）
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            棚卸曜日指定
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiYobiShiteiMethod" class="left">
            <label for="chkTanaorosiYoubi_1">
            <input type="checkbox" id="chkTanaorosiYoubi_1" name="chkTanaorosiYoubi_1" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiYoubi_1, "1")) %> />日
            </label>
            <label for="chkTanaorosiYoubi_2">
            <input type="checkbox" id="chkTanaorosiYoubi_2" name="chkTanaorosiYoubi_2" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiYoubi_2, "1")) %> />月
            </label>
            <label for="chkTanaorosiYoubi_3">
            <input type="checkbox" id="chkTanaorosiYoubi_3" name="chkTanaorosiYoubi_3" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiYoubi_3, "1")) %> />火
            </label>
            <label for="chkTanaorosiYoubi_4">
            <input type="checkbox" id="chkTanaorosiYoubi_4" name="chkTanaorosiYoubi_4" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiYoubi_4, "1")) %> />水
            </label>
            <label for="chkTanaorosiYoubi_5">
            <input type="checkbox" id="chkTanaorosiYoubi_5" name="chkTanaorosiYoubi_5" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiYoubi_5, "1")) %> />木
            </label>
            <label for="chkTanaorosiYoubi_6">
            <input type="checkbox" id="chkTanaorosiYoubi_6" name="chkTanaorosiYoubi_6" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiYoubi_6, "1")) %> />金
            </label>
            <label for="chkTanaorosiYoubi_7">
            <input type="checkbox" id="chkTanaorosiYoubi_7" name="chkTanaorosiYoubi_7" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiYoubi_7, "1")) %> />土
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            棚卸日表示区分
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiDispKubunMethod" class="left">
            <label for="intTanaorosiDispKubunMethod_<% cwStr(G_CON_TANAOROSI_NOTDISP_VALUE) %>">
                <input type="radio" name="intTanaorosiDispKubunMethod"
                 id="intTanaorosiDispKubunMethod_<% cwStr(G_CON_TANAOROSI_NOTDISP_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_NOTDISP_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiDispKubunMethod, G_CON_TANAOROSI_NOTDISP_VALUE)) %>
                 />表示しない
            </label>
            <label for="intTanaorosiDispKubunMethod_<% cwStr(G_CON_TANAOROSI_DISP_VALUE) %>">
                <input type="radio" name="intTanaorosiDispKubunMethod"
                 id="intTanaorosiDispKubunMethod_<% cwStr(G_CON_TANAOROSI_DISP_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_DISP_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiDispKubunMethod, G_CON_TANAOROSI_DISP_VALUE)) %>
                 />表示する
            </label>(
            </div>
            <div id="idTanaorosiDispRecentKubunMethod" class="left">
            <label for="intTanaorosiDispRecentKubunMethod_<% cwStr(G_CON_TANAOROSI_DISP_ZENJITU_VALUE) %>">
                <input type="radio" name="intTanaorosiDispRecentKubunMethod"
                 id="intTanaorosiDispRecentKubunMethod_<% cwStr(G_CON_TANAOROSI_DISP_ZENJITU_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_DISP_ZENJITU_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiDispRecentKubunMethod, G_CON_TANAOROSI_DISP_ZENJITU_VALUE)) %>
                 />前日以前の直近
            </label>
            <label for="intTanaorosiDispRecentKubunMethod_<% cwStr(G_CON_TANAOROSI_DISP_TOJITU_VALUE) %>">
                <input type="radio" name="intTanaorosiDispRecentKubunMethod"
                 id="intTanaorosiDispRecentKubunMethod_<% cwStr(G_CON_TANAOROSI_DISP_TOJITU_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_DISP_TOJITU_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiDispRecentKubunMethod, G_CON_TANAOROSI_DISP_TOJITU_VALUE)) %>
                 />当日を含む直近
            </label>)
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            棚卸使用単位
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiUseUnitMethod" class="left">
            <label for="chkTanaorosiUseUnit_1">
            <input type="checkbox" id="chkTanaorosiUseUnit_1" name="chkTanaorosiUseUnit_1" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiUseUnit_1, "1")) %> />単価単位(
            </label>
            </div>
            <div id="idTanaorosiUseUnitMethod11" class="left">
            <label for="chkTanaorosiUseUnit_11">
            <input type="checkbox" id="chkTanaorosiUseUnit_11" name="chkTanaorosiUseUnit_11" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiUseUnit_11, "1")) %> />棚卸単位優先)
            </label>
            </div>
            <label for="chkTanaorosiUseUnit_2">
            <input type="checkbox" id="chkTanaorosiUseUnit_2" name="chkTanaorosiUseUnit_2" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiUseUnit_2, "1")) %> />発注単位
            </label>
            <label for="chkTanaorosiUseUnit_3">
            <input type="checkbox" id="chkTanaorosiUseUnit_3" name="chkTanaorosiUseUnit_3" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiUseUnit_3, "1")) %> />棚卸単位
            </label>
            <label for="chkTanaorosiUseUnit_4">
            <input type="checkbox" id="chkTanaorosiUseUnit_4" name="chkTanaorosiUseUnit_4" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintChkTanaorosiUseUnit_4, "1")) %> />調理単位
            </label>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            実績データ表示区分
        </td>
        <td class="cell_field" colspan="1">
            <div id="idJissekiDispKubunMethod" class="left">
            <label for="chkJissekiDispKubun_1">
            <input type="checkbox" id="chkJissekiDispKubun_1" name="chkJissekiDispKubun_1" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintchkJissekiDispKubun_1, "1")) %> />理論在庫を表示する
            </label>
            <label for="chkJissekiDispKubun_2">
            <input type="checkbox" id="chkJissekiDispKubun_2" name="chkJissekiDispKubun_2" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintchkJissekiDispKubun_2, "1")) %> />前回棚卸数を表示する
            </label>
            <label for="chkJissekiDispKubun_3">
            <input type="checkbox" id="chkJissekiDispKubun_3" name="chkJissekiDispKubun_3" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintchkJissekiDispKubun_3, "1")) %> />入庫数を表示する
            </label>
            <label for="chkJissekiDispKubun_4">
            <input type="checkbox" id="chkJissekiDispKubun_4" name="chkJissekiDispKubun_4" value="1" class="blnDeleteFlg"
             <% cwStr(cfCompareToChecked(apintchkJissekiDispKubun_4, "1")) %> />出庫数を表示する
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2" rowspan="2">
            棚卸入力必須食材条件
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiRequiredSyokuzaiMethod" class="left">
            <label for="intTanaorosiRequiredSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_REQUIRED_NOTSHITEI_VALUE) %>">
                <input type="radio" name="intTanaorosiRequiredSyokuzaiMethod"
                 id="intTanaorosiRequiredSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_REQUIRED_NOTSHITEI_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_REQUIRED_NOTSHITEI_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiRequiredSyokuzaiMethod, G_CON_TANAOROSI_REQUIRED_NOTSHITEI_VALUE)) %>
                 />指定しない
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiRequiredSyokuzaiMethod" class="left">
            <label for="intTanaorosiRequiredSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_REQUIRED_SHITEI_VALUE) %>">
                <input type="radio" name="intTanaorosiRequiredSyokuzaiMethod"
                 id="intTanaorosiRequiredSyokuzaiMethod_<% cwStr(G_CON_TANAOROSI_REQUIRED_SHITEI_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_REQUIRED_SHITEI_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiRequiredSyokuzaiMethod, G_CON_TANAOROSI_REQUIRED_SHITEI_VALUE)) %>
                 />指定する（前回棚卸数>0 または 入庫数有りの食材）
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2" rowspan="2">
            棚卸入力数妥当性ﾁｪｯｸ機能
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiNumValidChkMethod" class="left">
            <label for="intTanaorosiNumValidChkMethod_<% cwStr(G_CON_TANAOROSI_VALIDCHK_NOTUSE_VALUE) %>">
                <input type="radio" name="intTanaorosiNumValidChkMethod"
                 id="intTanaorosiNumValidChkMethod_<% cwStr(G_CON_TANAOROSI_VALIDCHK_NOTUSE_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_VALIDCHK_NOTUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiNumValidChkMethod, G_CON_TANAOROSI_VALIDCHK_NOTUSE_VALUE)) %>
                 />使用しない
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_field" colspan="1">
            <div id="idTanaorosiNumValidChkMethod" class="left">
            <label for="intTanaorosiNumValidChkMethod_<% cwStr(G_CON_TANAOROSI_VALIDCHK_USE_VALUE) %>">
                <input type="radio" name="intTanaorosiNumValidChkMethod"
                 id="intTanaorosiNumValidChkMethod_<% cwStr(G_CON_TANAOROSI_VALIDCHK_USE_VALUE) %>"
                 value="<% cwStr(G_CON_TANAOROSI_VALIDCHK_USE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTanaorosiNumValidChkMethod, G_CON_TANAOROSI_VALIDCHK_USE_VALUE)) %>
                 />使用する（前回棚卸数+入出庫数 < 棚卸入力数の食材）
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            店舗での半製品棚卸入力制御
        </td>
        <td class="cell_field" colspan="1">
            <div id="idTenpoHanseihinControl" class="left">
            <label for="intTenpoHanseihinControl_<% cwStr(G_CON_TENPO_HANSEIHIN_CONTROL_NOTUSE_VALUE) %>">
                <input type="radio" name="intTenpoHanseihinControl"
                 id="intTenpoHanseihinControl_<% cwStr(G_CON_TENPO_HANSEIHIN_CONTROL_NOTUSE_VALUE) %>"
                 value="<% cwStr(G_CON_TENPO_HANSEIHIN_CONTROL_NOTUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTenpoHanseihinControl, G_CON_TENPO_HANSEIHIN_CONTROL_NOTUSE_VALUE)) %>
                 />使用しない
            </label>
            <label for="intTenpoHanseihinControl_<% cwStr(G_CON_TENPO_HANSEIHIN_CONTROL_USE_VALUE) %>">
                <input type="radio" name="intTenpoHanseihinControl"
                 id="intTenpoHanseihinControl_<% cwStr(G_CON_TENPO_HANSEIHIN_CONTROL_USE_VALUE) %>"
                 value="<% cwStr(G_CON_TENPO_HANSEIHIN_CONTROL_USE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintTenpoHanseihinControl, G_CON_TENPO_HANSEIHIN_CONTROL_USE_VALUE)) %>
                 />使用する
            </label>
            </div>
        </td>
    </tr>
        
    <%If apintBikoJudge = G_CON_BIKO_DISP_VALUE Then%>
        <tr>
            <td class="cell_header" colspan="2">
                備考
            </td>
            <td class="cell_field" colspan="1">
                <div id="idBikoDispMethod" class="left">
                <label for="intBikoDispMethod_<% cwStr(G_CON_BIKO_NOTDISP_VALUE) %>">
                    <input type="radio" name="intBikoDispMethod"
                     id="intBikoDispMethod_<% cwStr(G_CON_BIKO_NOTDISP_VALUE) %>"
                     value="<% cwStr(G_CON_BIKO_NOTDISP_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintBikoDispMethod, G_CON_BIKO_NOTDISP_VALUE)) %>
                     />表示しない
                </label>
                <label for="intBikoDispMethod_<% cwStr(G_CON_BIKO_DISP_VALUE) %>">
                    <input type="radio" name="intBikoDispMethod"
                     id="intBikoDispMethod_<% cwStr(G_CON_BIKO_DISP_VALUE) %>"
                     value="<% cwStr(G_CON_BIKO_DISP_VALUE) %>"
                     <% cwStr(cfCompareToChecked(apintBikoDispMethod, G_CON_BIKO_DISP_VALUE)) %>
                     />表示する
                </label>
                </div>
            </td>
        </tr>
    <%Else%>
		<input type="hidden" id="intBikoDispMethod" name="intBikoDispMethod" value="<%= apintBikoDispMethod%>">
    <%End If%>

    <tr>
        <td class="cell_header cell_center" colspan="3">
            その他設定項目
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            配送部門発注の自動振替機能
        </td>
        <td class="cell_field" colspan="1">
            <div id="idHaisoAutoFurikaeMethod" class="left">
            <label for="intHaisoAutoFurikaeMethod_<% cwStr(G_CON_HAISOFURIKAE_NOTUSE_VALUE) %>">
                <input type="radio" name="intHaisoAutoFurikaeMethod"
                 id="intHaisoAutoFurikaeMethod_<% cwStr(G_CON_HAISOFURIKAE_NOTUSE_VALUE) %>"
                 value="<% cwStr(G_CON_HAISOFURIKAE_NOTUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintHaisoAutoFurikaeMethod, G_CON_HAISOFURIKAE_NOTUSE_VALUE)) %>
                 />使用しない
            </label>
            <label for="intHaisoAutoFurikaeMethod_<% cwStr(G_CON_HAISOFURIKAE_USE_VALUE) %>">
                <input type="radio" name="intHaisoAutoFurikaeMethod"
                 id="intHaisoAutoFurikaeMethod_<% cwStr(G_CON_HAISOFURIKAE_USE_VALUE) %>"
                 value="<% cwStr(G_CON_HAISOFURIKAE_USE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintHaisoAutoFurikaeMethod, G_CON_HAISOFURIKAE_USE_VALUE)) %>
                 />使用する
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            配送部門の振替店舗制御機能
        </td>
        <td class="cell_field" colspan="1">
            <div id="idHaisoFurikaeTenpoControlMethod" class="left">
            <label for="intHaisoFurikaeTenpoControlMethod_<% cwStr(G_CON_HAISOFURIKAE_TENPOCONTROL_NOTUSE_VALUE) %>">
                <input type="radio" name="intHaisoFurikaeTenpoControlMethod"
                 id="intHaisoFurikaeTenpoControlMethod_<% cwStr(G_CON_HAISOFURIKAE_TENPOCONTROL_NOTUSE_VALUE) %>"
                 value="<% cwStr(G_CON_HAISOFURIKAE_TENPOCONTROL_NOTUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintHaisoFurikaeTenpoControlMethod, G_CON_HAISOFURIKAE_TENPOCONTROL_NOTUSE_VALUE)) %>
                 />使用しない
            </label>
            <label for="intHaisoFurikaeTenpoControlMethod_<% cwStr(G_CON_HAISOFURIKAE_TENPOCONTROL_USE_VALUE) %>">
                <input type="radio" name="intHaisoFurikaeTenpoControlMethod"
                 id="intHaisoFurikaeTenpoControlMethod_<% cwStr(G_CON_HAISOFURIKAE_TENPOCONTROL_USE_VALUE) %>"
                 value="<% cwStr(G_CON_HAISOFURIKAE_TENPOCONTROL_USE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintHaisoFurikaeTenpoControlMethod, G_CON_HAISOFURIKAE_TENPOCONTROL_USE_VALUE)) %>
                 />使用する
            </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="2">
            配送部門の振替食材制御機能
        </td>
        <td class="cell_field" colspan="1">
            <div id="idHaisoFurikaeShokuzaiControlMethod" class="left">
            <label for="intHaisoFurikaeShokuzaiControlMethod_<% cwStr(G_CON_HAISOFURIKAE_SYOKUZAICONTROL_NOTUSE_VALUE) %>">
                <input type="radio" name="intHaisoFurikaeShokuzaiControlMethod"
                 id="intHaisoFurikaeShokuzaiControlMethod_<% cwStr(G_CON_HAISOFURIKAE_SYOKUZAICONTROL_NOTUSE_VALUE) %>"
                 value="<% cwStr(G_CON_HAISOFURIKAE_SYOKUZAICONTROL_NOTUSE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintHaisoFurikaeShokuzaiControlMethod, G_CON_HAISOFURIKAE_SYOKUZAICONTROL_NOTUSE_VALUE)) %>
                 />使用しない
            </label>
            <label for="intHaisoFurikaeShokuzaiControlMethod_<% cwStr(G_CON_HAISOFURIKAE_SYOKUZAICONTROL_USE_VALUE) %>">
                <input type="radio" name="intHaisoFurikaeShokuzaiControlMethod"
                 id="intHaisoFurikaeShokuzaiControlMethod_<% cwStr(G_CON_HAISOFURIKAE_SYOKUZAICONTROL_USE_VALUE) %>"
                 value="<% cwStr(G_CON_HAISOFURIKAE_SYOKUZAICONTROL_USE_VALUE) %>"
                 <% cwStr(cfCompareToChecked(apintHaisoFurikaeShokuzaiControlMethod, G_CON_HAISOFURIKAE_SYOKUZAICONTROL_USE_VALUE)) %>
                 />使用する
            </label>
            </div>
        </td>
    </tr>
    </table>

    <p class="forMessage">
        ※棚卸入力は、「その日の営業終了後の在庫」を登録していただく機能のため、後日棚卸入力済みの日に対して入出庫があっても、理論在庫は変更されません。
    </p>

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(apintFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(apintTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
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
End Sub
%>
