<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Kensaku()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<!--HTML本文開始-->
<div id="divKensaku" class="divKensakuFrame" style="height:auto;width:900px;">
<form name="frmKensaku" id="frmKensaku" action="../tarc10/default.asp" target="_self"
      method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
<table style="width:900px;">
    <tr><td>
	<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<tr>
    <!-- 対象期間(年度/月度/日) -->
		<td style="width:114px;" class="common_search_cell_header" rowspan="4">対象期間</td>
    <!-- 検索条件 -->
		<td style="width:350px;" class="cell_field">
<%
            If apintJyoken = "" Then 
	            Call csDateJyokenHtml(3)
            Else
	            Call csDateJyokenHtml(CLng(apintJyoken))
            End if
%>
        </td>
<%If Not apblnIsTenpo Then%>
    <!-- 出力区分 -->
	    <td class="common_search_cell_header" style="width:103px;">出力区分</td>
	    <td class="cell_field">
		    <input type="radio" value="<% cwStr(P_CON_CHIKU) %>"  name="rdoShuturyokuKbn" id="rdoShuturyokuKbn_<% cwStr(P_CON_CHIKU) %>"  onclick="asKbnChange(<% cwStr(P_CON_CHIKU) %>)" checked>
		    <label for="rdoShuturyokuKbn_<% cwStr(P_CON_CHIKU) %>">地区別</label>
		    <input type="radio" value="<% cwStr(P_CON_GYOTAI) %>" name="rdoShuturyokuKbn" id="rdoShuturyokuKbn_<% cwStr(P_CON_GYOTAI) %>" onclick="asKbnChange(<% cwStr(P_CON_GYOTAI) %>)">
		    <label for="rdoShuturyokuKbn_<% cwStr(P_CON_GYOTAI) %>">業態別</label>
		    <input type="radio" value="<% cwStr(P_CON_TENPO) %>"  name="rdoShuturyokuKbn" id="rdoShuturyokuKbn_<% cwStr(P_CON_TENPO) %>"  onclick="asKbnChange(<% cwStr(P_CON_TENPO) %>)">
		    <label for="rdoShuturyokuKbn_<% cwStr(P_CON_TENPO) %>">店舗別</label>
		</td>
<%End If%>
    </tr>
    <tr>
    <!-- 対象期間(単日/範囲) -->
		<td class="cell_field">
<%
            If apintKikan = "" Then
	            Call csDateKikanHtml(2) 
            Else
	            Call csDateKikanHtml(CLng(apintKikan))
            End If 
%>
        </td>
<%If Not apblnIsTenpo Then%>
    <!-- 区分によって切替ｴﾘｱ(地区/業態/店舗) -->
	    <td rowspan="5" colspan="2" class="cell_nomargin cell_nopadding cell_field cell_noborder">
	        <% Call asMakeSearchJyokenHTML %>
	    </td>
<%End If%>
	</tr>
    <tr>
    <!-- 対象期間(日付FROM) -->
	    <td class="cell_field" <%If apblnIsTenpo Then%> style="width:761px" <%End If%>>
		    <%Call csDateFromHtml(apstrFromNenY, apstrFromGetuY, apstrFromGetuM, _
								  apstrFromYear, apstrFromMonth, apstrFromDay, _
								  apstrMaxFromYear, apstrMinFromYear, 10, 100, "対象From")%>
		</td>
	</tr>
    <tr>
    <!-- 対象期間(日付TO) -->
	    <td class="cell_field">
		    <%Call csDateToHtml(apstrToNenY, apstrToGetuY, apstrToGetuM, _
								apstrToYear, apstrToMonth, apstrToDay, _
								apstrMaxFromYear, apstrMinFromYear, 10, 100, "対象To")%>
		</td>
	</tr>
    <tr>
    <!-- 出力ﾊﾟﾀｰﾝ -->
        <td class="common_search_cell_header" rowspan="2" style="width:114px;">出力パターン</td>
        <td class="cell_field">
	        <input type="radio" value="<% cwStr(P_CON_JIKANTAI_BETU) %>" name="rdoShuturyokuPattern" id="rdoShuturyokuPattern_<% cwStr(P_CON_JIKANTAI_BETU) %>" onclick='asPatternChange(<% cwStr(P_CON_JIKANTAI_BETU) %>)' checked>
	        <label for="rdoShuturyokuPattern_<% cwStr(P_CON_JIKANTAI_BETU) %>">時間帯別</label>
	        <input type="radio" value="<% cwStr(P_CON_JIKAN_BETU) %>"    name="rdoShuturyokuPattern" id="rdoShuturyokuPattern_<% cwStr(P_CON_JIKAN_BETU) %>"    onclick='asPatternChange(<% cwStr(P_CON_JIKAN_BETU) %>)'>
	        <label for="rdoShuturyokuPattern_<% cwStr(P_CON_JIKAN_BETU) %>">時間別</label>
	        <input type="radio" value="<% cwStr(P_CON_KYAKUSOU_BETU) %>" name="rdoShuturyokuPattern" id="rdoShuturyokuPattern_<% cwStr(P_CON_KYAKUSOU_BETU) %>" onclick='asPatternChange(<% cwStr(P_CON_KYAKUSOU_BETU) %>)'>
	        <label for="rdoShuturyokuPattern_<% cwStr(P_CON_KYAKUSOU_BETU) %>">客層別</label>
	        <input type="radio" value="<% cwStr(P_CON_KOUMOKU_BETU) %>"  name="rdoShuturyokuPattern" id="rdoShuturyokuPattern_<% cwStr(P_CON_KOUMOKU_BETU) %>"  onclick='asPatternChange(<% cwStr(P_CON_KOUMOKU_BETU) %>)'>
	        <label for="rdoShuturyokuPattern_<% cwStr(P_CON_KOUMOKU_BETU) %>">カテゴリ別</label>
        </td>
    </tr>
    <tr>
    <td class="cell_field">
    <!-- 時間帯別指定 -->
	    <div id="divJikantaiKigyo" style="display:none;">
            <select id="idTimezoneSelectorKigyo" name="selTimeNm" class="sel_100per" style="width:300px;"></select>
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyo_InitValue"     value="0">
            <%If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then%>
                <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyo_FlagNoSelect"  value="2">
            <%Else%>
                <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyo_FlagNoSelect"  value="1">
            <%End If%>
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TIME_ZONE) %>">
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyo_ValueType"     value="<% cwStr(G_CON_TIME_ZONE_SELECT_VALUE_TYPE_KIGYO_TIME_ZONE) %>">
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyo_IdKigyoSelect" value="idKigyoSelector">
	    </div>
        <div id="divJikantaiKigyoGyotai" style="display:none;">
            <select id="idTimezoneSelectorKigyoGyotai" class="sel_100per" style="width:300px;"></select>
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyoGyotai_InitValue"     value="0">
            <%If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then%>
                <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyoGyotai_FlagNoSelect"  value="2">
            <%Else%>
                <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyoGyotai_FlagNoSelect"  value="1">
            <%End If%>
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyoGyotai_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TIME_ZONE) %>">
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyoGyotai_ValueType"     value="<% cwStr(G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE) %>">
            <input type="hidden" aspitignore="true" id="idTimezoneSelectorKigyoGyotai_IdKigyoSelect" value="idKigyoSelector">
        </div>
    <!-- 時間別指定 -->
	    <div id="divJikan" style="display:none;">
            <%Call asCreateHtml_JikanSelect()%>
	    </div>
    <!-- 客層別指定 -->
	    <div id="divKyakusou" style="display:none;">
            <%Call asCreateHtml_KyakusouSelect()%>
	    </div>
    <!-- カテゴリ別指定 -->
	    <div id="divKoumoku" style="display:none;">
	        <select id="idKoumokuSelector" name="divKoumoku" class="sel_100per" style="width:300px;">
                <option value="<% cwStr(P_CON_KOUMOKU_EVERY) %>" selected>全てのカテゴリ</option>
                <option value="<% cwStr(P_CON_KOUMOKU_KUMISUU) %>">組数</option>
                <option value="<% cwStr(P_CON_KOUMOKU_KYAKUSUU) %>">客数</option>
                <option value="<% cwStr(P_CON_KOUMOKU_KINGAKU) %>">金額</option>
	        </select>
	    </div>
    </td>
    </tr>
    <tr>
    <!-- 出力順 -->
		<td class="common_search_cell_header" style="width:114px;">出力順</td>
		<td class="cell_field">
		    <input type="radio" value="<% cwStr(P_CON_CODE_JUN) %>" name="rdoShuturyokuJun" id="rdoShuturyokuJun_<% cwStr(P_CON_CODE_JUN) %>" checked>
		    <label for="rdoShuturyokuJun_<% cwStr(P_CON_CODE_JUN) %>" id="idShuturyokuJun_Code">コード順</label>
            <span id="idShuturyokuJun"> 
		        <input type="radio" value="<% cwStr(P_CON_KUMISUU_JUN) %>"  name="rdoShuturyokuJun" id="rdoShuturyokuJun_<% cwStr(P_CON_KUMISUU_JUN) %>">
		        <label for="rdoShuturyokuJun_<% cwStr(P_CON_KUMISUU_JUN) %>">組数順</label>
		        <input type="radio" value="<% cwStr(P_CON_KYAKUSUU_JUN) %>" name="rdoShuturyokuJun" id="rdoShuturyokuJun_<% cwStr(P_CON_KYAKUSUU_JUN) %>">
		        <label for="rdoShuturyokuJun_<% cwStr(P_CON_KYAKUSUU_JUN) %>">客数順</label>
		        <input type="radio" value="<% cwStr(P_CON_KINGAKU_JUN) %>"  name="rdoShuturyokuJun" id="rdoShuturyokuJun_<% cwStr(P_CON_KINGAKU_JUN) %>">
		        <label for="rdoShuturyokuJun_<% cwStr(P_CON_KINGAKU_JUN) %>">金額順</label>
            </span>
		</td>
<%If Not apblnIsTenpo Then%>
    <!-- 出力内容 -->
		<td class="common_search_cell_header">出力内容</td>
		<td class="cell_field">
		    <input type="radio" value="<% cwStr(P_CON_MEISAI) %>"        name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI) %>" checked>
		    <label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI) %>">店舗明細</label> 
		    <input type="radio" value="<% cwStr(P_CON_GOUKEI) %>"        name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_GOUKEI) %>" >
		    <label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_GOUKEI) %>" id="idShuturyokuNaiyou_Goukei">合計のみ</label>
		    <input type="radio" value="<% cwStr(P_CON_MEISAI_GOUKEI) %>" name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI_GOUKEI) %>">
		    <label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI_GOUKEI) %>" id="idShuturyokuNaiyou_MeisaiGoukei">店舗明細＋総合計</label>
		</td>
<%End If%>
	</tr>
    <tr id="idKyakusuuShuturyokuTani">
    <!-- 組数・客数出力単位 -->
        <td class="common_search_cell_header">組数・客数出力単位</td>
	    <td class="cell_field" colspan="3">
		    <input type="radio" value="<% cwStr(P_CON_KYAKUSUU_TANI_1) %>"    name="rdoKyakusuuShuturyokuTani" id="rdoKyakusuuShuturyokuTani_<% cwStr(P_CON_KYAKUSUU_TANI_1) %>" checked>
		    <label for="rdoKyakusuuShuturyokuTani_<% cwStr(P_CON_KYAKUSUU_TANI_1) %>">1/1単位</label> 
		    <input type="radio" value="<% cwStr(P_CON_KYAKUSUU_TANI_1000) %>" name="rdoKyakusuuShuturyokuTani" id="rdoKyakusuuShuturyokuTani_<% cwStr(P_CON_KYAKUSUU_TANI_1000) %>">
		    <label for="rdoKyakusuuShuturyokuTani_<% cwStr(P_CON_KYAKUSUU_TANI_1000) %>">1/1000単位</label>
            <label>　　　※端数切り上げ</label>
	    </td>
    </tr>
    <tr id="idKingakuShuturyokuTani">
    <!-- 金額出力単位 -->
        <td class="common_search_cell_header">金額出力単位</td>
	    <td class="cell_field" colspan="3">
		    <input type="radio" value="<% cwStr(P_CON_KINGAKU_TANI_1) %>"    name="rdoKingakuShuturyokuTani" id="rdoKingakuShuturyokuTani_<% cwStr(P_CON_KINGAKU_TANI_1) %>">
		    <label for="rdoKingakuShuturyokuTani_<% cwStr(P_CON_KINGAKU_TANI_1) %>">一円単位</label> 
		    <input type="radio" value="<% cwStr(P_CON_KINGAKU_TANI_1000) %>" name="rdoKingakuShuturyokuTani" id="rdoKingakuShuturyokuTani_<% cwStr(P_CON_KINGAKU_TANI_1000) %>" checked>
		    <label for="rdoKingakuShuturyokuTani_<% cwStr(P_CON_KINGAKU_TANI_1000) %>">千円単位</label>
		    <input type="radio" value="<% cwStr(P_CON_KINGAKU_TANI_100) %>"  name="rdoKingakuShuturyokuTani" id="rdoKingakuShuturyokuTani_<% cwStr(P_CON_KINGAKU_TANI_100) %>">
		    <label for="rdoKingakuShuturyokuTani_<% cwStr(P_CON_KINGAKU_TANI_100) %>">百万円単位</label>
            <label>　　　※端数切り上げ</label>
	    </td>
    </tr>
    </table>
  </td></tr>
  <tr>
  <td>
<%If apReferLimitNendoGatsudo.LimitText <> "" Or apReferLimitDate.LimitText <> "" Then%>
    <%If Trim(Session("ComType")) <> CON_ASPIT Then%>
        <!-- 参照期間 -->
        <div id="divSanshou">
            <%Call asCreateHtml_ReferLimitDate()%>
        </div>
    <%End If%>
<%End If%>
    <!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" name="imgReset" class="img_right img_button" alt="入力リセット" title="入力リセット"/>
		</td></tr>
	</table>
  </td></tr>
  </table>
  <input type="hidden" name="hidSentakuKbn" value="1">

    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="lngKessanMonth"                    value="<% cwStr(Right("00" & aplngKessanMonth,2)) %>" />
    <input type="hidden" id="lngKessanDay"                      value="<% cwStr(Right("00" & aplngKessanDay,2)) %>" />
    <input type="hidden" id="lngNendoFlg"                       value="<% cwStr(aplngNendoFlg) %>" />
    <input type="hidden" id="lngGatsudoFlg"                     value="<% cwStr(aplngGatsudoFlg) %>" />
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
    <!-- 対象期間ｾﾚｸﾄﾎﾞｯｸｽ初期値用 -->
	<!-- FROM初期値 -->
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<% cwStr(apstrMaxFromYear) %>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<% cwStr(apstrMinFromYear) %>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<% cwStr(CLng(Left(apstrDefDate, 4))) %>">	
	<input type="hidden" id="idTaCommon_MaxYear_Day_From"     value="<% cwStr(CLng(Left(apstrDefDate, 4))) %>">	
	<!-- TO初期値 -->
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"     value="<% cwStr(apstrMaxFromYear) %>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_To"     value="<% cwStr(apstrMinFromYear) %>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To"   value="<% cwStr(CLng(Left(apstrDefDate, 4))) %>">	
	<input type="hidden" id="idTaCommon_MaxYear_Day_To"       value="<% cwStr(CLng(Left(apstrDefDate, 4))) %>">	
    <%If apReferLimitNendoGatsudo.LimitGatsudo = "" Then%>
        <input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<% cwStr(CLng(Left(apstrGatsudo,4))-URIAGE_YEARRANGE_PREV) %>">
        <input type="hidden" id="idTaCommon_MinYear_Gatsudo_To"   value="<% cwStr(CLng(Left(apstrGatsudo,4))-URIAGE_YEARRANGE_PREV) %>">
    <%Else%>
        <input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<% cwStr(CLng(Left(apReferLimitNendoGatsudo.LimitGatsudo,4))) %>">
        <input type="hidden" id="idTaCommon_MinYear_Gatsudo_To"   value="<% cwStr(CLng(Left(apReferLimitNendoGatsudo.LimitGatsudo,4))) %>">
    <%End If%>
    <%If apReferLimitDate.LimitDate = "" Then%>
        <input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<% cwStr(CLng(Left(apstrDefDate,4))-URIAGE_YEARRANGE_PREV) %>">
        <input type="hidden" id="idTaCommon_MinYear_Day_To"       value="<% cwStr(CLng(Left(apstrDefDate,4))-URIAGE_YEARRANGE_PREV) %>">
    <%Else%>
        <input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<% cwStr(CLng(Left(apReferLimitDate.LimitDate,4))) %>">
        <input type="hidden" id="idTaCommon_MinYear_Day_To"       value="<% cwStr(CLng(Left(apReferLimitDate.LimitDate,4))) %>">
    <%End If%>
    <!-- 参照期間チェックフラグ -->
    <%If apReferLimitNendoGatsudo.LimitText = "" And apReferLimitDate.LimitText = "" Then%>
        <input type="hidden" id="idSanshoChkFlg" value="False">
    <%Else%>
        <input type="hidden" id="idSanshoChkFlg" value="True">
    <%End If%>
</form>
</div>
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
<div id="divMeisai" style="height:auto;"></div>
<%
'--------------------------------------------------
' 帳票表示部
'--------------------------------------------------
%>
<div id="divReport" style="height:auto;"></div>
<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not apblnIsTenpo Then
    '地区検索レイヤー用
    Call csCreateChikuSearchLayerHtml_Param(True)
    '業態検索レイヤー用
    Call csCreateGyotaiSearchLayerHtml_Param(True)
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If

End Sub

Sub asMakeSearchJyokenHTML()
'************************************************************************************
'*  関数名　　  : Sub asMakeSearchJyokenHTML() 
'*  機能概要　  : HTML文作成(地区/業態/店舗部分)
'*  引数　　　  : 無し
'*  備考　　　  :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
Dim xColTitle
Dim xMultipleSize
Dim xMultipleSizeTenpo
Dim xTblHeight
Dim xColHeight
	
	xColTitle = "企業名(R)"
	If aplngFcMode = G_CON_FC_MODE_SER Then
		xColTitle = "企業名(E)"
	End If
	
	If aplngFcMode = G_CON_FC_MODE_NORMAL or aplngFcMode = G_CON_FC_MODE_SVR then
		xTblHeight = "140px"
		xColHeight = "84px"
		xMultipleSize = 9
		xMultipleSizeTenpo = 9
	Else
		xTblHeight = "110px"
		xColHeight = "56px"
		xMultipleSize = 7
		xMultipleSizeTenpo = 7
	End If
	
%>
<!-- 企業名(ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ時のみ) -->
<%  If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
	  <table style="width:100%;height:28px;">
	    <tr>
	      <td style="width:102px;" class="common_search_cell_header">
              <%cwStr(xColTitle)%>
              <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
	      </td>
	      <td class="cell_field">
	        <select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
            <input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect" value="1">
            <input type="hidden" aspitignore="true" id="idKigyoSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
	      </td>
	    </tr>
	  </table>
<%  End If %>
<!-- 地区名 -->
<div id="divChiku" style="display:none;"> 
<table style="width:100%;height:<%cwStr(xTblHeight)%>;">
	<tr>
        <td style="width:102px;" class="cell_header_search ChikuSearchAreaOpenerSecond">
            地区名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
            <input type="hidden" class="Id_SelectBox" value="idChikuSelector" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="idChikuSelector" name="selChikuList" class="sel_100per" multiple size="<%cwStr(xMultipleSize)%>"></select>
            <input type="hidden" aspitignore="true" id="idChikuSelector_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="idChikuSelector_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="idChikuSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU) %>">
            <input type="hidden" aspitignore="true" id="idChikuSelector_ValueType"     value="<% cwStr(G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU) %>">
            <input type="hidden" aspitignore="true" id="idChikuSelector_IdKigyoSelect" value="idKigyoSelector">
        </td>
	</tr>
</table>
</div>
<!-- 業態名 -->
<div id="divGyotai" style="display:none;"> 
<table style="width:100%;height:<%cwStr(xTblHeight)%>;">
    <tr>
        <td style="width:102px;" class="cell_header_search GyotaiSearchAreaOpenerSecond">
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
            <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field">
            <select id="idGyotaiSelector" name="selGyotaiList" class="sel_100per" multiple size="<%cwStr(xMultipleSize)%>"></select>
            <input type="hidden" aspitignore="true" id="idGyotaiSelector_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="idGyotaiSelector_FlagNoSelect"  value="1">
            <input type="hidden" aspitignore="true" id="idGyotaiSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
            <input type="hidden" aspitignore="true" id="idGyotaiSelector_ValueType"     value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI) %>">
            <input type="hidden" aspitignore="true" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">
        </td>
    </tr>
</table>
</div>
<!-- 店舗名称 -->
<div id="divTenpo" style="display:none;"> 
<table style="width:100%;height:<%cwStr(xTblHeight)%>;">
	<tr>
        <td style="width:102px;" class="cell_header_search TenpoSearchAreaOpenerSecond">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
	    <td class="cell_field">
            <select id="idTenpoSelector" name="selTenpoList" class="sel_100per" multiple size="<%cwStr(xMultipleSizeTenpo)%>"></select>
            <input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"      value="0">
            <input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"   value="1">
            <input type="hidden" aspitignore="true" id="idTenpoSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
            <input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"      value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect"  value="idKigyoSelector">
            <input type="hidden" aspitignore="true" id="idTenpoSelector_idGyotaiSelect" value="idGyotaiSelector">
            <input type="hidden" aspitignore="true" id="idTenpoSelector_ThisTenpoKubun" value="0">
	    </td>
	</tr>
</table>
</div>
<% 
End Sub 
%>