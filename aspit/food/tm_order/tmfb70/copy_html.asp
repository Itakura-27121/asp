<!-- copy_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Copy()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy()
'*  機能概要    : 複写登録画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
Dim xIdx
Dim xYobiCnt
Dim xBgColor
Dim xWkCode
Dim xTopFlg
Dim xVisible

'--------------------------------------------------
' ステップ画像表示部
'--------------------------------------------------
%>
<div id="divStepImg" style="height:auto; width:850px;">
	<!--ステップ画像-->
	<TABLE width="800px"style="margin-top:10px">
		<TR>
			<TD class=" cell_left">
			    <IMG name="imgStep1" alt="ステップ１" src="<%=G_CON_IMG_ICON_COPY_STEP1_ON %>">
			    <IMG name="imgStep2" alt="ステップ２" src="<%=G_CON_IMG_ICON_COPY_STEP2_OFF %>">
			    <IMG name="imgStep3" alt="ステップ３" src="<%=G_CON_IMG_ICON_COPY_STEP3_OFF %>">
			</TD>
			<TD class=" cell_right">
			    <IMG class="img_button" name="imgReturnStep" alt="前のステップへ戻る" src="<%=G_CON_IMG_BTN_STEP_PREV %>">
			</TD>
	    </TR>
	</TABLE>
	<br /><br />
</div>

<%
'--------------------------------------------------
' 複写元
'--------------------------------------------------
%>
<div id="divCopyFrom" style="height:auto; width:1250px;">

    <%'背景色・コードの設定
    Select Case apintCopyFrom_TenpoKbn
    Case P_CON_KBN_KIHON      '基本
        '背景色の設定
        xBgColor = "cell_field_orange"
    Case P_CON_KBN_CHIKU      '地区
        '背景色の設定
        xBgColor = "cell_field_Bisque"
        xWkCode = apintCopyFrom_JChikuCD
    Case else   '店舗
        '背景色・コードの設定
        xBgColor = "cell_field_yellow"
        xWkCode = apintCopyFrom_TenpoCD
    End Select %>
    
    <table width="550px">
    <tr>
        <td>
            <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header" width="200px" align="center">
	                ◆複写元
                </td>
            </tr>
            </table>
        </td>
        <td width="350px">
            <table align="right" style=" height:23px;">
            <tr>
                <td style="width:80px;" align="center">【背景色】</td>
                <td class="cell_field_orange" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:70px;">&nbsp;：基本設定</td>
                <td class="cell_field_Bisque" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:55px;">&nbsp;：地区</td>
                <td class="cell_field_yellow" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:55px;">&nbsp;：店舗</td>
            </tr>
            </table>
        </td>
    </tr>
    </table>
    <br />

    <%If apintCopyFrom_FukushaKbn = P_CON_KENSAKU_HAISO Then%>
    <div id="divCopyFromDetail" class="divKensakuFrame" style="height:auto; width:100%">
    <!-- 配送設定処理 -->
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="7%">
            <col width="14%">
            <col width="6%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="6%">
            <col width="13%">
        </colgroup>

        <!-- ヘッダ部 -->
        <tr>
            <td class="cell_header" align="center">
	            コード
            </td>
            <td class="cell_header" align="center">
                名称
            </td>
            <td class="cell_header" align="center">
                納品曜日
            </td>
            <td class=" cell_header_Sun" align="center">
                日
            </td>
            <td class="cell_header" align="center">
                月
            </td>
            <td class="cell_header" align="center">
                火
            </td>
            <td class="cell_header" align="center">
                水
            </td>
            <td class="cell_header" align="center">
                木
            </td>
            <td class="cell_header" align="center">
                金
            </td>
            <td class="cell_header_Sat" align="center">
	            土
            </td>
	        <td class="cell_header" align="center">
		        ﾋﾟｯｷﾝｸﾞ日
	        </td>
            <td class="cell_header" align="center">
	            その他休日設定
            </td>
        </tr>

        <!-- データ部 -->
        <tr>
            <!-- コード・名称 -->
            <%If apintCopyFrom_TenpoKbn = P_CON_KBN_KIHON Then%>
                <!-- 基本の場合 -->
                <!-- コード・名称 -->
                <td class="cell_field <%=xBgColor %> cell_left" colspan=2>
                    <%=apstrCopyFrom_Name %>
                </td>
            <%Else %>
                <!-- 地区or店舗の場合 -->
                <td class="cell_field <%=xBgColor %> cell_right">
                    <%=xWkCode %>
                </td>
                <td class="cell_field <%=xBgColor %> cell_left">
                    <%=apstrCopyFrom_Name %>
                </td>
            <%End If %>
            
            <!-- 発注日(ヘッダ) -->
            <td class="cell_header cell_center">
                発注日
            </td>

            <!-- 日～土曜(発注日) -->
            <%For xYobiCnt = 0 to 6 %>
                <td class="cell_field <%=xBgColor %> cell_center">
                    <%=afPastDayCast(xYobiCnt, aparrCopyFrom_List(P_CON_COL_COPY_NOHINBI_1 + xYobiCnt, 0), 0) %>
                    <input type="hidden" id="idCopyFromNohinbi_<%=xYobiCnt %>" value="<%=aparrCopyFrom_List(P_CON_COL_L_NOHINBI_1 + xYobiCnt, 0) %>" />
                </td>
            <%Next %>
            <!-- ピッキング日 -->
            <td class="cell_field <%=xBgColor %> cell_center">
                <%=afPastDayCast(0, aparrCopyFrom_List(P_CON_COL_COPY_PICKINGBI, 0), 1) %>
            </td>
            <!-- その他休日設定 -->
            <td class="cell_field <%=xBgColor %> cell_center">
                <%If apintCopyFrom_HolidayListCnt > 0 Then %>
                    <%xTopFlg = True
                    For xIdx = 0 To Ubound(aparrCopyFrom_HolidayList, 2)%>
                        <%=afHoliDayCast(aparrCopyFrom_HolidayList(P_CON_COL_L_HD_WEEK, xIdx), aparrCopyFrom_HolidayList(P_CON_COL_L_HD_YOBI, xIdx), xTopFlg) %>
                        <%xTopFlg = false
                    Next %>
                <%End If %>
            </td>
        </tr>
        </table>
        <!--ﾋﾟｯｷﾝｸﾞ日設定チェック用-->
        <input type="hidden" id="hidPickingKbn_CopyFrom" value="<%=apintPickingExistKbn %>" />
    </div>
    <%Else %>
    <!-- 締時間設定処理 -->
    <div id="divCopyFromDetail" class="divKensakuFrame" style="height:auto; width:87%">
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="9%">
            <col width="19%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
        </colgroup>

	    <!-- ヘッダ部 -->
        <tr>
            <td class="cell_header" align="center">
		        コード
            </td>
            <td class="cell_header" align="center">
	            名称
            </td>
            <td class="cell_header" align="center">
	            発注曜日
            </td>
            <td class=" cell_header_Sun" align="center">
	            日
            </td>
            <td class="cell_header" align="center">
	            月
            </td>
            <td class="cell_header" align="center">
	            火
            </td>
            <td class="cell_header" align="center">
	            水
            </td>
            <td class="cell_header" align="center">
	            木
            </td>
            <td class="cell_header" align="center">
	            金
            </td>
            <td class="cell_header_Sat" align="center">
		        土
            </td>
        </tr>

	    <!-- データ部 -->
        <tr>
            <!-- コード・名称 -->
            <%If apintCopyFrom_TenpoKbn = P_CON_KBN_KIHON Then%>
                <!-- 企業の場合 -->
                <td class="cell_field <%=xBgColor %> cell_left" colspan=2>
                    <%=apstrCopyFrom_Name %>
                </td>
            <%Else %>
                <!-- 地区or店舗の場合 -->
                <td class="cell_field <%=xBgColor %> cell_right">
                    <%=xWkCode %>
                </td>
                <td class="cell_field <%=xBgColor %> cell_left">
                    <%=apstrCopyFrom_Name %>
                </td>
            <%End If %>

            <!-- 発注曜日(ヘッダ) -->
            <td class="cell_header cell_center">
	            発注締時間
            </td>

            <!-- 日～土曜 -->
            <%For xYobiCnt = 0 to 6 %>
                <td class="cell_field <%=xBgColor %> cell_center">
                    <%=afShimejikanCast(aparrCopyFrom_List(P_CON_COL_L_SHIME_DATA_1 + xYobiCnt,0)) %>
                </td>
            <%Next %>
        </tr>
        </table>
    </div>
    <%End If %>
    <br />
</div>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" style="height:auto; width:850px; margin-top:20px;">

    <table width="100%" class="tbl_radius tbl_shadow">
    <colgroup>
	    <col width="200px">
	    <col width="*">
    </colgroup>
    <tr>
        <td class="cell_header" align="center">
	        ◆複写先検索
        </td>
        <td>
			<img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
        </td>
    </tr>
    </table>
    <br />

    <div id="divKensakuDetail" class="divKensakuFrame" style="height:auto; width:850px">
    <form name="frmKensaku" id="idFrmKensaku">
	    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <colgroup>
		    <col width="15%">
		    <col width="*">
	    </colgroup>
	    <!--配送部門名 -->
        <%If apstrWkComType <> CON_TENPO Then
            '※店舗（配送部門）ログイン時は、非表示%>
	        <tr>
		        <td class="cell_header2 nowrap">
			        配送部門名
		        </td>
		        <td class="cell_field" style="padding: 3px;">
			        <select id="idHaisoBumonSelector" name="selHaisoBumon" class="sel_MeisaiTenpo">
			        </select>
			        <input type="hidden" id="idHaisoBumonSelector_InitValue"       value="<% = 0 %>">
			        <input type="hidden" id="idHaisoBumonSelector_FlagNoSelect"    value="0">
			        <input type="hidden" id="idHaisoBumonSelector_ValueType"       value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			        <input type="hidden" id="idHaisoBumonSelector_ThisTenpoKubun"  value="<% = G_CON_TENPO_KBN_HAISOU %>">
		        </td>
	        </tr>
        <%End If %>
	    <!--店舗 -->
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="" />
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idTenpoSelector" name="selTenpo" size="4" multiple style="width:99%;">
			    </select>
			    <input type="hidden" id="idTenpoSelector_InitValue"        value="<% = 0 %>">
			    <input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
			    <input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <input type="hidden" id="idTenpoSelector_ThisTenpoKubun"   value="<% = G_CON_TENPO_KBN_ALL %>">
		    </td>
	    </tr>
	    <!--配送パターン -->
	    <tr>
		    <td class="cell_header2">
			    配送パターン
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idHaisoSelector" name="selHaiso" class="sel_MeisaiTenpo">
                    <option value="0" >基本配送</option>
                    <%If apintHaiso_PatternCnt > 0 Then %>
                        <%For xIdx = 0 to UBound(aparrHaiso_Pattern, 2) %>
                            <option value="<%= aparrHaiso_Pattern(1, xIdx) %>" ><%= aparrHaiso_Pattern(2, xIdx) %></option>
                        <%Next %>
                    <%End If %>
			    </select>
		    </td>
	    </tr>
	    <!--配送設定 -->
	    <tr>
		    <td class="cell_header2">
			    配送設定
		    </td>
		    <td class="cell_field">
			    <input type="radio" name="rdoHaiso" id="rdoHaiso_<%=P_CON_HAISO_SETTEI_ON %>"   value="<%=P_CON_HAISO_SETTEI_ON%>"  checked><label for="rdoHaiso_<%=P_CON_HAISO_SETTEI_ON%>"  >設定</label>
			    <input type="radio" name="rdoHaiso" id="rdoHaiso_<%=P_CON_HAISO_SETTEI_OFF %>"  value="<%=P_CON_HAISO_SETTEI_OFF%>"        ><label for="rdoHaiso_<%=P_CON_HAISO_SETTEI_OFF%>"  >未設定</label>
			    <input type="radio" name="rdoHaiso" id="rdoHaiso_<%=P_CON_HAISO_SETTEI_ALL %>"  value="<%=P_CON_HAISO_SETTEI_ALL%>"        ><label for="rdoHaiso_<%=P_CON_HAISO_SETTEI_ALL%>"  >全て</label>
		    </td>
	    </tr>
	    <!--表示条件 -->
	    <tr>
		    <td class="cell_header2" rowspan="2">
			    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_HyojiJyoken_H')">表示条件</span>
		    </td>
		    <td class="cell_field">
			    <input type="radio" name="rdoKobetu" id="rdoKobetu_<%=P_CON_KOBETU_ONLY%>" value="<%=P_CON_KOBETU_ONLY%>"         ><label for="rdoKobetu_<%=P_CON_KOBETU_ONLY%>">個別設定の登録データのみ表示</label>
			    <input type="radio" name="rdoKobetu" id="rdoKobetu_<%=P_CON_KOBETU_ALL%>"  value="<%=P_CON_KOBETU_ALL%>"  checked ><label for="rdoKobetu_<%=P_CON_KOBETU_ALL%>">全て表示</label><br>
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_field">
			    <input type="radio" name="rdoJyoui" id="rdoJyoui_<%=P_CON_JYOUI_ON%>"   value="<%=P_CON_JYOUI_ON%>"          ><label for="rdoJyoui_<%=P_CON_JYOUI_ON%>">上位の設定情報を表示する（上位設定に準拠する場合）</label>
			    <input type="radio" name="rdoJyoui" id="rdoJyoui_<%=P_CON_JYOUI_OFF%>"  value="<%=P_CON_JYOUI_OFF%>"  checked ><label for="rdoJyoui_<%=P_CON_JYOUI_OFF%>">上位の設定情報を表示しない</label><br>
		    </td>
	    </tr>
	    </table>
    	
	    <table width="100%">
		    <tr>
			    <td>
				    <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			    </td>
		    </tr>
	    </table>

	    <%'共通セレクトボックス・レイヤー用hidden項目 %>
	    <input type="hidden" id="idSelect_Common_Mode"                  name="Select_Common_Mode"               value="<%= apintFcMode %>">
	    <input type="hidden" id="idSelect_Common_LogonKigyoCd"          name="Select_Common_LogonKigyoCd"	    value="<%= aplngLogonKigyoCd %>">
	    <input type="hidden" id="idSelect_Common_LogonUserId"           name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	    <input type="hidden" id="idSelect_Common_TenpoKubun"            name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	    <input type="hidden" id="idSelect_Common_KitenDay"              name="Select_Common_KitenDay"           value="<%= apstrKitenDay %>">
        <input type="hidden" id="hidCopyTuikaHaisoKbn"                  name="CopyTuikaHaisoKbn"                value="<%=apintCopyTuikaHaisoKbn %>" />

    </form>
    </div>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 複写確認部
'--------------------------------------------------
%>
<div id="divConfirm">
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto; width:1250px;">
</div>

<%
'--------------------------------------------------
' 複写先
'--------------------------------------------------
%>
<div id="divCopyTo" style="height:auto; width:1250px;">
    <br />
    <table width="60%" style="margin-left:80px;">
    <colgroup>
        <col width="13%">
        <col width="87%">
    </colgroup>
    <tr>
        <td>
            <img  name="imgArrow" alt="矢印"  src="<% = G_CON_IMG_ICON_ARROW %>">
        </td>
        <td>
            <div class="fontBold">
            ※更新を行うと、「複写元」の設定情報を「複写先」に反映します。<br>
            </div>
            <div class="forMessage">
            複写により、複写先で個別設定済みのデータは複写元の設定で上書きされます。ご注意ください。
            </div>
        </td>
    </tr>
    </table>
    <br />
    <table width="550px">
    <tr>
        <td>
            <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header" width="200px" align="center">
	                ◆複写先
                </td>
            </tr>
            </table>
        </td>
        <td width="350px">
            <table align="right" style=" height:23px;">
            <tr>
                <td style="width:80px;" align="center">【背景色】</td>
                <td class="cell_field_orange" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:70px;">&nbsp;：基本設定</td>
                <td class="cell_field_Bisque" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:55px;">&nbsp;：地区</td>
                <td class="cell_field_yellow" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:55px;">&nbsp;：店舗</td>
            </tr>
            </table>
        </td>
    </tr>
    </table>
    <br />

    <%If apintCopyFrom_FukushaKbn = P_CON_KENSAKU_HAISO Then%>
    <div id="divCopyToDetail" class="divKensakuFrame" style="height:auto; width:100%">
    <!-- 配送設定処理 -->
        <table id="idCopytoTbl" width="100%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="7%">
            <col width="14%">
            <col width="6%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="6%">
            <col width="13%">
        </colgroup>

        <!-- ヘッダ部 -->
        <tr id="trHeader">
            <td class="cell_header" align="center">
    			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Code_H')">コード</span>
            </td>
            <td class="cell_header" align="center">
                名称
            </td>
            <td class="cell_header" align="center">
                納品曜日
            </td>
            <td class=" cell_header_Sun" align="center">
                日
            </td>
            <td class="cell_header" align="center">
                月
            </td>
            <td class="cell_header" align="center">
                火
            </td>
            <td class="cell_header" align="center">
                水
            </td>
            <td class="cell_header" align="center">
                木
            </td>
            <td class="cell_header" align="center">
                金
            </td>
            <td class="cell_header_Sat" align="center">
	            土
            </td>
	        <td class="cell_header" align="center">
	    		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Pickingbi')">ﾋﾟｯｷﾝｸﾞ日</span>
	        </td>
	        <td class="cell_header" align="center">
	    		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_HoliDay')">その他休日設定</span>
	        </td>
        </tr>
        </table>
    </div>    
    <%Else %>
    <!-- 締時間設定処理 -->
    <div id="divCopyToDetail" class="divKensakuFrame" style="height:auto; width:87%">
        <table id="idCopytoTbl" width="100%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="9%">
            <col width="19%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
            <col width="9%">
        </colgroup>

	    <!-- ヘッダ部 -->
        <tr id="trHeader">
            <td class="cell_header" align="center">
    			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Code_H')">コード</span>
            </td>
            <td class="cell_header" align="center">
	            名称
            </td>
            <td class="cell_header" align="center">
	            発注曜日
            </td>
            <td class=" cell_header_Sun" align="center">
	            日
            </td>
            <td class="cell_header" align="center">
	            月
            </td>
            <td class="cell_header" align="center">
	            火
            </td>
            <td class="cell_header" align="center">
	            水
            </td>
            <td class="cell_header" align="center">
	            木
            </td>
            <td class="cell_header" align="center">
	            金
            </td>
            <td class="cell_header_Sat" align="center">
		        土
            </td>
        </tr>
        </table>
    </div>    
    <%End If %>
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
%>

<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>
