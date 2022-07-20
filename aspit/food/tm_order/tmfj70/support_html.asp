<!-- support_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Support()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Support()
'*  機能概要    : パターン設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'*              : Rev 22.7.20 V2A9-411 食材管理設定マスタ仕入先表示改修 by 大隈
'************************************************************************
Dim xIdx

'--------------------------------------------------
' ステップ画像表示部
'--------------------------------------------------
%>

<div id="divStepImg" style="height:auto; width:1250px;">
	<!--ステップ画像-->
	<TABLE width="1250px"style="margin-top:10px">
		<TR>
			<TD class=" cell_left">
			    <IMG name="imgStep1" alt="ステップ1" src="<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF %>">
			    <IMG name="imgStep2" alt="ステップ2" src="<%=G_CON_IMG_ICON_SUPPORT_STEP2_DEFAULT_OFF %>">
			    <IMG name="imgStep3" alt="ステップ3" src="<%=G_CON_IMG_ICON_SUPPORT_STEP3_DEFAULT_OFF %>">
			    <IMG name="imgStep4" alt="ステップ4" src="<%=G_CON_IMG_ICON_SUPPORT_STEP4_DEFAULT_OFF %>">
			    <IMG name="imgStep5" alt="ステップ5" src="<%=G_CON_IMG_ICON_SUPPORT_STEP5_DEFAULT_OFF %>">
			</TD>
	    </TR>
		<TR>
			<TD>
			    <IMG class="img_button" name="imgReturnStep" alt="前のステップへ戻る" title="前のステップへ戻る" src="<%=G_CON_IMG_BTN_STEP_PREV %>">
			</TD>
	    </TR>	    
	</TABLE>
	<br /><br />
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' ステップ1表示部
'--------------------------------------------------
%>
<div id="divStep1" style="height:auto; width:1250px;display:none;" >
    <div class="forMessage">
        <% If( apintSyukanHituyouAvailableFlg = 1 )Then %>
        	※『複写』もしくは『実績』ボタンを押下してステップ2へ
        <% Else %>
        	※『複写』ボタンを押下してステップ2へ
        <% End If%>
    </div>
    <br />
    
    <table width="700px" style="margin-left:20px">
    <% If( apintHacchuTenHacchuAvailableFlg = 1 )Then %>
	    <tr>
	    	<td colspan="3">
		    <span class="forMessage" >◆発注点発注方式</span>
		    </td>
		</tr>
		<tr>
	    	<td width="20px"></td>
	        <td width="605px" class="cell_header" nowrap>
	            設定済店舗のデータを他店舗に複写する場合は『複写』ボタンを押下してください
	        </td>
	        <td width="*" class="cell_field cell_center">
	            <IMG class="img_button cls_img_fukusha" name="imgCopy_Hacchuten" alt="複写" title="複写" src="<%=G_CON_IMG_BTN_COPY %>">
	        </td>
	    </tr>
	    <tr>
	    	<td colspan="3"><br/><br/></td>
	    </tr>
    <% End If %>
    
    <% If( apintSyukanHituyouAvailableFlg = 1 )Then %>
	    <tr>
	    	<td colspan="3">
		    <span class="forMessage" >◆週間必要数量発注方式</span>
		    </td>
		</tr>
		<tr>
	    	<td width="20px"></td>
	        <td width="605px" class="cell_header" nowrap>
	            設定済店舗のデータを他店舗に複写する場合は『複写』ボタンを押下してください
	        </td>
	        <td width="*" class="cell_field cell_center">
	            <IMG class="img_button cls_img_fukusha" name="imgCopy_Syukan" alt="複写" title="複写" src="<%=G_CON_IMG_BTN_COPY %>">
	        </td>           
	    </tr> 
	    <tr>
	    	<td></td>
	        <td class="cell_header" nowrap>
	            棚卸・売上・仕入実績から求めた使用量を元に設定値を入力する場合は『実績』ボタンを押下してください
	        </td>
	            <td class="cell_field cell_center">
	            <IMG class="img_button" name="imgJisseiki" alt="実績" title="実績" src="<%=G_CON_IMG_BTN_JISSEKI %>">
	        </td>           
	    </tr>
    <% End If %>
	</table>
    <input type="hidden" id="hidHacchuShienKubun" value="<% = P_CON_COL_SHIEN_KUBUN_SHUUKAN %>" />
    <input type="hidden" id="intHacchuTenSuryouPatternCnt" value="<% = apHacchuTenSuryouPatternCnt %>">
</div>

<%
'--------------------------------------------------
'  -- 実績用DIV(STEP2～STEP5）--
'--------------------------------------------------
%>
<div id="divJisseki" style="height:auto; width:1250px;display:none;">
<form id="frmKensaku_Jisseki">
<%
'--------------------------------------------------
' ステップ2表示部
'--------------------------------------------------
%>
    <div id="divStep2_Jisseki" style="height:auto; width:700px;">
    
        <div class="forMessage">
            ※設定対象店舗名を選択し、『設定対象店舗確定』ボタンを押下してステップ3へ
        </div>
        <br />
	    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	        <tr>
		        <td class="cell_header cell_center" colspan="2">
			        ■設定対象店舗
		        </td>
	        </tr>
	        <tr>
		        <td width="150px" class="cell_header_search TenpoSearchAreaOpener" nowrap>
			        設定対象店舗名
			        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			        <input type="hidden" class="Id_SelectBox" value="idTenpoSelector_JissekiSettei" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="" />
		        </td>
		        <td width="*" class="cell_field" style="padding: 3px;">
			        <select id="idTenpoSelector_JissekiSettei" class="sel_100per" onchange="asLoadAnzenData();">
			        </select>
			        <input type="hidden" id="idTenpoSelector_JissekiSettei_InitValue"     value="0">
			        <input type="hidden" id="idTenpoSelector_JissekiSettei_FlagNoSelect"  value="0">
			        <input type="hidden" id="idTenpoSelector_JissekiSettei_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		            <input type="hidden" id="idTenpoSelector_JissekiSettei_LogonTenpoCd"     value="<% = aplngTenpoCd %>">
		        </td>
	        </tr>	
	    </table>

	    <div width="100%">
		    <img src="<% = G_CON_IMG_BTN_SETTINGTENPO %>" name="imgSetteiTenpoKakutei" class="img_button right" style="margin-top: 10px;"
		     alt="設定対象店舗確定" title="設定対象店舗確定" />
	    </div>

    </div>
 <%
    '--------------------------------------------------
    ' ステップ3表示部
    '--------------------------------------------------
%> 
    <div id="divStep3_Jisseki" style="height:auto; width:700px;">

        <div class="forMessage">
            ※実績元となる情報を入力し、『実績元情報確定』ボタンを押下してステップ4へ
        </div>
        <br />        
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header cell_center" colspan="2">
	                ■実績元情報
                </td>
            </tr>
            <%IF apstrWkComType = CON_HONBU Then%>
            <tr>
                <td width="150px" class="cell_header_search TenpoSearchAreaOpener" nowrap>
	                実績元店舗名
	                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	                <input type="hidden" class="Id_SelectBox" value="idTenpoSelector_JissekiMoto" />
	                <input type="hidden" class="LayerTop" value="" />
	                <input type="hidden" class="LayerLeft" value="" />
                </td>
                <td width="*" class="cell_field" style="padding: 3px;">
                
	                <select id="idTenpoSelector_JissekiMoto" class="sel_100per" onchange="asLoadTaishoDate();">
	                </select>
                    <input type="hidden" id="idTenpoSelector_JissekiMoto_InitValue"     value="<% = 0 %>">
                    <input type="hidden" id="idTenpoSelector_JissekiMoto_FlagNoSelect"  value="0">
                    <input type="hidden" id="idTenpoSelector_JissekiMoto_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">    
                    <!--連動用(店舗ログイン用)-->
	                <input type="hidden" id="idTenpoSelector_JissekiMoto_LogonTenpoCd"     value="<% = aplngTenpoCd %>">
                </td>
            </tr>
            <% Else %>
                <!--ダミー（連動用に必要）-->
                <select id="idTenpoSelector_JissekiMoto" class="sel_100per" onchange="asLoadTaishoDate();" style="visibility:hidden;">
                </select>
                <input type="hidden" id="idTenpoSelector_JissekiMoto_InitValue"     value="<% = 0 %>">
                <input type="hidden" id="idTenpoSelector_JissekiMoto_FlagNoSelect"  value="0">
                <input type="hidden" id="idTenpoSelector_JissekiMoto_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">    
                <!--連動用-->
                <input type="hidden" id="idTenpoSelector_JissekiMoto_IdTenpoSelect" value="idTenpoSelector_JissekiSettei">
                <input type="hidden" id="idTenpoSelector_JissekiMoto_LogonTenpoCd"     value="<% = aplngTenpoCd %>">
            <% End If %>
            
            <tr>
                <td class="cell_header" nowrap>
                <!--
                <td class="cell_header_search" nowrap  onclick="apTanaCal.show();">
                -->
	                対象期間
	                <!--
	                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	                -->
                </td>
                <td class="cell_field" style="padding: 3px;">

                    <div id="divTaishoKikan">
	                </div>                    
                    
                </td>
            </tr>
            <tr>
                <td class="cell_header" nowrap>
                    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'AnzenNissu')">
	                    安全日数/安全率
	                </span>
                </td>
                <td class="cell_field" style="padding: 3px;">
                    <div id="divAnzen">
	                </div>
                </td>
            </tr>
        </table>        
        
        <div style="width: 100%">
	        <img src="<% = G_CON_IMG_BTN_JISSEKIINFOKAKUTEI %>" name="imgJissekiMotoTenpoKakutei" class="img_button right" style="margin-top: 10px;"
	         alt="実績元情報確定" title="実績元情報確定" />
        </div>     

    </div>

 <%
    '--------------------------------------------------
    ' ステップ4表示部
    '--------------------------------------------------
%>
    <div id="divStep4_Jisseki" style="height:auto; width:770px;">

        <div class="forMessage">
            ※条件を指定し、『食材絞込み条件確定』ボタンを押下してステップ5へ
        </div>
        <br />            
        <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
	        <td class="common_search_cell_header cell_center" colspan="2">
	            ■設定対象店舗食材絞り込み
	        </td>
        </tr>	    
        <tr>
	        <td width="150px" class="cell_header">
		        表示件数
	        </td>
	        <td width="*" class="cell_field">
		        <select id="intDisplayCount" class="selNum3">
		        <% For xIdx = 0 To UBound(aparrMaxCount) %>
			        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount_Support, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
		        <% Next %>
		        </select>
		        件
	        </td>
        </tr>	
        <tr>
	        <td class="cell_header_search ShiiresakiSearchAreaOpener" nowrap>
	            仕入先名
  		        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		        <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
		        <input type="hidden" class="LayerTop"  value="" />
		        <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
		        <select id="idShiiresakiSelector" class="sel_100per">
		        </select>
	            <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="0">
		        <input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
		        <input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="0">
            </td>	
        </tr>
        <tr>
	        <td class="cell_header_search HacchuBunruiTenpoSearchAreaOpener">
	            発注分類
		  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idHacchuBunruiSelector" />
				<input type="hidden"  aspitignore="true" class="LayerTop"  value="" />
				<input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
	        </td>
	        <td class="cell_field">
	            <input type="hidden" id="idHacchuBunruiSelector_InitValue"     value="<% = apstrSelHacchuBunrui%>">
	            <input type="hidden" id="idHacchuBunruiSelector_FlagNoSelect"  value="1">
	            <input type="hidden" id="idHacchuBunruiSelector_ValueType"     value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>">		
	            <input type="hidden" id="idHacchuBunruiSelector_IdTenpoSelect" value="idTenpoSelector_JissekiSettei">	
		        <select id="idHacchuBunruiSelector" name="selHacchuBunruiList" class="sel_100per"></select>			
	        </td>
        </tr>		
        <tr>
	        <td class="common_search_cell_header">
		        大分類
	        </td>
	        <td class="cell_field" style="padding: 3px;">
		        <select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per">
		        </select>
		        <input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<% = 0 %>">
		        <input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
		        <input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
	        </td>
        </tr>	
        <tr>
	        <td class="common_search_cell_header">食材CD</td>
	        <td class="cell_field">
		            <div id="strCodeFromText" class="left">
						<input type="text" id="strCodeFrom" class="txtAlphabet" style="width:120px;" maxlength="13"
						 value="<% = apstrCodeFrom %>" />
		            </div>
		            <div id="strCodeFromTextArea" class="left nodisp">
		                <textarea id="strCode" class="txtAlphabet"  style="width:120px;  height:80px;"><% = apstrCodeFrom %></textarea>
		                <input type="hidden" id="strCodeTemp" />
		            </div>
					　～　
					<input type="text" id="strCodeTo" class="txtAlphabet" style="width:120px;" maxlength="13"
					 value="<% = apstrCodeTo %>" disabled="disabled" />
			        <label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
			            <input type="radio" name="intShiteiMethod"
			             id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
			             value="<%=G_CON_SHITEI_METHOD_VALUE%>"
			             <% = cfCompareToChecked(apintCodeMethod_Support, G_CON_SHITEI_METHOD_VALUE) %>
			         />値指定
					<label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
	                    <input type="radio" name="intShiteiMethod"
	                     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
	                     value="<%=G_CON_SHITEI_METHOD_MULTIPLE %>"
	                     <% = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
	                 />複数指定
	                </label>
	                <label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
	                    <input type="radio" name="intShiteiMethod"
	                     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
	                     value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH %>"
	                     <%  = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
	                />前方一致
	                </label>
		            </label>			
		            <label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
			            <input type="radio" name="intShiteiMethod"
			             id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
			             value="<%=G_CON_SHITEI_METHOD_RANGE%>"
			             <% = cfCompareToChecked(apintCodeMethod_Support, G_CON_SHITEI_METHOD_RANGE) %>
			        />範囲指定
		            </label>			
	        </td>
        </tr>
        <tr>
	        <td class="common_search_cell_header">食材名称</td>
	        <td class="cell_field">
		        ＊			<input type="text" id="strShokuzaiMeisho" class="txtName" maxlength="30"
		         value="" />＊
	        </td>
        </tr>	
        <tr>
	        <td class="common_search_cell_header">発注支援方式</td>
	        <td class="cell_field">

		        <input type="checkbox" id="chkMisettei" value="1" checked>
		        <label for="chkMisettei">未設定</label>
		        <input type="checkbox" id="chkKotei" value="1">
		        <label for="chkKotei">定量（固定）</label>
		        <input type="checkbox" id="chkRendo" value="1" checked>
		        <label for="chkRendo">定量（売上連動）</label>
		        <input type="checkbox" id="chkYosoku" value="1">
		        <label for="chkYosoku">使用量予測</label>
		        <input type="checkbox" id="chkTaishogai" value="1">
		        <label for="chkTaishogai">対象外</label>

	        </td>
        </tr>	

        </table>          
        <div style="width: 100%">
	        <img src="<% = G_CON_IMG_BTN_SHOKUZAIKAKUTEI %>" name="imgShokuzaiKakutei" class="img_button right" style="margin-top: 10px;"
	         alt="食材絞込み条件確定" title="食材絞込み条件確定" />
        </div>  
       
    </div>
 <%
    '--------------------------------------------------
    ' ステップ5表示部 -- 実績 --
    '--------------------------------------------------
%>     
    <!--AjaxでHTMLを作るので、ここは枠だけ-->
    <div id="divStep5_Jisseki">
    </div>
    
    <%'hidden項目%>
    <%'検索条件表示用%>
    <input type="hidden" id="idTenpoMeisho_JissekiSettei" value="" />
    <input type="hidden" id="idTenpoMeisho_JissekiMoto" value="" />
    <input type="hidden" id="idShiiresakiMeisho" value="" />
    <input type="hidden" id="idHattyuBunruiMeisho" value="" />
    <input type="hidden" id="idDaiBunruiMeisho" value="" />
    <input type="hidden" id="idDateFrom_W" value="" />
    <input type="hidden" id="idDateTo_W" value="" />
    
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
	<% 
	
	
	Call asCreateHtml_Select_Common_hidden("frmKensaku_Jisseki")
	
		
			
					%>

</form>
</div>

<%
'--------------------------------------------------
'  -- 複写用DIV(STEP2～STEP5）--
'--------------------------------------------------
%>
<div id="divFukusha" style="height:auto; width:1250px;display:none;">
<form id="frmKensaku_Fukusha">
    <div id="divStep2_Fukusha" style="height:auto; width:700px;">
        <div class="forMessage">
            ※複写元を選択し、『複写元確定』ボタンを押下してステップ3へ
        </div>
        <br />
	    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	        <tr>
		        <td class="cell_header cell_center" colspan="2">
			        ■複写元
		        </td>
	        </tr>
			<tr id="SetteiTanni_FukushaMoto_Disp">
				<td width="150px" class="cell_header">設定単位</td>
				<td width="*" class="cell_field">
					<input type="radio" value="<% = P_CON_RDO_SETTEITANNI_GYOTAI %>" name="rdoSetteiTanni_FukushaMoto" id="rdoSetteiTanni_FukushaMoto_1" <% If apintSettei = 1 Then %> checked <% End If %>
						onClick="rdoSetteiTanni_FukushaMotoChange(this.value);"><label for="rdoSetteiTanni_FukushaMoto_1">業態単位</label>
					<input type="radio" value="<% = P_CON_RDO_SETTEITANNI_TENPO %>" name="rdoSetteiTanni_FukushaMoto" id="rdoSetteiTanni_FukushaMoto_2" <% If apintSettei = 2 Then %> checked <% End If %> 
						onClick="rdoSetteiTanni_FukushaMotoChange(this.value);"><label for="rdoSetteiTanni_FukushaMoto_2">店舗単位</label>
				</td>
			</tr>
	        <tr id="idTenpoSelector_FukushaMoto_Disp">
		        <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			        複写元店舗名
			        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			        <input type="hidden" class="Id_SelectBox" value="idTenpoSelector_FukushaMoto" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="" />
		        </td>
		        <td class="cell_field" style="padding:3px;">
			        <select id="idTenpoSelector_FukushaMoto" class="sel_100per">
			        </select>
			        <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaMoto_InitValue"     value="<% = 0 %>">
			        <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaMoto_FlagNoSelect"  value="0">
			        <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaMoto_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			        <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaMoto_SynchroEnabledImgName"     value="imgFukushaMotoKakutei">
		        </td>
	        </tr>
			<tr id="idGyotaiSelector_FukushaMoto_Disp" style="display:none;">
				<td class="cell_header_search GyotaiSearchAreaOpener" nowrap>
					複写元業態名
			        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			        <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector_FukushaMoto" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="" />
				</td>
				<td class="cell_field" style="padding: 3px;">
					<select id="idGyotaiSelector_FukushaMoto" name="selGyotai" class="sel_100per">
					</select>
					<input type="hidden"  aspitignore="true" id="idGyotaiSelector_FukushaMoto_InitValue"     value="<% = 0 %>">
					<input type="hidden"  aspitignore="true" id="idGyotaiSelector_FukushaMoto_FlagNoSelect"  value="0">
					<input type="hidden"  aspitignore="true" id="idGyotaiSelector_FukushaMoto_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				</td>
			</tr>	
	    </table>
	    <div style="width: 100%">
		    <img src="<% = G_CON_IMG_BTN_COPYMOTO_KAKUTEI %>" name="imgFukushaMotoKakutei" class="img_button right" style="margin-top: 10px;"
		     alt="複写元確定" title="複写元確定" />
	    </div>	
    </div>

<%
    '--------------------------------------------------
    ' ステップ3表示部 -- 複写 --
    '--------------------------------------------------
%>
    <div id="divStep3_Fukusha" style="height:auto; width:700px;">
        <div class="forMessage">
            ※複写先を選択し、『複写先確定』ボタンを押下してステップ4へ
        </div>
        <br />        
	    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	        <tr>
		        <td class="cell_header cell_center" colspan="2">
			        ■複写先
		        </td>
	        </tr>
			<tr id="SetteiTanni_FukushaSaki_Disp">
				<td width="150px" class="common_search_cell_header">設定単位</td>
				<td width="*" class="cell_field">
					<input type="radio" value="<% = P_CON_RDO_SETTEITANNI_GYOTAI %>" name="rdoSetteiTanni_FukushaSaki" id="rdoSetteiTanni_FukushaSaki_1" <% If apintSettei = 1 Then %> checked <% End If %>
					   onClick="rdoSetteiTanni_FukushaSakiChange(this.value);"><label for="rdoSetteiTanni_FukushaSaki_1">業態単位</label>
					<input type="radio" value="<% = P_CON_RDO_SETTEITANNI_TENPO %>" name="rdoSetteiTanni_FukushaSaki" id="rdoSetteiTanni_FukushaSaki_2" <% If apintSettei = 2 Then %> checked <% End If %>
					   onClick="rdoSetteiTanni_FukushaSakiChange(this.value);"><label for="rdoSetteiTanni_FukushaSaki_2">店舗単位</label>
				</td>
			</tr>
	        <tr  id="idTenpoSelector_FukushaSaki_Disp">
		        <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			        複写先店舗名
			        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			        <input type="hidden" class="Id_SelectBox" value="idTenpoSelector_FukushaSaki" />
			        <input type="hidden" class="LayerTop" value="" />
			        <input type="hidden" class="LayerLeft" value="" />
		        </td>
		        <td class="cell_field" style="padding: 3px;">
			        <select id="idTenpoSelector_FukushaSaki" class="sel_100per" size="10" multiple>
			        </select>
    
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaSaki_InitValue"     value="<% = 0 %>">
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaSaki_FlagNoSelect"  value="0">
                    <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaSaki_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">    
			        <input type="hidden" aspitignore="true" id="idTenpoSelector_FukushaSaki_SynchroEnabledImgName"     value="imgFukushaSakiKakutei">
                    <!--連動用-->
                    <input type="hidden" id="idTenpoSelector_FukushaSaki_IdTenpoSelect" value="idTenpoSelector_FukushaMoto">  		    
		        </td>
	        </tr>
		    <tr id="idGyotaiSelector_FukushaSaki_Disp" style="display:none;">
			    <td class="cell_header_search GyotaiSearchAreaOpener" nowrap>
				    複写先業態名
		            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		            <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector_FukushaSaki" />
		            <input type="hidden" class="LayerTop" value="" />
		            <input type="hidden" class="LayerLeft" value="" />
			    </td>
			    <td class="cell_field" style="padding: 3px;">
				    <select id="idGyotaiSelector_FukushaSaki" name="selGyotai"  class="sel_100per" size="10" multiple>
				    </select>
				    <input type="hidden"  aspitignore="true" id="idGyotaiSelector_FukushaSaki_InitValue"     value="<% = 0 %>">
				    <input type="hidden"  aspitignore="true" id="idGyotaiSelector_FukushaSaki_FlagNoSelect"  value="0">
				    <input type="hidden"  aspitignore="true" id="idGyotaiSelector_FukushaSaki_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
                    <!--連動用-->
                    <input type="hidden" id="idGyotaiSelector_FukushaSaki_IdGyotaiSelect" value="idGyotaiSelector_FukushaMoto">  	
			    </td>
		    </tr>	
	    </table>        
        
	    <div style="width: 100%">
		    <img src="<% = G_CON_IMG_BTN_COPYSAKI_KAKUTEI %>" name="imgFukushaSakiKakutei" class="img_button right" style="margin-top: 10px;"
		     alt="複写先確定" title="複写先確定" />
	    </div>         

    </div>
 
 <%
    '--------------------------------------------------
    ' ステップ4表示部 -- 複写 --
    '--------------------------------------------------
%> 
    <!--AjaxでHTMLを作るので、ここは枠だけ-->
    <div id="divStep4_Fukusha">
    </div>

 <%
    '--------------------------------------------------
    ' ステップ5表示部 -- 複写 --
    '--------------------------------------------------
%> 
    <!--AjaxでHTMLを作るので、ここは枠だけ-->
    <div id="divStep5_Fukusha">
    </div>

    <%'hidden項目%>
    
    <% Call asCreateHtml_Select_Common_hidden("frmKensaku_Fukusha")	%>

</form>
</div>

<%
'店舗検索レイヤー用
Call asCreateTenpoSearchLayerHtml_Param(False)

'業態検索レイヤー用（実績）
Call csCreateGyotaiSearchLayerHtml_Param(False)

'業態検索レイヤー用（複写）
Call asCreateGyotaiSearchLayerHtml_Param(False)

'発注分類検索レイヤー用
csCreateHacchuBunruiTenpoSearchLayerHtml_Param(False)

'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
End Sub

Sub asCreateHtml_Select_Common_hidden(pFromNm)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Select_Common_hidden(pFromNm)
'*  機能概要    : 共通hidden項目のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
    <input type="hidden" id="intShoriMode"  value="0">
    <input type="hidden" id="intStepMode"   value="1">
    
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="<%= pFromNm %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

<%
End Sub
%>




