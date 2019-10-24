<!-- koumoku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Koumoku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Koumoku()
'*  機能概要    : 表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xIdx
    Dim xChk
    Dim xKoumokuID
    Dim xText
    Dim xDisp1
    Dim xDisp2
    Dim xLeftCnt
    Dim xAllData
    Dim xKotei
    
    xAllData = ""
    
    If apDefaultFlg Then
        xDisp1        = ""
        xDisp2        = "style='display:none;'"
        xLeftCnt      = apLeft_Default_Cnt
    Else
        xDisp1        = "style='display:none;'"
        xDisp2        = ""
        xLeftCnt      = apLeft_Setting_Cnt
    End If
%>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<div class="divMain" id="divMeisai">
    <%'################################################################## %>
	<%'         ■画面左側                                                %>
	<%'################################################################## %>
	<table style="float:left;">
	<tr>
	    <td>
		    <img class="img_right img_button" name="imgBtnAddAll" alt="全て追加" src="<%= G_CON_IMG_BTN_SUB_ADD_ALL %>">
	    </td>
	</tr>
	<tr>
	    <td>
		<table class="tbl_radius tbl_shadow tbl_border" style="margin-top:5px;">
		<colgroup>
			<col width="auto">
			<col width="auto">
			<col width="58">
		</colgroup>
		<tr>
			<td class="cell_header2 cell_center">
				No
			</td>
			<td class="cell_header2 cell_center">
				項目名
			</td>
			<td class="cell_header2 cell_center">
				選択
			</td>
		</tr>
		<% '項目数分ループさせて表示
            For xIdx = 0 To xLeftCnt-1
                xKoumokuId = afLeft(P_CON_KOUMOKU_DEFAULT_ID ,xIdx)
		%>
		<tr>
		    <!--【No】-->
			<td class="cell_field cell_right">
				<label><%=xIdx + 1%></label>
			</td>
			<!--【項目名】-->
			<td class="cell_field cell_left">
				<span>
					<% If NOT ISNULL(afLeft(P_CON_KOUMOKU_DEFAULT_SETUMEI ,xIdx)) AND afLeft(P_CON_KOUMOKU_DEFAULT_SETUMEI ,xIdx) <> "" Then %>
					    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'<%= afLeft(P_CON_KOUMOKU_DEFAULT_SETUMEI ,xIdx) %>')">
					          <%= afLeft(P_CON_KOUMOKU_DEFAULT_NAME ,xIdx) %></span>
					<% Else %>
					    <span><%= afLeft(P_CON_KOUMOKU_DEFAULT_NAME ,xIdx) %></span>
					<% End If %>
				</span>
			</td>
			<!--【選択】-->
			<td class="cell_field cell_center">
				<% If CLng(afLeft(P_CON_KOUMOKU_DEFAULT_ID_SUB ,xIdx)) <> 0 Then %>
                    <!--追加ボタンなし-->
                    <img class="img_button" id="idBtnSubAdd_<%= xKoumokuId %>" name="imgBtnSubAdd" alt="追加" src="<%= G_CON_IMG_BTN_SUB_ADD %>" value="<%= xKoumokuId %>" style="display:none; vertical-align: middle;">
                    <label id="idTextSubAdd_<%= xKoumokuId %>" >済</label>
                <% Else %>
                    <!--追加ボタンあり-->
                    <img class="img_button" id="idBtnSubAdd_<%= xKoumokuId %>" name="imgBtnSubAdd" alt="追加" src="<%= G_CON_IMG_BTN_SUB_ADD %>" value="<%= xKoumokuId %>" style="vertical-align: middle;">
                    <label id="idTextSubAdd_<%= xKoumokuId %>" style="display:none;">済</label>
                <% End If %>  
			</td>
		</tr>
		
		<!--hidden項目(左）-->
		<input type="hidden" id="idKoumokuName_<%= xKoumokuId %>"   value="<%= afLeft(P_CON_KOUMOKU_DEFAULT_NAME ,xIdx) %>">		
        <input type="hidden" id="hidKotei_<%= xKoumokuId %>"        value="<%= afLeft(P_CON_KOUMOKU_DEFAULT_KOTEI ,xIdx) %>">
    	<input type="hidden" id="hidKoteiDefault_<%= xKoumokuId %>" value="<%= afLeft(P_CON_KOUMOKU_DEFAULT_KOTEI ,xIdx) %>">
    	<% Next %>
		</table>
	    </td>
	</tr>
	<tr>
	    <td>
		    <img class="img_right img_button" name="imgBtnAddAll" alt="全て追加" src="<%= G_CON_IMG_BTN_SUB_ADD_ALL %>" style="margin-top:15px;">
	    </td>
	</tr>
	</table>
	
	<%'################################################################## %>
	<%'         ■画面右側(デフォルト)                                    %>
	<%'################################################################## %>
	<div id="idRigtDefault" <%=xDisp1%>>
	<table id="idtable_Right" style="float:left; margin-left:50px;">
	<tr>
	    <td>
	    <table>	    
        <tr>
	        <td>
                <img class="img_button" name="imgBtnHyojunKoumoku" alt="標準表示項目に戻す"	src="<%= G_CON_IMG_BTN_DISP_STANDARD %>" style="display:none;">
            </td>
            <td>
                <img class="img_button" name="imgBtnDokujiKoumoku" alt="表示項目設定を行う"	src="<%= G_CON_IMG_BTN_DISP_SETTRING %>">
            </td>
            <td>
                <label id="label_Message" style="margin-left:22px; color:red;"><b>※ASPITでの標準項目です。</b></label>
            </td>
        </tr>	    
        </table>
        </td>
	</tr>
	<tr>
	    <td>
		<table class="tbl_radius tbl_shadow tbl_border" style="margin-top:4px;">
		<colgroup>
			<col width="auto">
			<col width="auto">
			<col width="auto">
			<col width="65">
		</colgroup>
		<tr>
			<td class="cell_header2 cell_center">
				項目順
			</td>
			<td class="cell_header2 cell_center">
				項目名
			</td>
			<td class="cell_header2 cell_center">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this,'KoteiKoumoku')">
					固定項目
				</span>	
			</td>
			<td class="cell_header2 cell_center">
				選択
			</td>
		</tr>
		
		<tbody>
		<% '項目数分ループさせて表示
		    For xIdx = 0 To apRight_Default_Cnt-1
		        xKoumokuId = apRight_Default_Tbl(P_CON_KOUMOKU_ID,xIdx)
		%>		
		<tr>
		    <!--【項目順】-->
			<td class="cell_field cell_right">
			    <label><%=xIdx+1%></label>
			</td>
			
			<!--【項目名】-->
			<td class="cell_field cell_left">
			    <span> <%=apRight_Default_Tbl(P_CON_KOUMOKU_NAME,xIdx)%></span>
			</td>
			
			<!--【固定項目】-->
			<td class="cell_field cell_center">
			    <% If xIdx <> apRight_Default_Cnt-1 Then%>
			        <% If CStr(apRight_Default_Tbl(P_CON_KOUMOKU_KOTEI ,xIdx))= 1 AND CStr(apRight_Default_Tbl(P_CON_KOUMOKU_KOTEI ,xIdx+1))= 0 Then %>
			            <label name="KoteiLbl">●</label>
			        <% End If %>
			    <% Else %>
			        <% If CStr(apRight_Default_Tbl(P_CON_KOUMOKU_KOTEI ,xIdx))= 1 Then %>
			            <label name="KoteiLbl">●</label>
			        <% End If %>
			    <% End If %>
			</td>
								
			<!--【選択】-->
			<td class="cell_field">
			</td>
		</tr>
    	<% Next %>
    	</tbody>
		</table>
	    </td>
	</tr>
	</table>
	</div>
	
	<%'################################################################## %>
	<%'         ■画面右側(設定済み)                                      %>
	<%'################################################################## %>
	<div id="idRigtSetting" <%=xDisp2%>>
	<table id="idtable_Right" style="float:left; margin-left:50px;">
	<tr>
	    <td>
	    <table>	    
        <tr>
	        <td>
	            <img class="img_button" name="imgBtnHyojunKoumoku" alt="標準表示項目に戻す"	src="<% = G_CON_IMG_BTN_DISP_STANDARD%>">
	        </td>
            <td>
                <img class="img_button" name="imgBtnDokujiKoumoku" alt="表示項目設定を行う"	src="<% = G_CON_IMG_BTN_DISP_SETTRING%>" style="display:none;">
            </td>
            <td>
                <label id="label_Message" style="display:none; margin-left:22px; color:red;"><b>※ASPITでの標準項目です。</b></label>
            </td>	          
            <td>
                <img class="img_button" name="imgBtnRemoveAll" alt="全て解除" style="margin-left:100px;" src="<%= G_CON_IMG_BTN_SUB_RELEASE_ALL %>">
            </td>
        </tr>	    
        </table>
        </td>
	</tr>
	<tr>
	    <td>
		<table class="tbl_radius tbl_shadow tbl_border" style="margin-top:4px;">
		<colgroup>
			<col width="auto">
			<col width="auto">
			<col width="auto">
			<col width="65">	
		<tr>
			<td class="cell_header2 cell_center">
				項目順
			</td>
			<td class="cell_header2 cell_center">
				項目名
			</td>
			<td class="cell_header2 cell_center">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this,'KoteiKoumoku')">
					固定項目
				</span>	
			</td>
			<td class="cell_header2 cell_center">
				選択
			</td>
		</tr>
		
		<tbody id="idSetTbody">
		<% '項目数分ループさせて表示
		    For xIdx = 0 To apRight_Setting_Cnt-1
		        xKoumokuId = apRight_Setting_Tbl(P_CON_KOUMOKU_ID,xIdx)
		%>		
		<tr id="idCol_<%= xKoumokuId %>">
		    <!--【項目順】-->
			<td class="cell_field cell_center">
			    <input type="text" id="idOrderTxt_<%= xKoumokuId %>" class="txtNum4" name="TextOrder" style="text-align:right;" maxlength="4" value="<%=(xIdx+1)*10%>">   <!--項目順を*10で表示-->    
			</td>
			<!--【項目名】-->
			<td class="cell_field cell_left">
			    <span> <%=apRight_Setting_Tbl(P_CON_KOUMOKU_NAME,xIdx)%></span>
			</td>
			<!--【固定項目】-->
			<% 'チェック判別    
			    xChk= ""
			    If CLng(apRight_Setting_Tbl(P_CON_KOUMOKU_KOTEI ,xIdx)) = 1 Then
	                xChk = "checked='checked'"
	            End If
			%>
			<td class="cell_field cell_center">			    
			    <input type="radio" id="idChkKotei_<%= xKoumokuId %>"  name="ChkKotei" value="<%= xKoumokuId %>" <%= xChk %>>
			</td>
			<!--【選択】-->
			<td class="cell_field cell_center cell_sakujo">
			    <div name="SentakuDiv">
			        <img class="img_center img_button" name="imgBtnSubRemove" alt="解除" src="<%= G_CON_IMG_BTN_SUB_REMOVE %>" value="<%= xKoumokuId %>" style="vertical-align: middle;">
			    </div>
			</td>
		</tr>
		
		<%'更新確認用%>
        <% If apDefaultFlg=false Then %>
            <% If xAllData<>"" Then xAllData = xAllData & "," End If %>
            <% xAllData = xAllData & xKoumokuId &","& xIdx+1 &","& CStr(apRight_Setting_Tbl(P_CON_KOUMOKU_KOTEI ,xIdx))%>
        <% End If %>
    	<% Next %>
    	</tbody>
		</table>
	    </td>
	</tr>
	<tr>
	    <td>
		    <img class="img_right img_button" name="imgBtnRemoveAll" alt="全て解除"	src="<%= G_CON_IMG_BTN_SUB_RELEASE_ALL %>" style="margin-top:15px; margin-left:100px;">
	    </td>
	</tr>
	</table>
    </div>
    
    <%'表示項目編集用 %>
    <input type="hidden" id="hidKoumokuNum" value="<%= xIdx %>">  <!--項目数-->
    
    <%'編集可能か判別用 %>
    <input type="hidden" id="hidDisabled" name="hidDisabled" value="<%= apDefaultFlg %>">
    
    <%'まとめデータ(項目ID,表示順,固定項目) %>
    <input type="hidden" id="hidData" value="<%=xAllData %>" style="width:500px">     
</div>

<%
End Sub
%>

<%
function afLeft(vData,xIdx)
'************************************************************************
'*  関数名      : afLeft
'*  機能概要    : デフォルトor設定済みデータを返却
'*  引数        : vData: 項目
'*  引数        : xIdx : ループ番号
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************    
    If apDefaultFlg Then
        afLeft = apLeft_Default_Tbl(vData ,xIdx)
    Else
        afLeft = apLeft_Setting_Tbl(vData ,xIdx)
    End If
End Function
%>

<%
function afRight(vData,xIdx)
'************************************************************************
'*  関数名      : afRight
'*  機能概要    : デフォルトor設定済みデータを返却
'*  引数        : vData: 項目
'*  引数        : xIdx : ループ番号
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    If apDefaultFlg Then
        afRight = apRight_Default_Tbl(vData ,xIdx)
    Else
        afRight = apRight_Setting_Tbl(vData ,xIdx)
    End If
End Function
%>