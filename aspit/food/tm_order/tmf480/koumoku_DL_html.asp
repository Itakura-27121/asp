<!-- koumoku_DL_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Koumoku_DL()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Koumoku_DL()
'*  機能概要    : 表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    Dim xIdx
    Dim xChk0
    Dim xChk1
    Dim xSel0
    Dim xSel1
    Dim xSel2
    Dim xKoumokuID
    Dim xText
    Dim xLbl
    Dim xDisp1
    Dim xDisp2
    Dim xLeftCnt
    Dim xHeader
    Dim xAllData
    xAllData = ""
    
    If apDefaultFlg Then
        xDisp1        = ""
        xDisp2        = "style='display:none;'"    
        xLeftCnt      = apLeft_Default_Cnt
        xHeader       = Cint(apHeaderDefaultFlg)
    Else
        xDisp1        = "style='display:none;'"
        xDisp2        = ""
        xLeftCnt      = apLeft_Setting_Cnt
        xHeader       = Cint(apHeaderSetteingFlg)
    End If
    
    xAllData      = xHeader
%>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<div class="divMain" id="divMeisai">
    <div id="divHeader" style="margin-top:5;">
    <b>◆ダウンロードファイル出力設定</b>
    <table style="margin-top:6; margin-bottom:20;">
	    <tr>
	        <td class="cell_header2 cell_center">
                ヘッダ出力区分
	        </td>
	        <!--【ヘッダ出力区分】-->
		    <% 'チェック判別
		        xChk0 = ""
		        xChk1 = ""		        
		        xLbl  = ""
		        Select Case Cint(apHeaderDefaultFlg)
	            Case 0      xLbl= "出力あり"
	            Case Else   xLbl= "出力なし"
	            End Select
	            
	            Select Case Cint(apHeaderSetteingFlg)
	            Case 0      xChk0 = "checked='checked'"
	            Case Else   xChk1 = "checked='checked'"
	            End Select
		    %>
		    <td class="cell_field cell_left">
		    <label name="HeaderLbl" <%=xDisp1%>><%=xLbl%></label>            
                <div name="HeaderDiv" <%=xDisp2%>>
                    <input type="radio" id="idRadHeader_True"  name="RadHeader" value="0" <%= xChk0 %>><label for="idRadHeader_True">出力あり</label>
		            <input type="radio" id="idRadHeader_False" name="RadHeader" value="1" <%= xChk1 %>><label for="idRadHeader_False">出力なし</label>
	            </div>    
		    </td>
	    </tr>
    </div>
    <%'################################################################## %>
	<%'         ■画面左側                                                %>
	<%'################################################################## %>
	<table style="float:left;">
	<tr>
	    <td>
    		<b>◆出力項目設定</b>
	    </td>
	</tr>
	<tr>
	    <td>
		    <img class="img_right img_button" name="imgBtnAddAll" alt="全て追加" src="<%= G_CON_IMG_BTN_SUB_ADD_ALL %>">
	    </td>
	</tr>
	<tr>
	    <td>
		<table class="tbl_radius tbl_shadow tbl_border" style="margin-top:5;">
		<colgroup>
			<col width="auto">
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
				<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HK_SentakuHissuItem')">
					選択必須<br>
					項目
				</span>	
			</td>
			<td class="cell_header2 cell_center">
				選択
			</td>
		</tr>
		<% '項目数分ループさせて表示(ヘッダ出力区分があるので総件数-1) %
            For xIdx = 0 To xLeftCnt-1
                xKoumokuId = afLeftDL(P_CON_KOUMOKU_DEFAULT_ID ,xIdx)
		%>
		<tr>
		    <!--【No】-->
			<td class="cell_field cell_right">
				<label><%=xIdx + 1%></label>
			</td>
			<!--【項目名】-->
			<td class="cell_field cell_left">
				<span>
					<% If NOT ISNULL(afLeftDL(P_CON_KOUMOKU_DEFAULT_SETUMEI ,xIdx)) AND afLeftDL(P_CON_KOUMOKU_DEFAULT_SETUMEI ,xIdx) <> "" Then %>
					    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'<%= afLeftDL(P_CON_KOUMOKU_DEFAULT_SETUMEI ,xIdx) %>')">
					          <%= afLeftDL(P_CON_KOUMOKU_DEFAULT_NAME ,xIdx) %></span>
					<% Else %>
					    <span><%= afLeftDL(P_CON_KOUMOKU_DEFAULT_NAME ,xIdx) %></span>
					<% End If %>
				</span>
			</td>
			<!--【選択必須項目】-->
			<td class="cell_field cell_center">
				<% If CInt(afLeftDL(P_CON_KOUMOKU_DEFAULT_HISSU ,xIdx)) = 1 Then %>
					●
				    <% xText = "" %>
				<% Else %>
				    <% xText = "済" %>
				<% End If %>
			</td>
			<!--【選択】-->
			<td class="cell_field cell_center">
				<% 
				If CInt(afLeftDL(P_CON_KOUMOKU_DEFAULT_HISSU ,xIdx)) = 1 OR CInt(afLeftDL(P_CON_KOUMOKU_DEFAULT_ID_SUB ,xIdx)) <> 0 Then %>
				    <!--追加ボタンなし-->
                    <img class="img_button" id="idBtnSubAdd_<%= xKoumokuId %>" name="imgBtnSubAdd" alt="追加" src="<%= G_CON_IMG_BTN_SUB_ADD %>" value="<%= xKoumokuId %>" style="display:none; vertical-align: middle;">
                    <label id="idTextSubAdd_<%= xKoumokuId %>" ><%= xText %></label>
                <% Else %>
                    <!--追加ボタンあり-->
                    <img class="img_button" id="idBtnSubAdd_<%= xKoumokuId %>" name="imgBtnSubAdd" alt="追加" src="<%= G_CON_IMG_BTN_SUB_ADD %>" value="<%= xKoumokuId %>" style="vertical-align: middle;">
                    <label id="idTextSubAdd_<%= xKoumokuId %>" style="display:none;"><%= xText %></label>
                <% End If %>  
			</td>
		</tr>
		
		<!--hidden項目(左）-->
		<input type="hidden" id="idKoumokuName_<%= xKoumokuId %>"   value="<%= afLeftDL(P_CON_KOUMOKU_DEFAULT_NAME ,xIdx) %>">		
		<input type="hidden" id="idKoumokuFormat_<%= xKoumokuId %>"  value="<%= afLeftDL(P_CON_KOUMOKU_DEFAULT_FORMAT ,xIdx) %>">
		<input type="hidden" id="idKoumokuHissu_<%= xKoumokuId %>"  value="<%= afLeftDL(P_CON_KOUMOKU_DEFAULT_HISSU ,xIdx) %>">    	
    	<% Next %>
		</table>
	    </td>
	</tr>
	<tr>
	    <td>
		    <img class="img_right img_button" name="imgBtnAddAll" alt="全て追加" src="<%= G_CON_IMG_BTN_SUB_ADD_ALL %>" style="margin-top:15;">
	    </td>
	</tr>
	</table>
	
	<%'################################################################## %>
	<%'         ■画面右側(デフォルト)                                    %>
	<%'################################################################## %>
	<div id="idRigtDefault" <%=xDisp1%>>
	<table id="idtable_Right" style="float:left; margin-left:50; margin-top:14">
	<tr>
	    <td>
	    <table>	    
        <tr>
	        <td>
                <img class="img_button" name="imgBtnHyojunKoumoku" alt="標準出力項目に戻す"	src="<% = G_CON_IMG_BTN_OUT_STANDARD%>" style="display:none;">
            </td>
            <td>
                <img class="img_button" name="imgBtnDokujiKoumoku" alt="出力項目設定を行う"	src="<% = G_CON_IMG_BTN_OUT_SETTRING%>">
            </td>
            <td>
                <label id="label_Message" style="margin-left:90; color:red;"><b>※ASPITでの標準項目です。</b></label>
            </td>
        </tr>	    
        </table>
        </td>
	</tr>
	<tr>
	    <td>
		<table class="tbl_radius tbl_shadow tbl_border" style="margin-top:4;">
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
				<span class="spanDescriptionLink" onclick="cfShowDescription(this,'ShuturyokuFormat')">
					出力ﾌｫｰﾏｯﾄ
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
						
			<!--【出力フォーマット】-->
			<% 'セレクト判別
		        Select Case Cint(apRight_Default_Tbl(P_CON_KOUMOKU_FORMAT ,xIdx))
	                Case 0  xLbl= ""
	                Case 1  xLbl= """ ""で括る"
	                Case 2  xLbl= "[ ]で括る"
	            End Select
			%>
			<td class="cell_field cell_center">
			    <label name="OutLbl"><%= xLbl %></label>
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
	<table id="idtable_Right" style="float:left; margin-left:50; margin-top:14">
	<tr>
	    <td>
	    <table>	    
        <tr>
	        <td>
	            <img class="img_button" name="imgBtnHyojunKoumoku" alt="標準出力項目に戻す"	src="<% = G_CON_IMG_BTN_OUT_STANDARD%>">
	        </td>
            <td>
                <img class="img_button" name="imgBtnDokujiKoumoku" alt="出力項目設定を行う"	src="<% = G_CON_IMG_BTN_OUT_SETTRING%>" style="display:none;">
            </td>
            <td>
                <label id="label_Message" style="display:none; margin-left:22; color:red;"><b>※ASPITでの標準項目です。</b></label>
            </td>	          
            <td>
                <img class="img_button" name="imgBtnRemoveAll" alt="全て解除" style="margin-left:100;" src="<%= G_CON_IMG_BTN_SUB_RELEASE_ALL %>">
            </td>
        </tr>	    
        </table>
        </td>
	</tr>
	<tr>
	    <td>
		<table class="tbl_radius tbl_shadow tbl_border" style="margin-top:4;">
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
				<span class="spanDescriptionLink" onclick="cfShowDescription(this,'ShuturyokuFormat')">
					出力ﾌｫｰﾏｯﾄ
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
			    <input type="text" id="idOrderTxt_<%= xKoumokuId %>" class="txtNum4" name="TextOrder" style="text-align:right;" maxlength="4" value="<%=(xIdx+1)*10%>"> <!-- 表示順*10で表示 -->    
			</td>
			<!--【項目名】-->
			<td class="cell_field cell_left">
			    <span> <%=apRight_Setting_Tbl(P_CON_KOUMOKU_NAME,xIdx)%></span>
			</td>			
			<!--【出力フォーマット】-->
			<% 'セレクト判別
			    xSel0= ""
			    xSel1= ""
			    xSel2= ""
		        Select Case Cint(apRight_Setting_Tbl(P_CON_KOUMOKU_FORMAT ,xIdx))
	                Case 0  xSel0= "Selected" 
	                Case 1  xSel1= "Selected" 
	                Case 2  xSel2= "Selected" 
	            End Select
			 %>
			 <td class="cell_field cell_center">
			    <select id="idSel_<%= xKoumokuId %>" name="OutSel">
                <option value="0" <%= xSel0 %>></option>
                <option value="1" <%= xSel1 %>>" "で括る</option>
                <option value="2" <%= xSel2 %>>"[ ]"で括る</option>
                </select>
			</td>
			<!--【選択】-->
			<td class="cell_field cell_center cell_sakujo">
			    <div name="SentakuDiv">
			        <% If cint(apRight_Setting_Tbl(P_CON_KOUMOKU_HISSU ,xIdx)) = 1 Then %>
				        <label>必須</label>
			        <% Else %>
			            <img class="img_center img_button" name="imgBtnSubRemove" alt="解除" src="<%= G_CON_IMG_BTN_SUB_REMOVE %>" value="<%= xKoumokuId %>" style="vertical-align: middle;">
			        <% End If %>
			    </div>
			</td>
		</tr>
		
		<%'更新確認用%>
        <% If apDefaultFlg=false Then %>
            <% If xAllData<>"" Then xAllData = xAllData & "," End If %>
            <% xAllData = xAllData & xKoumokuId &","& xIdx+1 &","& CStr(apRight_Setting_Tbl(P_CON_KOUMOKU_FORMAT ,xIdx))%>
        <% End If %>
    	<% Next %>
    	</tbody>
		</table>
	    </td>
	</tr>
	<tr>
	    <td>
		    <img class="img_right img_button" name="imgBtnRemoveAll" alt="全て解除"	src="<%= G_CON_IMG_BTN_SUB_RELEASE_ALL %>" style="margin-top:15; margin-left:100;">
	    </td>
	</tr>
	</table>
    </div>
    
    <%'表示項目編集用 %>
    <input type="hidden" id="hidKoumokuNum" value="<%= xIdx %>">  <!--項目数-->
    
    <%'編集可能か判別用 %>
    <input type="hidden" id="hidDisabled" name="hidDisabled" value="<%= apDefaultFlg %>">
    
    <%'まとめデータ(項目ID,表示順,出力ﾌｫｰﾏｯﾄ) %>
    <input type="hidden" id="hidData" value="<%=xAllData %>" style="width:500">     
</div>

<%
End Sub
%>

<%
function afLeftDL(vData,xIdx)
'************************************************************************
'*  関数名      : afLeftDL
'*  機能概要    : デフォルトor設定済みデータを返却
'*  引数        : vData: 項目
'*  引数        : xIdx : ループ番号
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    If apDefaultFlg Then
        afLeftDL = apLeft_Default_Tbl(vData ,xIdx)
    Else
        afLeftDL = apLeft_Setting_Tbl(vData ,xIdx)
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    If apDefaultFlg Then
        afRight = apRight_Default_Tbl(vData ,xIdx)
    Else
        afRight = apRight_Setting_Tbl(vData ,xIdx)
    End If
End Function
%>