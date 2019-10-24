<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

Dim apblnTitle_ButtonFlag	'検索条件表示切替ボタンの有無
Dim apstrTitle_TableWidth	'タイトルの幅（検索領域+5pxくらい）
	apblnTitle_ButtonFlag = False
	apstrTitle_TableWidth = "90%"
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_MEISAI
		apblnTitle_ButtonFlag = (apintDefault_ErrCd = 0)
		apstrTitle_TableWidth = "98%"
		
	End Select

%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="<% = apstrTitle_TableWidth %>">
		<tr>
			<td style="width:300px;" nowrap>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
			<td style="width:80px" nowrap>
                <div class="GenzainoJikoku_Header">現在の時刻</div>
                <div class="GenzainoJikoku_Value"><%=Mid(apstrCurrentTime,12,5)%></div>
			</td>
            <!--科目指定された場合のみ表示-->
			<td id="KamokuShiteiBox" style="display:none;max-width:200px;width: auto !important;">
                <div class="KamokuShitei_Header">科目指定</div>
                <div class="KamokuShitei_Value NumKaigyo" id="idJokenKamoku"></div>
			</td>
			<td>
				<table  id="idHacchuJokenBox" style="display:none;">
				  <tr><td  class="KensakuJoken_Font" nowrap>【店舗名】</td>
				      <td  class="KensakuJoken_Font" nowrap>：</td>
				      <td  class="KensakuJoken_Font NumKaigyo" id="idJokenTepoName"></td>
				      <td  class="KensakuJoken_Font" nowrap>【<span  id="idJokenHidukeShiteiLbl"></span>指定】</td>
				      <td  class="KensakuJoken_Font" nowrap>：</td>
				      <td  class="KensakuJoken_Font" id="idJokenNouhinDate" nowrap></td>
				  </tr>
				  <tr><td  class="KensakuJoken_Font" nowrap>【部門名】</td>
				      <td  class="KensakuJoken_Font" nowrap>：</td>
				      <td  class="KensakuJoken_Font" id="idJokenBumonName" nowrap></td>
				      <td  class="KensakuJoken_Font" nowrap>【発注入力日】</td>
				      <td class="KensakuJoken_Font" nowrap>：</td>
				      <td  class="KensakuJoken_Font" id="idJokenHacchuDate" nowrap></td>
				  </tr>
				</table>
			</td>
			<td style="width:*">&nbsp; 
			</td>
		</tr>
		</table>
		<% Else %>
		<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
		<% End If %>
	</div>
</div>
