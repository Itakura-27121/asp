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
		apstrTitle_TableWidth = "655px"
	Case P_CON_SHORI_MODE_PATTERN
		If Request("hidStep") <> 1 Then
			Select Case CStr(Request("hidPatternShoriMode"))
			Case "1"
				apstrTitleLabel = "(編集)"
			Case "2"
				apstrTitleLabel = "(複写)"
			Case "4"
				apstrTitleLabel = "(新規)"	
			Case Else
				apstrTitleLabel = ""
			End Select
		Else
			apstrTitleLabel = ""
		End If		
		apstrTitle = apstrTitle & apstrTitleLabel
		
		
	End Select

%>

<div class="divTitleBox1">
	<div class="divTitleBox2">
		<% If apblnTitle_ButtonFlag Then %>
		<table width="<% = apstrTitle_TableWidth %>">
		<tr>
			<td>
				<div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
			</td>
		</tr>
		</table>

		<% Else %>
		<div class="divTitleBox3" style="width:1000px;" nowrap>
<%
			Response.Write apstrTitle
			If apblnConst_DebugMode Then
				Response.Write "<span class=""forMessage"" style=""font-size:12px;"">★デバッグモード★</span>"
			End If
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_PATTERN And cfNullToDefault(Request("hidStep"),"1") <> "1" Then%>
			<div class="forMessage patternStatus">
<%				Select Case cfNullToDefault(Request("hidStep"),"1")
				Case "2"
					If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
						パターン設定完了まで残り
                        <span class="patternNum">３</span>
                        ステップ
<%					Else %>
                        パターン設定完了まで残り
                        <span class="patternNum">２</span>
                        ステップ
<%					End If 

				Case "3"
					If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
                        パターン設定完了まで残り
                        <span class="patternNum">２</span>
                        ステップ
<%					Else %>
                        パターン設定完了まで残り
                        <span class="patternNum">１</span>
                        ステップ					
<%					End If 
				Case "4"
					If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
                        パターン設定完了まで残り
                        <span class="patternNum">１</span>
                        ステップ	
<%					Else %>
                        更新を押してパターン設定完了です
<%					End If 
				Case "5"%>
					更新を押してパターン設定完了です
<%				End Select
%>
			</div>
<%			End If 
			If Not(IsNull(apstrSubTitle)) And apstrSubTitle <> "" Then
				Response.Write "<br /><span class=""spanSubTitle"">" & apstrSubTitle & "</span>"
			End If 
%>
			
		</div>

		<% End If %>
	</div>
</div>
