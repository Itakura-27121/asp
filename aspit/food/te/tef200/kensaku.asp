<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_Kensaku()
'*  機能概要　　: 検索画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xWidth

	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xWidth = "50px"
	Else
		'PC・タブレット
		xWidth = "80px"
	End If
%>
<form method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false;">

<table width="100%">

<tr><td>

<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	<tr>
		<td class="cell_header" width="<%=xWidth%>" nowrap>氏名</td>
		<td class="cell_field">（<%= aplngShainCd %>）<%= apstrShainName %></td>
	</tr>
	<tr>
		<td class="cell_header" nowrap>年月日</td>
		<td class="cell_field">
		<% Call asMakeHtml_YMD("From", apstrDateFrom) %>&nbsp;～&nbsp;
		<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then Response.Write "<br>"%>
		<% Call asMakeHtml_YMD("To", apstrDateTo) %>
		</td>
	</tr>
</table>

</td></tr>
<tr><td>

<table align="right">
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" alt="入力リセット">
		</td>
	</tr>
</table>

</td></tr>
</table>

	<%'検索条件保持用hidden%>
	<input type="hidden" id="idhidKigyoCode"  value="<%= aplngKigyoCd %>">
	<input type="hidden" id="idhidShainCode"  value="<%= aplngShainCd %>">
	<input type="hidden" id="idhidSelDateFrom">
	<input type="hidden" id="idhidSelDateTo">

</form>

<%
End Sub
%>

<%
Sub asMakeHtml_YMD(vKubun, vDefaultYMD)
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_YMD()
'*  機能概要　　: 日付HTML作成
'*  引数　　　　: vKubun      : 区分[From/To]
'*  　　　　　　: vDefaultYMD : 初期表示日付[yyyy/mm/dd]
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xYearFrom
Dim xYearTo
Dim xTitle

	If CStr(vKubun) = "From" Then
		xTitle = "年月日From"
	Else
		xTitle = "年月日To"
	End If

	xYearFrom = CLng(Left(cfSetDatetime(), 4)) - 1
	xYearTo   = CLng(Left(cfSetDatetime(), 4)) + 1
%>
	<select name="selYear<%=vKubun%>" id="idSelYear<%=vKubun%>" class="selNum4" onchange="afGetYoubi();">
<%	For xIdx = xYearFrom To xYearTo %>
		<option value="<%=xIdx%>"
		 <%If CLng(Left(vDefaultYMD,4)) = CLng(xIdx) Then Response.Write "selected"%>><%=xIdx%></option>
<%	Next %>
	</select>
	<label>年</label>
	<select name="selMonth<%=vKubun%>" id="idSelMonth<%=vKubun%>" class="selNum2" onchange="afGetYoubi();">
<%	For xIdx = 1 To 12 %>
		<option value="<%= Right("0" & xIdx, 2) %>"
		 <%If Mid(vDefaultYMD,6,2) = Right("0" & xIdx, 2) Then Response.Write "selected"%>><%= Right("0" & xIdx, 2) %></option>
<%	Next %>
	</select>
	<label>月</label>
	<select name="selDate<%=vKubun%>" id="idSelDate<%=vKubun%>" class="selNum2" onchange="afGetYoubi();">
<%	For xIdx = 1 To 31 %>
		<option value="<%= Right("0" & xIdx, 2) %>"
		 <%If Right(vDefaultYMD,2) = Right("0" & xIdx, 2) Then Response.Write "selected"%>><%= Right("0" & xIdx, 2) %></option>
<%	Next %>
	</select>
	<label>日</label>
	<font id="fntYoubi<%=vKubun%>"></font>
	&nbsp;
	<img src="<%= G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します"
	 onclick="csSetCalender('idSelYear<%=vKubun%>','idSelMonth<%=vKubun%>','idSelDate<%=vKubun%>','<%=xTitle%>','',afGetYoubi,'<%=xYearFrom%>','<%=xYearTo%>',100,250)">
<%
End Sub
%>