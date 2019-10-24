<%
'************************************************************************
'*  ファイル名	: update_iPad.asp
'*  版数		: 001
'*  機能概要	: iPad用レイアウト
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 11.3.25 新規作成 by 鈴木
'*				: Rev 13.9.6  半角カンマ削除対応 by 土井
'************************************************************************
%>


<%
Sub asEditHTML_iPad()
'************************************************************************
'*  関数名		: asEditHTML_iPad()
'*  版数		: 001
'*  機能概要	: 検索データ表示HTML文作成(iPad向け)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 11.3.25 新規作成 by 鈴木
'************************************************************************
Dim apstrBackHtml	'HTML作成用
Dim apstrNextHtml	'HTML作成用
Dim xIdx

If CStr(agintPhase) = "1" Then 
	'HTML作成
	'ページ判定処理
	select case agintShokuzaiResult
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		apstrBackHtml=""
		apstrNextHtml=""
	case BUTTON_BACK
	'最後のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(2);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
		apstrNextHtml=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(2);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(1);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
	case BUTTON_NEXT
		apstrBackHtml=""
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(1);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
	end select
%>
	<body onload="parent.fraCommand.afKensakuDisOff();parent.fraCommand.afKoushinDisOff();">
	<center>
	<table WIDTH="1000px" height="30px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px">
		<td WIDTH="35%" align="right" valign="center">
			<%=apstrBackHtml%>&nbsp;</td>
		<td WIDTH="30%" align="center">
			<table WIDTH="100%" ALIGN="center" height="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0">
			<tr><td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglntShokuzaiCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for xIdx=1 to (clng(aglntShokuzaiCnt)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
					if xIdx = clng(agintRcdNum)/clng(agintHyoujiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aglntShokuzaiCnt)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
				</font></td></tr>
			</table>
		</td>
		<td width="15%" align="left" height="25px" valign="center">&nbsp;<%=apstrNextHtml%></td>
		<td width="*" align="left" height="25px" valign="center">
	<table>
	<tr>
		<td width="15px" bgcolor = "<%=ORDER_TABLE_FIELD%>"></td><td width="80px">通常発注分 </td>
		<td width="15px" bgcolor = "<%=PURCHASE_TABLE_SYUKKA%>"></td><td width="80px">週間発注分 </td>
	</tr>
	</table>
	</td>
	</tr>
	</table>
	</center>
<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmUpdate.hidPhase.value="1";
	frmUpdate.hidTourokuFlg.value="1";
	frmUpdate.hidKensakuHoukou.value=1;
	frmUpdate.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmUpdate.submit();
}
//-->
</script>
<% Else %>
<body onload="window.focus();">

<header class="global-header" style="margin-top:10px;">
	<table align="center" class="tbl_radius tbl_border">
	<tr>
		<td align="center" class="cell_header" width="100px"><font color="white">食材名</font></td>
		<td align="left"   class="cell_field"  width="400px"><% = cfSetSpace(agstrShokuzaiTbl(13,0)) %></td>
	</tr>
	</table>
</header>

<% End If %>
	<%
	'検索結果データ表示
	Call asKekkaTblHTML_iPad
	%>

</body>
</html>

<%
end sub
%>

<%
Sub asKekkaTblHTML_iPad()
'************************************************************************
'*  関数名		: Sub asKekkaTblHTML_iPad() 
'*  版数		: 001
'*  機能概要	: 登録/更新時のHTML文作成(iPad向け)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 11.3.25 新規作成 by 鈴木
'*				: Rev 13.9.6  半角カンマ削除対応 by 土井
'************************************************************************
	Dim xButtonDis
	Dim xMongonData
	Dim xMeishoFlg  '摘要名称フラグ(0:全食材データが名称表示なし 1:名称表示有)
	Dim xMongonFlg  '摘要文言フラグ(0:全食材データが文言表示なし 1:名称表示有)
	Dim xBgcolor    '項目背景色：発注予定/発注では色が違う
	Dim xGetFlg     '摘要名称1回目取得ﾌﾗｸﾞ(0:未取得 1:取得済)
	Dim xMongonDis  '摘要文言のdisabled制御変数

	xMeishoFlg = 0
	xMongonFlg = 0
	For xIdx=0 to ubound(agstrShokuzaiTbl,2)
		If CStr(agstrShokuzaiTbl(0,xIdx)) = "1" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then
			xMeishoFlg = 1
		End If
		If CStr(agstrShokuzaiTbl(0,xIdx)) = "2" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then
			xMongonFlg = 1
		End If
	Next
	If xMeishoFlg = 0 And xMongonFlg = 0 Then
		xButtonDis = "Disabled"
	Else
		xButtonDis = ""
	End If
%>
<div class="global-main">
	<form action="update.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
		<table align="center" class="tbl_radius tbl_border" width="100%">
	
		<tr>
			<% If CStr(agintPhase) = "1" Then %>
			<td align="center" class="cell_header" style="width:150px">食材名称</td>
			<% End If %>
			<td align="center" class="cell_header" style="width:150px">規格</td>
			<td align="center" class="cell_header" style="width:50px">納品日</td>
			<% If CStr(agintPhase) = "1" Then %>
			<td align="center" class="cell_header" style="width:50px">数量</td>
			<% End If %>
			<%If xMeishoFlg = 1 Then%>
			<td align="center" class="cell_header" style="width:80px">摘要名称</td>
			<% End If %>
			<%If xMongonFlg = 1 Then%>
			<td align="center" class="cell_header" style="width:100px">摘要文言</td>
			<% End If %>
			<% If CStr(agintPhase) = "1" Then %>
			<td align="center" class="cell_header" style="width:100px">仕入先名</td>
			<% End If %>
		</tr>
		<%
		xGetFlg = 0
		For xIdx=0 to ubound(agstrShokuzaiTbl,2)
			If CStr(agintPhase) = "1" Then
				If CStr(agstrShokuzaiTbl(19,xIdx)) = "H_発注予定F" Then
					xBgcolor = PURCHASE_TABLE_SYUKKA
				Else
					xBgcolor = ""
				End If
			Else
				xBgcolor = ""
			End If
				
			If agstrShokuzaiTbl(11,xIdx) <> "none" Then
		%>
		<tr class="cell_field2">
			<% If CStr(agintPhase) = "1" Then %>
			<td align="left">
				<% = cfSetSpace(agstrShokuzaiTbl(13,xIdx)) %>
			</td>
			<INPUT type="hidden" name="hidShokuzaiCd<%=xIdx%>" value="<%=agstrShokuzaiTbl(12,xIdx)%>">
			<% End If %>
			<td align="left">
				<% = cfSetSpace(agstrShokuzaiTbl(14,xIdx)) %>
			</td>
			<td align="center">
				<% = Format(cfSetSpace(agstrShokuzaiTbl(11,xIdx)),"mm/dd") %>
			</td>
			<INPUT type="hidden" name="hidNouhinbi<%=xIdx%>" value="<%=agstrShokuzaiTbl(11,xIdx)%>">
			<% If CStr(agintPhase) = "1" Then %>
			<td align="right">
				<% = cfSetSpace(agstrShokuzaiTbl(15,xIdx)) %>
			</td>
			<% End If %>
			<%
			If CStr(agstrShokuzaiTbl(0,xIdx)) <> "1" And CStr(agstrShokuzaiTbl(0,xIdx)) <> "3" Then
				aglntTekiyoNMCnt=0
			End If
			%>
			<%If xMeishoFlg = 1 Then%>
			<!-- 摘要名称 -->
			<td>
				<%If CStr(agstrShokuzaiTbl(0,xIdx)) = "1" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then%>
				<select size="1" id="txtTekiyoNM<%=xIdx%>" name="selGyouList" style="WIDTH:100%"
				 onchange="afTekiyoChg(<%=xIdx%>,this.selectedIndex);">
				<%
				Call afgetTekiyoNM(agstrShokuzaiTbl(8,xIdx),xIdx,xGetFlg)
				If agintTyoufukuFlg = 0 Then
					xGetFlg = 1
				End If
				'セレクトボックス作成
				Call csMakeList(agstrTekiyoNMM,1,2,agstrShokuzaiTbl(1,xIdx),True,aglntTekiyoNMCnt)
 				%>
				</select>
				<% Else %>
				<INPUT type="hidden" name="txtTekiyoNM<%=xIdx%>" value="">
				<% End If %>
			</td>
			<%End If%>
			<INPUT type="hidden" name="hidTekiyoCD<%=xIdx%>" value=<%=agstrShokuzaiTbl(1,xIdx)%>>
			<%
			If CStr(agstrShokuzaiTbl(0,xIdx)) = "2" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then
				xMongonData = agstrShokuzaiTbl(3,xIdx)
			Else
				xMongonData = ""
			End If
			'摘要区分"CD+文言"で摘要CDの選択がない場合、文言はDISABLED
			xMongonDis = ""
			If CStr(agstrShokuzaiTbl(0,xIdx)) = "3" And CStr(agstrShokuzaiTbl(1,xIdx)) = "0" Then
				xMongonDis = "disabled"
			End If
			%>
			<%If xMongonFlg = 1 Then%>
			<!-- 摘要文言 -->
			<td align="left">
				<%If CStr(agstrShokuzaiTbl(0,xIdx)) = "2" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then%>
					<INPUT type="text" name="txtMongon<%=xIdx%>" maxlength="60" style="width:100%;" 
					value="<%=xMongonData%>" <%=xMongonDis%>>
				<%Else%>
					<INPUT type="hidden" name="txtMongon<%=xIdx%>" value="">
				<%End If%>
			</td>
			<%End If%>
			<INPUT type="hidden" name="hidTekiyoNM<%=xIdx%>" value=<%=agstrShokuzaiTbl(2,xIdx)%>>
			<% If CStr(agintPhase) = "1" Then %>
			<td align="left">
				<% = cfSetSpace(agstrShokuzaiTbl(9,xIdx)) %>
			</td>
			<%End If%>
			<INPUT type="hidden" name="hidTekiyoK<%=xIdx%>" value=<%=agstrShokuzaiTbl(0,xIdx)%>>
			<INPUT type="hidden" name="hidTaishoTbl<%=xIdx%>" value=<%=agstrShokuzaiTbl(19,xIdx)%>>
		</tr>
		<%Else%>
		<INPUT type="hidden" name="hidTekiyoCD<%=xIdx%>" value=0>
		<INPUT type="hidden" name="hidTekiyoNM<%=xIdx%>" value="">
		<INPUT type="hidden" name="txtMongon<%=xIdx%>" value="">
		<INPUT type="hidden" name="hidTekiyoK<%=xIdx%>" value=<%=agstrShokuzaiTbl(0,xIdx)%>>
		<%End If%>
		<%Next%>
		</table>
			
		<% If CStr(agintPhase) <> "1" Then %>
		<table align="center" style="margin-top:10px;">
		<tr>
			<td width="150px">
				<!-- Rev 13.9.6 edit 半角カンマチェック追加 
				<input type="button" value="登録" style="height:35px;WIDTH:100%"
							onclick="javascript:if(confirm('登録しますか？')==false){return false;}else{if (afAddDateChk()){afSetDate('frmUpdate');frmUpdate.submit();}}"
								id="btnInsert" name="btnInsert" <%=xButtonDis%>>
				-->
				<input type="button" value="登録" style="height:35px;WIDTH:100%"
							onclick="javascript:if (afAddDateChk2()){if(confirm('登録しますか？')==false){return false;}else{if (afAddDateChk()){afSetDate('frmUpdate');frmUpdate.submit();}}}"
								id="Button1" name="btnInsert" <%=xButtonDis%>>
			</td>
			<td width="10px"></td>
			<td width="150px">
				<input type="button" value="入力リセット" style="height:35px;WIDTH:100%"
							 onclick="reset();" id="btnReset" name="btnReset" <%=xButtonDis%>>
			</td>
			<td width="10px"></td>
			<td width="150px">
				<input type="button" value="閉じる" style="height:35px;WIDTH:100%"
							onclick="parent.window.close();" id="btnClose" name="btnClose">
			</td>
		</tr>
		</table>
		<% End If%>
		
		<%'○○画面からの引継情報%>
		<INPUT type="hidden" name="hidPhase" value="0">	                                 <%'ﾌｪｰｽﾞ%>
		<INPUT type="hidden" name="hidTourokuFlg" value="">	                             <%'登録フラグ%>
		<INPUT type="hidden" name="hidTable" value="<%=agstrTable%>">	                 <%'テーブル名%>
		<INPUT type="hidden" name="hidSyokuzaiCd" value="">	                             <%'食材CD%>
		<INPUT type="hidden" name="hidSakuseiDate" value='<%=agstrSakuseiDate%>'>	     <%'作成日時%>
		<INPUT type="hidden" name="hidGyoCount" value=<%=ubound(agstrShokuzaiTbl,2)+1%>> <%'行数%>
		<INPUT type="hidden" name="hidMeishoFlg" value="<%=xMeishoFlg%>">	             <%'摘要名称フラグ%>
		<INPUT type="hidden" name="hidMongonFlg" value="<%=xMongonFlg%>">	             <%'摘要文言フラグ%>
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum %>">              <%'ﾚｺｰﾄﾞ番号%>
		<input type="hidden" name="hidKensakuHoukou" value="<%= agintKensakuHoukou%>">   <%'検索方向%>
		<input type="hidden" name="selKensu" value="<%= agintHyoujiKensu%>">             <%'検索方向%>
	</form>
</div>
<%
end sub
%>
