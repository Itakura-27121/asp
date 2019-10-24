<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/07/14 Rev6.7.19 新規作成 by 安倍
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<%
	Dim apstrSyokuzaiTbl()		'企業食材格納配列
	Dim aplngSyokuzaiCnt		'企業食材データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
	Dim aplngKigyoCd			'企業CD
	Dim aplngUserCd				'ユーザID
	Dim apintKihonSyokuzaiCd	'基本食材CD
	Dim apstrKihonSyokuzaiNm	'基本食材名称
	Dim apintKihonDaibunruiCd	'基本食材大分類CD
	Dim apstrKihonDaibunruiNm	'基本食材大分類名称
	Dim apintKihonTyubunruiCd	'基本食材中分類CD
	Dim apstrKihonTyubunruiNm	'基本食材中分類名称
	Dim apintKihonTaniCd		'基本食材調理単位CD
	Dim apstrKihonTaniNm		'基本食材調理単位名称
	Dim apintDaibunruiCd		'絞込条件 大分類CD
	Dim apintTyubunruiCd		'絞込条件 中分類CD
	Dim apstrSyokuzaiCdFrom		'絞込条件 食材ｺｰﾄﾞFrom
	Dim apstrSyokuzaiCdTo		'絞込条件 食材ｺｰﾄﾞTo
	Dim apstrSyokuzaiKana		'絞込条件 食材名称
	Dim apintSentaku			'絞込条件 選択
	Dim apintShiborikomiKensu	'絞込条件 件数
	Dim apintSort				'絞込条件 ソート順

	Call cfFormatNumber
	Call cfChgStrToNum
	'メイン
	call asMain

Sub asMain()
	Dim apstrPhase

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	' 処理対象基本食材のデータを取得
	apintKihonSyokuzaiCd = Request("hidKihonSyokuzaiCd")
	apstrKihonSyokuzaiNm = Request("hidKihonSyokuzaiNm")
	apintKihonDaibunruiCd = Request("hidKihonDaibunruiCd")
	apstrKihonDaibunruiNm = Request("hidKihonDaibunruiNm")
	apintKihonTyubunruiCd = Request("hidKihonTyubunruiCd")
	apstrKihonTyubunruiNm = Request("hidKihonTyubunruiNm")
	apintKihonTaniCd = Request("hidKihonTaniCd")
	apstrKihonTaniNm = Request("hidKihonTaniNm")

	' 絞込み条件を取得
	apintDaibunruiCd = Request("hidDaibunruiCd")
	apintTyubunruiCd = Request("hidTyubunruiCd")
	apstrSyokuzaiCdFrom = Request("hidSyokuzaiCdFrom")
	apstrSyokuzaiCdTo = Request("hidSyokuzaiCdTo")
	apstrSyokuzaiKana = Request("hidSyokuzaiKana")
	apintSentaku = Request("hidSentakuChk")
	apintShiborikomiKensu = Request("hidShiborikomiKensu")
	apintSort = Request("hidSort")

	apstrPhase = Request("hidPhase")
	aplngKigyoCd = Session("wk_ComCd")
	aplngUserCd = Session("LogonID")					'ユーザID

	Select Case apstrPhase
		Case 0
			' 食材一覧表示
			Call asMeisaiHTML
		Case 1
			'更新終了
			If (asKoushin) Then
				Call asDispHtml(1)
			End If
		Case 2
			'更新して次のページを表示
			If (asKoushin) Then
				Call asMeisaiHTML
			End If
	End Select
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/14 Rev6.7.19 新規作成 by 安倍
'************************************************************************
	Dim xStr
	Dim apCdFrom
	Dim apCdTo
	Dim apName

	aplngRecNum = Request("hidRecNum")

	xStr = "select M_企業食材.企業食材CD, M_企業食材.企業食材名称 "
	xStr = xStr & ", case when M_基本食材選択.企業CD is null then 0 else 1 end as 選択 "
	xStr = xStr & ", isnull(M_基本食材選択.調理倍率, M_企業食材.調理倍率) as 調理倍率 "
	xStr = xStr & ", isnull(M_基本食材選択.優先順位, '99') as 優先順位 "
	xStr = xStr & ", case when M_企業食材.半製品区分 = 1 then M_企業食材.本部在庫単位 else M_業者企業食材.単価単位 end "
	xStr = xStr & ", M_単位.単位名称 "
	xStr = xStr & " from M_企業食材 left join ("
	xStr = xStr & " select * from M_基本食材選択 where 企業CD = " & aplngKigyoCd
	xStr = xStr & " and 基本食材CD = '" & apintKihonSyokuzaiCd & "' "
	xStr = xStr & " ) as M_基本食材選択 on "
	xStr = xStr & " M_企業食材.企業CD = M_基本食材選択.企業CD "
	xStr = xStr & " and M_企業食材.企業食材CD = M_基本食材選択.企業食材CD "
	xStr = xStr & " left join (select * from M_業者企業食材 where 企業CD = " & aplngKigyoCd & ") as M_業者企業食材 on "
	xStr = xStr & " M_企業食材.企業CD = M_業者企業食材.企業CD "
	xStr = xStr & " and M_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
	xStr = xStr & " and ("
	xStr = xStr & " 	case when M_企業食材.新仕入先開始日 < '" & Format(now, "YYYY/MM/DD") & "' "
	xStr = xStr & " 	then M_企業食材.旧食材ID "
	xStr = xStr & " 	else case when M_企業食材.新仕入先開始日 = '9999/99/99' "
	xStr = xStr & " 	then M_企業食材.旧食材ID else M_企業食材.新食材ID end "
	xStr = xStr & " 	end = M_業者企業食材.食材ID "
	xStr = xStr & " ) "
	xStr = xStr & " left join M_単位 on "
	xStr = xStr & " case when M_企業食材.半製品区分 = 1 then M_企業食材.本部在庫単位 else M_業者企業食材.単価単位 end = M_単位.単位CD "
	xStr = xStr & " where M_企業食材.企業CD = " & aplngKigyoCd
	' 半製品は除外
	xStr = xStr & " and M_企業食材.半製品区分 = 0 "
	If CStr(apintDaibunruiCd) <> "NOSELECT" And CStr(apintDaibunruiCd) <> "" And CStr(apintDaibunruiCd) <> "0" Then
		xStr = xStr & " and M_企業食材.大分類CD = " & CStr(apintDaibunruiCd)
	End If
	If CStr(apintTyubunruiCd) <> "NOSELECT" And CStr(apintTyubunruiCd) <> "" And CStr(apintTyubunruiCd) <> "0" Then
		xStr = xStr & " and M_企業食材.中分類CD = " & CStr(apintTyubunruiCd)
	End If
	If CStr(apstrSyokuzaiCdFrom) <> "" Then
		xStr = xStr & " and M_企業食材.企業食材CD >= '" &  apstrSyokuzaiCdFrom & "' "
	End If
	If CStr(apstrSyokuzaiCdTo) <> "" THen
		xStr = xStr & " and M_企業食材.企業食材CD <= '" & apstrSyokuzaiCdTo & "' "
	End If
	If CStr(apstrSyokuzaiKana) <> "" Then
		xStr = xStr & " and M_企業食材.企業食材名称 like '%" & apstrSyokuzaiKana & "%' "
	End If
	
	Select Case apintSentaku
		Case 1	' 選択分のみ
			xStr = xStr & " and M_基本食材選択.企業CD is not null "
		Case 2	' 未選択分のみ
			xStr = xStr & " and M_基本食材選択.企業CD is null "
	End Select
	xStr = xStr & " order by "
	If CStr(apintSort) = "1" Then
		xStr = xStr & " case when M_基本食材選択.優先順位 = 0 then 999 else "
		xStr = xStr & " case when M_基本食材選択.優先順位 is null then 999 else M_基本食材選択.優先順位 end end, "
	End If
	xStr = xStr & " M_企業食材.企業食材CD "

	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),apintShiborikomiKensu,aplngRecNum,aplngSyokuzaiCnt,apstrSyokuzaiTbl,true)

	Select Case apstrResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し
			Call asDispHtml(2)
		Case SQL_NG
			'エラー
			Call asDispHtml(99)
		Case Else
			Call asMeisaiMakeHTML()
	End Select
End Sub
%>

<%
Sub asMeisaiMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/14 Rev6.7.19 新規作成 by 安倍
'************************************************************************
	Dim btnNext
	Dim btnBack
	Dim xIdx
	DIm apstrCheck
	Dim apstrYusen

%>	
<body>
	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidSentakuChk" value=<% = apintSentaku %>>
		<input type="hidden" name="hidKihonSyokuzaiCd" value="<%= apintKihonSyokuzaiCd %>">
		<input type="hidden" name="hidKihonSyokuzaiNm" value="<%= apstrKihonSyokuzaiNm %>">
		<input type="hidden" name="hidKihonDaibunruiCd" value="<%= apintKihonDaibunruiCd %>">
		<input type="hidden" name="hidKihonDaibunruiNm" value="<%= apstrKihonDaibunruiNm %>">
		<input type="hidden" name="hidKihonTyubunruiCd" value="<%= apintKihonTyubunruiCd %>">
		<input type="hidden" name="hidKihonTyubunruiNm" value="<%= apstrKihonTyubunruiNm %>">
		<input type="hidden" name="hidKihonTaniCd" value="<%= apintKihonTaniCd %>">
		<input type="hidden" name="hidKihonTaniNm" value="<%= apstrKihonTaniNm %>">
		<input type="hidden" name="hidSyokuzaisakiCnt" value=<% = aplngSyokuzaiCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrSyokuzaiTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aplngRecNum %>">
		<input type="hidden" name="hidSyokuzaiCdFrom" value="<% = apstrSyokuzaiCdFrom %>"> 
		<input type="hidden" name="hidSyokuzaiCdTo" value="<% = apstrSyokuzaiCdTo %>">  
		<input type="hidden" name="hidSyokuzaiKana" value="<% = apstrSyokuzaiKana %>"> 
		<input type="hidden" name="hidDaibunruiCd" value="<%= apintDaibunruiCd %>">
		<input type="hidden" name="hidTyubunruiCd" value="<%= apintTyubunruiCd %>">
		<input type="hidden" name="hidShiborikomiKensu" value="<%= apintShiborikomiKensu %>">
		<input type="hidden" name="hidSort" value="<%= apintSort %>">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%" align="center">
	<tr align="center">
		<td NOWRAP align="center" valign="top">
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="22px">
			<td width="100px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">大分類</font></td>
<%		If Trim(CStr(apstrKihonDaibunruiNm)) <> "" Then %>
			<td width="420px" bgcolor=<% = MASTER_TABLE_FIELD %>><%= apstrKihonDaibunruiNm %></td></tr>
<%		Else %>
			<td width="420px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</td></tr>
<%		End If %>
		<tr height="22px">
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">中分類</font></td>
<%		If Trim(CStr(apstrKihonTyubunruiNm)) <> "" Then %>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>><%= apstrKihonTyubunruiNm %></td></tr>
<%		Else %>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</td></tr>
<%		End If %>
		<tr height="22px">
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">基本食材名</font></td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>><%= apstrKihonSyokuzaiNm %></td></tr>
		<tr height="22px">
			<td bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">調理単位</font></td>
			<td bgcolor="<%= MASTER_TABLE_FIELD %>"><%= apstrKihonTaniNm %></td></tr>
		</table>
<%
	Select Case apstrResult
		Case BUTTON_NONE
			btnBack="disabled"
			btnNext="disabled"
		Case BUTTON_NEXT
			btnBack="disabled"
			btnNext=""
		Case BUTTON_BACK
			btnBack=""
			btnNext="disabled"
		Case BUTTON_BOTH
			btnBack=""
			btnNext=""
	End Select
%>
		<input type="hidden" name="hidPageHoukou">
		<table align="center" border="0" cellPadding="0" cellSpacing="0">
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="if(afCheckData() == true){frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();}" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();" id="button1" name="button1" <%=btnNext%>></td>
			<td width="85px">
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="if(afCheckData() == true){frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();}" id="button1" name="button1" <%=btnNext%>></td></tr>
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="if(afCheckData() == true){frmKoushin.hidPhase.value=1;frmKoushin.submit();}" id="button1" name="button1"></td>
			<td width="85px">
				<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1"></td>
			<td width="85px">
				<input type="button" value="全選択" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="zensentaku();" id="button2" name="button2"></td>
			<td width="85px">
				<input type="button" value="選択解除" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="zensentaku_off();" id="button2" name="button2"></td></tr>
		</table>

		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td height="22px" colspan="6">
				<font color="white">件数：</font>
				<font color="white"><strong><%= aplngSyokuzaiCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selMeisaiPage" style="width:40px; text-align:right;"
					onchange="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=1;frmKoushin.hidRecNum.value=<%=CInt(apintShiborikomiKensu)%> * (this.value - 2);frmKoushin.submit();">
<%			For xIdx = 1 To (aplngSyokuzaiCnt + CInt(apintShiborikomiKensu) - 1) \ CInt(apintShiborikomiKensu) %>
<%				If CInt(aplngRecNum / CInt(apintShiborikomiKensu) + 1) = CInt(xIdx) Then %>
					<option value="<%= xIdx %>" selected><%= xIdx %></option>
<%				Else %>
					<option value="<%= xIdx %>"><%= xIdx %></option>
<%				End If %>
<%			Next %>
				</select>
				<font color="white">ページ / </font>
				<font color="white"><strong><%= (aplngSyokuzaiCnt + CInt(apintShiborikomiKensu) - 1) \ CInt(apintShiborikomiKensu) %></strong></font>
				<font color="white">ページ）</font>
			</td>
		</tr>
		<tr height="22px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<td width="100px" align="center"><font color="white">食材コード</font></td>
			<td width="220px" align="center"><font color="white">食材名称</font></td>
			<td width="40px" align="center"><font color="white">選択</font></td>
			<td width="60px" align="center"><font color="white">単価単位</font></td>
			<td width="80px" align="center"><font color="white">調理倍率</font></td>
			<td width="80px" align="center"><font color="white">優先順位</font></td></tr>

<%	For xIdx=0 to ubound(apstrSyokuzaiTbl,2) %>
		<tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<td align="right"><% = apstrSyokuzaiTbl(0,xIdx) %>
				<input type="hidden" name="hidSyokuzaiCd" value="<% = apstrSyokuzaiTbl(0,xIdx) %>"></td>
			<td align="left"><% = apstrSyokuzaiTbl(1,xIdx) %></td>
<%			If apstrSyokuzaiTbl(2, xIdx) = "1" Then
				apstrCheck = "checked"
			Else
				apstrCheck = ""
			End If
			If apstrSyokuzaiTbl(4, xIdx) = "99" Then
				apstrYusen = ""
			Else
				apstrYusen = apstrSyokuzaiTbl(4, xIdx)
			End If
%>			<td align="center">
				<INPUT type="checkbox" name="chkSentaku" value="<% = apstrSyokuzaiTbl(0,xIdx) %>" <%=apstrCheck%>></td>
			<td align="left"><%= apstrSyokuzaiTbl(6, xIdx) %></td>
			<td>
				<input type="text" name="txtTyouriBairitu" style="width:100%; text-align:right" maxlength="11" value="<%=FormatNumber(apstrSyokuzaiTbl(3,xIdx), 3)%>">
			<td>
				<input type="text" name="txtYusenJyuni" style="width:100%; text-align:right" maxlength="2" value="<%=apstrYusen%>"></td>
		</tr>
<%	Next %> 
		</table>
	</form></td></tr></table>
	
<script Language="JavaScript">
<!--
//全選択
function zensentaku()
{
<%	If Ubound(apstrSyokuzaiTbl,2)=0 Then	%>
		frmKoushin.chkSentaku.checked=true;
<%	Else	%>
	var jIdx;
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		frmKoushin.chkSentaku[jIdx].checked=true;
	}
<%	End If	%>
}
//全選択解除
function zensentaku_off()
{
<%	If Ubound(apstrSyokuzaiTbl,2)=0 Then	%>
		frmKoushin.chkSentaku.checked=false;
<%	Else	%>
	var jIdx;
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		frmKoushin.chkSentaku[jIdx].checked=false;
	}
<%	End If	%>
}
<%	Call csFuncIsBlank
	Call csFuncIsNumeric
	Call csFuncIsNumeric2 %>
// 更新データチェック
function afCheckData() {
<%	Dim apIdx %>
<%	If UBound(apstrSyokuzaiTbl, 2) = 0 Then %>
		if(frmKoushin.chkSentaku.checked == true) {
			// 調理倍率未入力チェック
			if(csFuncIsBlank(frmKoushin.txtTyouriBairitu, "調理倍率") == false){return false;}
			// 調理倍率数値チェック(数値6桁,小数点以下3桁)
			frmKoushin.txtTyouriBairitu.value = cfChgStrToNum(frmKoushin.txtTyouriBairitu.value);
			if(csFuncIsNumeric2(frmKoushin.txtTyouriBairitu, 6, 3) == false){return false;}
			if(frmKoushin.txtTyouriBairitu.value <= 0){
				alert("調理倍率には0以下の値は設定できません");
				cfFormatNumber(frmKoushin.txtTyouriBairitu, 6, 3);
				frmKoushin.txtTyouriBairitu.focus();
				return false;
			}
			// 優先倍率チェック(未入力も許可する)
			if(frmKoushin.txtYusenJyuni.value != ""){
				if(csFuncIsNumeric(frmKoushin.txtYusenJyuni) == false){return false;}
				if(frmKoushin.txtYusenJyuni.value < 1) {
					alert("優先順位は1以上99以下の範囲で入力してください");
					frmKoushin.txtYusenJyuni.focus();
					return false;
				}
			}
		}
<%	Else %>
<%		For apIdx = 0 To UBound(apstrSyokuzaiTbl, 2) %>
			// 選択にチェックがされている項目のみ判定処理を行う
			if(frmKoushin.chkSentaku[<%=apIdx%>].checked == true){
				// 調理倍率未入力チェック
				if(csFuncIsBlank(frmKoushin.txtTyouriBairitu[<%=apIdx%>], "調理倍率") == false){return false;}
				// 調理倍率数値チェック(数値6桁,小数点以下3桁)
				frmKoushin.txtTyouriBairitu[<%=apIdx%>].value = cfChgStrToNum(frmKoushin.txtTyouriBairitu[<%=apIdx%>].value);
				if(csFuncIsNumeric2(frmKoushin.txtTyouriBairitu[<%=apIdx%>], 6, 3) == false){return false;}
				if(frmKoushin.txtTyouriBairitu[<%=apIdx%>].value <= 0){
					alert("調理倍率には0以下の値は設定できません");
					cfFormatNumber(frmKoushin.txtTyouriBairitu[<%=apIdx%>], 6, 3);
					frmKoushin.txtTyouriBairitu[<%=apIdx%>].focus();
					return false;
				}
				// 優先倍率チェック(未入力も許可する)
				if(frmKoushin.txtYusenJyuni[<%=apIdx%>].value != ""){
					if(csFuncIsNumeric(frmKoushin.txtYusenJyuni[<%=apIdx%>]) == false){return false;}
					if(frmKoushin.txtYusenJyuni[<%=apIdx%>].value < 1) {
						alert("優先順位は1以上99以下の範囲で入力してください");
						frmKoushin.txtYusenJyuni[<%=apIdx%>].focus();
						return false;
					}
				}
			}
<%		Next %>
<%	End If %>

	return true;
}
//-->
</script>
	</body>
	</html>
<%
End Sub
%>

<%
Function asKoushin()
'************************************************************************
'*  関数名　　: Function asKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/14 Rev6.7.19 新規作成 by 安倍
'************************************************************************
	Dim apstrTemp
	Dim apstrSyokuzaiCd
	Dim apstrChkNm
	Dim apstrTyouri
	Dim apstrYusen
	Dim xIdx
	Dim xJdx
	Dim aplngRecCnt
	Dim apintTyori
	Dim apintYusen

	On Error Resume Next
	asKoushin=false

	'基本食材マスタに対象データが存在するかチェック
	xStr = "select 基本食材CD from M_基本食材 where 企業CD = " & aplngKigyoCd 
	xStr = xStr & " and 基本食材CD = '" & apintKihonSyokuzaiCd & "' "
	If cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS Then
		Call asDispHtml(3)
		Exit Function
	End If

	If cfConnectDatabase = false Then
		Call asDispHtml(99)
		Exit Function
	End If

	objConn.BeginTrans

	' 対象企業食材CD文字列を作成
	apstrSyokuzaiCd = Split(Request("hidSyokuzaiCd"), ",")
	apstrTemp = "'" &  apstrSyokuzaiCd(0) & "'"
	For xIdx = 1 To UBound(apstrSyokuzaiCd)
		apstrTemp = apstrTemp & ",'" & Trim(CStr(apstrSyokuzaiCd(xIdx))) & "'"
	Next

	'対象基本食材から基本食材選択マスタのデータ削除
	xStr = "delete from M_基本食材選択 "
	xStr = xStr & " where 企業CD = " & aplngKigyoCd
	xStr = xStr & " and 基本食材CD = '" & apintKihonSyokuzaiCd & "' "
	xStr = xStr & " and 企業食材CD in (" & apstrTemp & ") "
	objConn.execute xStr,aplngRecCnt
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		Call asDispHtml(99)
		Exit Function
	End If

	apstrTemp = ""
	apstrChkNm = Split(Request("chkSentaku") ,",")
	apstrTyouri = Split(Request("txtTyouriBairitu"), ",")
	apstrYusen = Split(Request("txtYusenJyuni"), ",")

	'基本食材選択マスタにデータ登録
	For xIdx=0 To Ubound(apstrChkNm)
		For xJdx=0 To UBound(apstrSyokuzaiCd)
			If Trim(CStr(apstrChkNm(xIdx))) = Trim(CStr(apstrSyokuzaiCd(xJdx))) Then
				'企業食材マスタのデータ存在確認
				xStr = " select 企業食材CD from M_企業食材 where 企業CD = " & aplngKigyoCd
				xStr = xStr & " and 企業食材CD = '" & Trim(CStr(apstrChkNm(xIdx))) & "' "
				If cfGetSearchData(xStr,apstrTemp,false) = SQL_SUCCESS Then
					apintTyori = Trim(CStr(apstrTyouri(xJdx)))
					If CStr(apintTyori) = "" Then
						apintTyori = "0.00"
					End If
					apintYusen = Trim(CStr(apstrYusen(xJdx)))
					If CStr(apintYusen) = "" Then
						apintYusen = "99"
					End If

					'登録
					xStr = "insert into M_基本食材選択(企業CD, 基本食材CD, 企業食材CD, 調理倍率, 優先順位, ﾕｰｻﾞID, 更新日付) "
					xStr = xStr & " values ("
					xStr = xStr & aplngKigyoCd & ", '" & apintKihonSyokuzaiCd & "' "
					xStr = xStr & ", '" & Trim(CStr(apstrChkNm(xIdx))) & "' "
					xStr = xStr & ", " & apintTyori & ", " & apintYusen
					xStr = xStr & ", '" & aplngUserCd & "', '" & cfSetDatetime & "') "

					' 直前までに発生しているエラーをクリア
					on error goto 0
					objConn.execute xStr, aplngRecCnt
					If ERR.NUMBER = 0 Then
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Else
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						objConn.RollbackTrans
						Call asDispHtml(99)
						Exit Function
					End If
				End If
			End If
		Next
	Next

	objConn.CommitTrans
	Call cfCloseDatabase
	asKoushin=true
End function
%>

<%
Sub asDispHtml(pPhase)
'************************************************************************
'*  関数名　　: asDispHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/14 Rev6.7.19 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	Select Case pPhase
		Case 1
			xMsg = "更新が終了しました"
		Case 2
			xMsg = "検索データがありませんでした"
		Case 3
			xMsg = "基本食材コード『" & apintKihonSyokuzaiCd & "』が削除されています"
		Case Else
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<font color="red"><b><%=xMsg%></b></font>
		<input type="hidden" name="hidErr" value="<%=err.Description%>"></td></tr>
	</table>
</body>
</html>
<%	
End sub
%>

