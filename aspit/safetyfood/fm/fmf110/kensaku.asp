<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2009/11/04 Ver 9.11.04 新規作成  by 池松
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報履歴</title>
</head>
<script language="JavaScript">
<!--

function selectRadio()
{
	for (i=0; i<frmKensaku.rdoDispMode.length; i++) {
		if (frmKensaku.rdoDispMode[i].checked && i==0 ) {
			frmKensaku.hidDispType.value = "All";
		} else if (frmKensaku.rdoDispMode[i].checked && i==1 ) {
			frmKensaku.hidDispType.value = "Change";
		}
	}
}

function asjSetData(jKind)
{
	if (jKind == "Year") {
		frmKensaku.hidselYear.value = frmKensaku.selSelectYear.value;
	} else if (jKind == "Month") {
		frmKensaku.hidselMonth.value = frmKensaku.selSelectMonth.value;
	} else if (jKind == "Date") {
		frmKensaku.hidselDate.value = frmKensaku.selSelectDate.value;
	}
}

//再表示ﾎﾞﾀﾝ押下時入力チェック
function asjInputCheckDate()
{
	if ((frmKensaku.selSelectYear.selectedIndex != 0) || (frmKensaku.selSelectMonth.selectedIndex != 0)  || (frmKensaku.selSelectDate.selectedIndex != 0) ) {
		//日付妥当性チェック
		<% csChkDate "frmKensaku.selSelectYear","frmKensaku.selSelectMonth","frmKensaku.selSelectDate" %>
	}
	
	// --- 連打禁止対応 ---
	// 非表示ボタンをdeisabledに設定
	frmKensaku.btnReDisplay.disabled = true;
	
	// meisai.asp側のボタン(次へ・前へ)
	parent.fraMeisai.document.frmMeisai.btnPrevious.disabled = true;
	parent.fraMeisai.document.frmMeisai.btnFuture.disabled = true;
	
	// コンボボックス
	parent.fraMeisai.document.frmMeisai.selMastaSelect.disabled = true;
	
	parent.fraKensaku.document.frmKensaku.submit();
}

//-->
</script>

<%	
	'メイン
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : sub asMain() 
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成 By 池松
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim xIdx
%>
<body onload="parent.fraKensaku.document.frmKensaku.submit();">
<form action="Meisai.asp" method="post" name="frmKensaku" target="fraMeisai">
<br>
<%If Trim(CStr(Request("hidOwnRegistFlg"))) = "1" Then%>
<%'自社登録商品情報画像を表示%>
<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap valign="middle">
			<img SRC="images/btnMyInput.gif" alt="自社登録商品" WIDTH="156" HEIGHT="36">
		</td>
	</tr>
</table>
<%End If%>
<%'***** 検索エリア *****%>
<table border="0" cellspacing="0" cellpadding="0" align="center">
<tr>
	<td>
		<table class="tbltitle" align="center">
		<tr>
			<td class="tdHead" width="70px" height="12px">
				<font class="font01">&nbsp;表示制御</font>
			</td>
			<td class="tdData" width="150px" height="12px">
				<input type="radio" name="rdoDispMode" id="rdoDispMode" value="Dispall" onclick="selectRadio()" checked>全項目
				<input type="radio" name="rdoDispMode" id="rdoDispMode" value="DispChange" onclick="selectRadio()">変更項目
			</td>
			<td class="tdHead" width="70px" height="12px">
				<font class="font01">&nbsp;日付指定</font>
			</td>
			<td class="tdData" width="210px" height="12px">
				<%'日付指定 年%>
				<select size="1" id="selSelectYear" name="selSelectYear" onChange="asjSetData('Year')" style="width:60px">
					<option value selected></option>
					<%For xIdx = CLng(Year(Date())) - 2 To CLng(Year(Date()))%>
						<%If Trim(CStr(Request("hidSelYear"))) = CStr(xIdx) Then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%Else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
						<%End If %>
					<%Next%>
				</select>年
				<%'日付指定 月%>
				<select size="1" id="selSelectMonth" name="selSelectMonth" onChange="asjSetData('Month')" style="width:45px">
					<option value selected></option>
					<%For xIdx = 1 To 12%>
						<%If Trim(CStr(Request("hidSelMonth"))) = CStr(xIdx) Then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%Else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
						<%End If %>
					<%Next%>
				</select>月
				<%'日付指定 日%>
				<select size="1" id="selSelectDate" name="selSelectDate" onChange="asjSetData('Date')" style="width:45px">
					<option value selected></option>
					<%For xIdx = 1 To 31%>
						<%If Trim(CStr(Request("hidSelDate"))) = CStr(xIdx) Then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%Else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
						<%End If %>
					<%Next%>
				</select>日
			</td>
		</tr>
		</table>
	</td>
	<td width="3"></td>
	<td>
		<table>
		<tr>		
			<td width="80px" height="12px" align="left" valign="top" border="none">
				<input type="button" value="再表示" id="btnReDisplay" name="btnReDisplay" 
					   style="width:70px;height:23px;background-color:tomato;color:white;" 
					   target="frmMeisai" 
					   onclick="asjInputCheckDate()"
					   disabled="true">
			</td>
		</tr>
		</table>
	</td>
</tr>	
<tr>
	<td>
		<table align="center" border="0">
		<tr>
			<td width="80px"></td>
			<td width="150px"></td>
			<td width="90px"></td>
			<td align="left" width="240px" style="font:9pt">
				※上記指定日前後の履歴表示が可能です。
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>
<input type="hidden" name="hidDispType"     id="hidDispType"     value="All">
<input type="hidden" name="hidGyosyaCd"     id="hidGyosyaCd"     value="<%=Request("hidGyosyaCd") %>">
<input type="hidden" name="hidMakerCd"      id="hidMakerCd"      value="<%=Request("hidMakerCd") %>">
<input type="hidden" name="hidMakerPrvCd"   id="hidMakerPrvCd"   value="<%=Request("hidMakerPrvCd") %>">
<input type="hidden" name="hidComItemCd"    id="hidComItemCd"    value="<%=Request("hidComItemCd") %>">
<input type="hidden" name="hidselYear"      id="hidselYear"      value="<%=Request("hidselYear") %>">
<input type="hidden" name="hidselMonth"     id="hidselMonth"     value="<%=Request("hidselMonth") %>">
<input type="hidden" name="hidselDate"      id="hidselDate"      value="<%=Request("hidselDate") %>">
<input type="hidden" name="hidOwnRegistFlg" id="hidOwnRegistFlg" value="<%=Request("hidOwnRegistFlg") %>">
<input type="hidden" name="hidflgSecretHin" id="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
<input type="hidden" name="hidflgSecretKak" id="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
</body>
</html>
<%
End Sub
%>
