<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/quaritycommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : inquiry/inquiry.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 問い合わせ画面
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<title>株式会社トーホービジネスサービス：品質管理代行サービス　お問い合わせ</title>
</head>
<%
	Dim apstrCompanyNm
	Dim apstrTelNo
	Dim apstrMail
	Dim apstrKen()
	Dim apintKenCnt
		
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	'HTML作成
	call asEditHtml

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: HTML作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xIdx
Dim xOldBunrui
%>
<body leftmargin="30px">
<form action=sendMail.asp method="POST" name="frmInquiry" target="_self" onsubmit="return false">

<table width="740px">
	<tr>
		<td ><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">お問い合わせ</td>
		<td class="fontSubTitle" align="right" height="20px">
			<%=GCON_TELINQUIRY_COMPANY%>
		</td>
	</tr>
	<tr><td colspan=3>
	<table align="right">
			<td  align="right">
				<img src="../image/iconTel.gif" WIDTH="20" HEIGHT="20">
			</td>
			<td class="fontSubTitle" align="right">
				<%=GCON_TELINQUIRY_SECTION%>&nbsp;<%=GCON_TELINQUIRY_NO%>
			</td>
		</tr>
	</table></td></tr>
</table>

<table width="740px">
	<tr class="fontComment" height="30px"><td>
		下記内容を修正する場合は、「戻る」ボタンを、このまま送信する場合は「送信」ボタンを押してください。
	</td></tr>
	<tr>
		<td align="left"><hr width="740px" color="darkgray" style="border-style : dotted;"></td>
	</tr>	
</table>	
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>

<table width="740px" class="tblBase">
	<input type="hidden" name="rdoDoui" value="<%=request("rdoDoui")%>">	
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">名前</td>
		<td class="tdFieldYellow">
			<%=replace(request("txtName"),"""","")%>
			<input type="hidden" name="txtName" style="width:180px" maxlength="50" value="<%=cfEscape(request("txtName"))%>">			
		</td>
	</tr>
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">メールアドレス</td>
		<td class="tdFieldYellow">
			<%=request("txtMail")%>
			<input type="hidden" name="txtMail" style="width:500px" maxlength="50" value="<%=request("txtMail")%>">			
		</td>
	</tr>
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">メールアドレス再入力</td>
		<td class="tdFieldYellow">
			<%=request("txtMail2")%>
			<input type="hidden" name="txtMail2" style="width:500px" maxlength="50" value="<%=request("txtMail2")%>">			
		</td>
	</tr>
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">会社名</td>
		<td class="tdFieldYellow">
			<%=replace(request("txtCompanyNm"),"""","")%>
			<input type="hidden" name="txtCompanyNm" style="width:500px" maxlength="50" value="<%=cfEscape(request("txtCompanyNm"))%>">	
		</td>
	</tr>
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">電話番号</td>
		<td class="tdFieldYellow">
			<%=request("txtTel")%>
			<input type="hidden" name="txtTel" style="width:180px" maxlength="13" value="<%=request("txtTel")%>">			
		</td>
	</tr>				
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">郵便番号</td>
		<td class="tdFieldYellow">
			<%=request("txtZipCd1")%>-<%=request("txtZipCd2")%>
			<input type="hidden" style="width=50px" name="txtZipCd1" maxlength="3" value="<%=request("txtZipCd1")%>">
			<input type="hidden" style="width=60px" name="txtZipCd2" maxlength="4" value="<%=request("txtZipCd2")%>">
		</td>
	</tr>	
	<tr>
		<td class="tdHeadYellow" width="180px">ご住所</td>
		<td class="tdFieldYellow">
			<%=request("selKen")%><br>
			<%=cfEscape(request("txtAddress1"))%><br>
			<%=cfEscape(request("txtAddress2"))%>
			<input type="hidden" name="selKen" value="<%=request("selKen")%>"><br>
			<input type="hidden" name="txtAddress1" value="<%=cfEscape(request("txtAddress1"))%>">
			<input type="hidden"  name="txtAddress2"  value="<%=cfEscape(request("txtAddress2"))%>">
		</td>
	</tr>
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">ご質問のタイトル</td>
		<td class="tdFieldYellow">
			<%=cfEscape(request("txtTitle"))%>
			<input type="hidden" name="txtTitle" value="<%=cfEscape(request("txtTitle"))%>">
		</td>
	</tr>		
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">内容</td>
		<td class="tdFieldYellow">
			<%=replace(cfEscape(request("txtContent")),chr(13),"<br>")%>
			<input type="hidden" name="txtContent" value="<%=cfEscape(request("txtContent"))%>">
		</td>
	</tr>
	<tr height="25px">
		<td class="tdHeadYellow" width="180px">備考</td>
		<td class="tdFieldYellow">
			<%=replace(cfEscape(request("txtBiko")),chr(13),"<br>")%>
			<input type="hidden" name="txtBiko" value="<%=cfEscape(request("txtBiko"))%>">
		</td>
	</tr>	
</table>
<!--ボタン部-->
<table width="740px">
	<tr valign="bottom" height="40px" >
		<td></td>
		<td align="right">
			<img id ="imgBack" src="../image/btnBack.gif" width="100px" height="25px" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgBack,'btnBackOn')" onMouseOut="asjMouseEvent(imgBack,'btnBack')"
			onclick="frmInquiry.action='inquiry.asp';frmInquiry.submit()">
		</td>
		<td align="right" width="100px">
			<a onclick="frmInquiry.action='sendMail.asp';frmInquiry.submit()"style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgSend,'btnSendOn')" onMouseOut="asjMouseEvent(imgSend,'btnSend')">
				<img id ="imgSend" src="../image/btnSend.gif" width="100px" height="35px">
			</a>
		</td>
	</tr>
</table>
</form>
</body>
</html>
<script Language="JavaScript">
<!--
//住所検索サブウィンドウ表示
var subWin
function afjSearchAddress(){
	
	if (frmInquiry.txtZipCd1.value!=""){
		if (afChkNumber(frmInquiry.txtZipCd1)==false){return false}
	}
	if (frmInquiry.txtZipCd2.value!=""){
		if (afChkNumber(frmInquiry.txtZipCd2)==false){return false}
	}	

	if (frmInquiry.txtZipCd1.value=="" && frmInquiry.txtZipCd1.value==""){
		alert("郵便番号を入力してください");
		frmInquiry.txtZipCd1.focus();return false;
	}
	asjCloseWindow();	
	var url
	var option
	url = '../common/searchAddr.asp?hidZipCd1=' + frmInquiry.txtZipCd1.value + '&hidZipCd2=' + frmInquiry.txtZipCd2.value + '&hidform=frmInquiry';

	option = 'width=580,height=250,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)

}
//サブウィンドウクローズ
function asjCloseWindow(){
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}	
}

//数値チェック
function afChkNumber(vTextBox,vKeta){

	if (csFuncToHankaku(vTextBox)==false){return false;}
	var xTempNum = vTextBox.value; 
	vTextBox.value = cfChgStrToNum(vTextBox.value);
	if (vTextBox.value == 'null'){
		vTextBox.value = xTempNum;
		alert("正しい値を入力して下さい");
		vTextBox.focus();
		return false;
	}
	if (csFuncIsNumeric2(vTextBox,vKeta,0)==false){return false};
	vTextBox.value=xTempNum.replace(",","").replace(".","")
	return true;
}
//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}


<% 
call csFuncIsBlank 
call csFuncChkLength
call csFuncToHankaku
call csFuncIsNumeric2
call csFuncToHankakuKana
call csFuncChkZenkaku
call csMailAddChk
call csFuncChkTelNo
%>

//-->
</script>
<%'JAVA SCRIPT
call cfChgStrToNum
call cfFormatNumber
%>
</body>
</html>
<%
end sub
%>

<%
sub asEditErrorHtml(byval vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>