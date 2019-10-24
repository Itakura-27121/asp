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

	'マスタより問い合わせ先取得
	if afGetMaster() = false then
		exit sub
	end if

	'都道府県取得
	if cfGetKen() = false then
		exit sub
	end if

	'HTML作成
	call asEditHtml

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetMaster()
'************************************************************************
'*  関数名　　: afGetMaster() 
'*  機能概要　: マスタより問い合わせ先取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
	afGetMaster = false
		
	'FAQ分類
	xSql = "select 個人情報URL "
	xSql = xSql & "from M_品質管理 "
	xSql = xSql & "where Rec_Key=1 "

	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetMaster(inquiry.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_inquiry")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("品質管理マスタが登録されていません（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS
		apstrMail=xTemp(0,0)
	end select
	
	afGetMaster = true

end function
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
<form action="check.asp" method="POST" name="frmInquiry" target="_self" onsubmit="return false">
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
	<tr class="fontComment" height="40px"><td>
		弊社サービスに関するご質問・ご相談などありましたら、お電話、または以下のフォームにご記入の上、送信ください。<br>
		担当の者よりお返事させていただきます。
	</td></tr>
	<tr>
		<td align="left"><hr width="740px" color="darkgray" style="border-style : dotted;"></td>
	</tr>	
</table>	
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>

<table width="740px" class="tblBase">
	<tr>
		<td class="tdHeadYellow" width="180px">個人情報取扱</td>
		<td class="tdHeadYellow">
			<%if trim(request("rdoDoui"))="1" then%>
				<input type="checkbox" name="rdoDoui" value="1" checked>
			<%else%>
				<input type="checkbox" name="rdoDoui" value="1">		 
			<%end if%>
			同意して入力&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="button" name="btnPrivale" value="個人情報のお取扱について"
			 onclick="javascript:w=window.open('<%=apstrMail%>','','status=1,toolbar=1,scrollbars=1,width=850,location=1,menubar=1,directories=1,resizable=1');w.focus();">			
		</td>
	</tr>
	<tr>
		<td class="tdHeadYellow" width="180px">名前</td>
		<td class="tdHeadYellow">
			<input type="text" name="txtName" style="width:180px" maxlength="50" value="<%=request("txtName")%>">			
		</td>
	</tr>
	<tr>
		<td class="tdHeadYellow" width="180px">メールアドレス</td>
		<td class="tdHeadYellow">
			<input type="text" name="txtMail" style="width:500px" maxlength="50" value="<%=request("txtMail")%>">			
		</td>
	</tr>
	<tr>
		<td class="tdHeadYellow" width="180px">メールアドレス再入力</td>
		<td class="tdHeadYellow">
			<input type="text" name="txtMail2" style="width:500px" maxlength="50" value="<%=request("txtMail2")%>">			
		</td>
	</tr>
	<tr>
		<td class="tdHeadYellow" width="180px">会社名</td>
		<td class="tdHeadYellow">
			<input type="text" name="txtCompanyNm" style="width:500px" maxlength="50" value="<%=request("txtCompanyNm")%>">	
		</td>
	</tr>
	<tr>
		<td class="tdHeadYellow" width="180px">電話番号</td>
		<td class="tdHeadYellow">
			<input type="text" name="txtTel" style="width:180px" maxlength="13" value="<%=request("txtTel")%>">			
		</td>
	</tr>				
	<tr>
		<td class="tdHeadYellow" width="180px">郵便番号</td>
		<td class="tdHeadYellow">
			<input type="text" style="width=50px" name="txtZipCd1" maxlength="3" value="<%=request("txtZipCd1")%>">－
			<input type="text" style="width=60px" name="txtZipCd2" maxlength="4" value="<%=request("txtZipCd2")%>">
			<input type="button" style="width=50px" name="btnZipSearch" value="検索" onclick="afjSearchAddress()">
		</td>
	</tr>	
	<tr>
		<td class="tdHeadYellow" width="180px">ご住所</td>
		<td class="tdHeadYellow">
			<select style="width=100px" name="selKen">
				<%call csMakeList(apstrKen,1,1,request("selKen"),false,apintKenCnt)%>
			</select>
			<br>
			<input type="text" style="width=500px" name="txtAddress1" maxlength="100" value="<%=request("txtAddress1")%>"><br>
			<input type="text" style="width=500px" name="txtAddress2" maxlength="100" value="<%=request("txtAddress2")%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadYellow" width="180px">ご質問のタイトル</td>
		<td class="tdHeadYellow">
			<input type="text" name="txtTitle" style="width:500px" maxlength="50" value="<%=request("txtTitle")%>">
		</td>
	</tr>		
	<tr>
		<td class="tdHeadYellow" width="180px">内容</td>
		<td class="tdHeadYellow">
			<textarea name="txtContent" style="width:500px;height:130px" maxlength="500"><%=request("txtContent")%></textarea>		
		</td>
	</tr>
	<tr>
		<td class="tdHeadYellow" width="180px">備考</td>
		<td class="tdHeadYellow">
			<textarea name="txtBiko" style="width:500px;height:70px" maxlength="200"><%=request("txtBiko")%></textarea>
		</td>
	</tr>	
</table>
<!--ボタン部-->
<table width="740px">
	<tr valign="bottom" height="40px" >
		<td></td>
		<td align="right">
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" onclick="reset()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
			<a onclick="afjClkConfirm();" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgConfirm,'btnConfirmOn')" onMouseOut="asjMouseEvent(imgConfirm,'btnConfirm')">
				<img id="imgConfirm" src="../image/btnConfirm.gif" width="100px" height="35px">
			</a>
		</td>
	</tr>
</table>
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
function afjClkConfirm(){

	if (frmInquiry.rdoDoui.checked==false){
		alert("[個人情報のお取扱について]をご確認後、[同意して入力]にチェックを入れてください");return false;
	}
	if (csFuncIsBlank(frmInquiry.txtName,"名前")==false){return false};
	if (csFuncChkLength(frmInquiry.txtName,50)==false){return false};	

	if (csFuncIsBlank(frmInquiry.txtMail,"メールアドレス")==false){return false};
	if (csMailAddChk(frmInquiry.txtMail,"メールアドレス")==false){frmInquiry.txtMail.focus();return false};
	if (csFuncChkLength(frmInquiry.txtMail,50)==false){return false};

	if (csFuncIsBlank(frmInquiry.txtMail2,"メールアドレス")==false){return false};
	if (csMailAddChk(frmInquiry.txtMail2,"メールアドレス")==false){frmInquiry.txtMail.focus();return false};
	if (csFuncChkLength(frmInquiry.txtMail2,50)==false){return false};	
	
	if (frmInquiry.txtMail.value != frmInquiry.txtMail2.value ){
		alert("メールアドレスが一致しません。再度確認してください。");
		frmInquiry.txtMail2.focus();
		return false;
	}	
		
	if (csFuncIsBlank(frmInquiry.txtCompanyNm,"会社名")==false){return false};
	if (csFuncChkLength(frmInquiry.txtCompanyNm,50)==false){return false};

	if (csFuncIsBlank(frmInquiry.txtTel,"電話番号")==false){return false};
	if (csFuncChkLength(frmInquiry.txtTel,13)==false){return false};		
			
	if (frmInquiry.txtZipCd1.value!=''){
		if (afChkNumber(frmInquiry.txtZipCd1,3)==false){return false}
		if (frmInquiry.txtZipCd1.value.length!=3){alert("郵便番号が不正です");return false}
	}
	if (frmInquiry.txtZipCd2.value!=''){
		if (afChkNumber(frmInquiry.txtZipCd2,4)==false){return false}
		if (frmInquiry.txtZipCd2.value.length!=4){alert("郵便番号が不正です");return false}
	}
	
	if (csFuncChkLength(frmInquiry.txtAddress1,100)==false){return false};	
	if (csFuncChkLength(frmInquiry.txtAddress2,100)==false){return false};	
	if (csFuncChkLength(frmInquiry.txtTitle,50)==false){return false};	
	if (csFuncIsBlank(frmInquiry.txtContent,"内容")==false){return false};
	if (csFuncChkLength(frmInquiry.txtContent,500)==false){return false};	
	if (csFuncChkLength(frmInquiry.txtBiko,200)==false){return false};	
	
	frmInquiry.submit();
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