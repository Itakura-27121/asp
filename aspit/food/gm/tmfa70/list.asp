<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  関数名　　: list.asp() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*            : 2005/11/01 Rev 5.11.2 by 安倍 店舗メニュー部門ｱｯﾌﾟﾛｰﾄﾞ追加対応
'************************************************************************
Dim xChecked(1)

	if request("hidFileType")="1" then
		xChecked(0)=""
		xChecked(1)="checked"
		Session("UploadFileName") = "tenpomenubumon"
	else
		xChecked(0)="checked"
		xChecked(1)=""
		Session("UploadFileName") = "tenpomenu"
	end if		

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<body>
<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	<table border="0" width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<table border="1" cellspacing="1" cellpadding="2"
				bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
				bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr align="center">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
						<font color="white">送信ファイル</font>
					</td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="file" name="uploadFile1" style="width:300px">
					</td>
				</tr>
				<tr align="left">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
						<font color="white">送信ファイル種別</font>
					</td>
					<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoFileType" value="0" onclick="asChangeFileType(this.value);" <%=xChecked(0)%>>店舗メニュー
						<input type="radio" name="rdoFileType" value="1" onclick="asChangeFileType(this.value);" <%=xChecked(1)%>>店舗メニュー部門
					</td>
				</tr>
			</table>
	
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" 
					 onclick="if (aschkFileNM()){submit1.disabled=true;};">
			<input type="hidden" name="selKigyoList" value="<%=Request("selKigyoList")%>">
		</td>
	</tr>
	</table>
</form>
<form method="post" name="frmUpTenpo" target="fraTenpo" action="hed.asp?hidPhase=1">
	<input type="hidden" name="selKigyoList" value="<%=Request("selKigyoList")%>">
	<input type="hidden" name="hidTenpoCD" value="<%=request("hidTenpoCD")%>">
	<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
</form>
<form method="post" name="frmRefresh" target="_self" action="list.asp">
	<input type="hidden" name="hidFileType" value="<%=request("hidFileType")%>">
	<input type="hidden" name="selKigyoList" value="<%=Request("selKigyoList")%>">
	<input type="hidden" name="hidTenpoCD" value="<%=request("hidTenpoCD")%>">
	<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
</form>

</body>
<script language="javascript">
<!--
// ファイル種別選択ラジオボタンクリック時ハンドラ
function asChangeFileType(apVal)
{
	// ファイル種別識別値を設定
	document.frmUpLoad.rdoFileType.value = apVal;
	frmRefresh.hidFileType.value =  apVal;
	frmRefresh.submit();

	// ファイル種別判定用(upload.asp)のセッション変数を設定
//	if(apVal == 0) {
		// 店舗メニューが選ばれている
	<%'	Session("UploadFileName") = "tenpomenu" %>
//	}
//	else {
		// 店舗メニュー部門が選ばれている
	<%'	Session("UploadFileName") = "tenpomenubumon" %>
//	}
}

//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile;
	var apFileLen;
	var apPathLen;
	var apFileNm;

	apFile = document.frmUpLoad.uploadFile1.value;
	apFileLen = apFile.length;

	if (apFile == ""){
		alert("ファイル名を入力してください！");
		return false;
	}

	// 送信ファイルに店舗メニューが選択されている場合
//	if(document.frmUpLoad.rdoFileType.value == 0) {
	if(document.frmUpLoad.rdoFileType[0].checked==true) {
		// 送信ファイル名を取得
		apPathLen = apFile.length - 13;
		apFileNm = apFile.substring(apPathLen,apFileLen);

		if (apFileNm != 'tenpomenu.csv'){
			alert("ファイル名が<tenpomenu.csv>ではありません！");
			return false;
		}
	}
	// 送信ファイルに店舗メニュー部門が選択されている場合
	else {
		// 送信ファイル名を取得
		apPathLen = apFile.length - 18;
		apFileNm = apFile.substring(apPathLen,apFileLen);

		if (apFileNm != 'tenpomenubumon.csv'){
			alert("ファイル名が<tenpomenubumon.csv>ではありません！");
			return false;
		}
	}

	document.frmUpTenpo.submit();

	return true;
}

-->
</script>
</html>

