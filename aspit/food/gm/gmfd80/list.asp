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
'*  更新履歴　: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'*  更新履歴　: 2013/09/24 Rev13.9.24 セッションチェック追加 by 山村
'************************************************************************
	Dim xChecked(1)

	Call asMain()

Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	if request("hidFileType")="1" then
		xChecked(0)=""
		xChecked(1)="checked"
		Session("UploadFileName") = "menubumon"
	else
		xChecked(0)="checked"
		xChecked(1)=""
		Session("UploadFileName") = "menu"
	end if		

	' 対象となる業態をワークテーブルに登録
	If afCreateWKMenu = False Then
		Call asDisplayMsg(99)
	End If
End Sub
%>

<%
Function afCreateWKMenu()
'************************************************************************
'*  関数名　　: Function afCreateWKMenu
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞﾜｰｸﾃｰﾌﾞﾙ作成(ﾒﾆｭｰ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afCreateWKMenu = False

	' 現在日付をセッション情報に設定
	Session("CreateDate") = cfSetDatetime()

	xSql = "insert into WM_ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ ("
	xSql = xSql & " SESSIONID, 作成日付, 企業CD, 業態CD) "
	xSql = xSql & " select '" & Session.SessionId & "' "
	xSql = xSql & " , '" & Session("CreateDate") & "' "
	xSql = xSql & " , 企業CD, 業態CD "
	xSql = xSql & " from M_業態 where 企業CD = " & Session("wk_ComCd")
	If Trim(CStr(Request("selGyotai"))) <> "" Then
		xSql = xSql & " and 業態CD in (" & Request("selGyotai") & ") "
	End If

	If cfConnectDatabase = False Then Exit Function
	If cfExecSql(xSql) = False Then Exit Function
	Call cfCloseDatabase

	afCreateWKMenu = True
	Exit Function
End Function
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
				<tr align="left">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
						<font color="white">送信ファイル</font>
					</td>
					<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="file" name="uploadFile1" style="width:300px">
					</td>
				</tr>
<!-- Rev6.8.29 のバージョンではメニューマスタのアップロードのみ対応 -->
<!--			<tr align="left">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="120px" nowrap>
						<font color="white">送信ファイル種別</font>
					</td>
				<td  nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoFileType" value="0" onclick="asChangeFileType(this.value);" <%=xChecked(0)%>>メニュー
						<input type="radio" name="rdoFileType" value="1" onclick="asChangeFileType(this.value);" <%=xChecked(1)%>>メニュー部門
					</td>
				</tr>
-->			<input type="hidden" name="rdoFileType" value="0">
			</table>
			</br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" onclick="aschkFileNM();">
		</td>
	</tr>
	</table>
</form>
<form method="post" name="frmRefresh" target="_self" action="list.asp">
	<input type="hidden" name="hidFileType" value="<%=request("hidFileType")%>">
	<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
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
}

//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile;
	var apFileLen;
	var apPathLen;
	var apFileNm;
	var apTemp;
	var apCount;

	apFile = document.frmUpLoad.uploadFile1.value;
	apFileLen = apFile.length;

	if (apFile == ""){
		alert("ファイル名を入力してください！");
		return;
	}

	// ファイル名パス名を'\'で分割して取得
	apTemp = apFile.split('\\');
	// 取得できた配列の要素数を取得
	apCount = apTemp.length - 1;
	// 送信ファイル名を取得
	apFileNm = apTemp[apCount];

// Rev6.8.29ではメニューマスタのみ更新対象とするのでコメントアウトしておく
//	// 送信ファイルにメニューが選択されている場合
//	if(document.frmUpLoad.rdoFileType[0].checked==true) {
//		if (apFileNm != 'menu.csv'){
//			alert("ファイル名が<menu.csv>ではありません！");
//			return;
//		}
//	}
//	// 送信ファイルにメニュー部門が選択されている場合
//	else {
//		if (apFileNm != 'menubumon.csv'){
//			alert("ファイル名が<menubumon.csv>ではありません！");
//			return;
//		}
//	}
	if(apFileNm != 'menu.csv') {
		alert("ファイル名が<menu.csv>ではありません！");
		return;
	}

//	document.frmUpTenpo.submit();
	document.frmUpLoad.submit();
	return;
}
-->
</script>
</html>

<%
sub asDisplayMsg(xComment)
'************************************************************************
'*  関数名　　: asDisplayMsg
'*  版数　　　: 001
'*  機能概要　: メッセージ画面表示関数
'*  引数　　　: xComment: メッセージコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	select case xComment
		case 2
			xMsg = "業態マスタが設定されていません"
		case 3
			xMsg = "コントロールマスタが設定されていません</br>管理者に連絡してください"
		case 4
			xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
		case else
			xMsg = "データベースエラー(管理者に問合せてください)"
	end select
%>
<body>
	<form  method="post" id="idUpLoad" name="frmUpLoad" action="list.asp" target="fraList">
	<table width="100%" height="100%">
	<tr align="center">
	<td>
		<table>
		<tr>
			<td align="center" valign="center">
				<font color="red"><strong><%=xMsg%></strong></font>
			</TD>
		</tr>
		</table>
	</td>
	</tr>
	</table>
	
	</form>
</body>
</html>
<%
end sub
%>
