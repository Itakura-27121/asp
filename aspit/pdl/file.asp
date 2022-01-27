<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : file.asp
'*  機能概要    : 添付ファイル・インラインフレーム
'*  備考        : 
'*  更新履歴    : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.27  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ダウンロード</title>
</head>

<%
Dim agstrSessionID          'セッションID
Dim agStrCreateDate         'システム日付
Dim agstrUploadFile()		'ファイル情報配列
Dim agintUploadFileCnt		'ファイル情報数

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(file.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		call asErrorHTML(999)
		exit sub
	end if
	
	'セッションID
	agstrSessionID = Request("hidSessionId")
	'システム日付
	agStrCreateDate = Request("hidCreateDate")
	
	select case CStr(Request("hidPhase"))
	case "2" '削除
		if not afDeleteUploadFileData() then exit sub
	case "9" 'ｱｯﾌﾟﾛｰﾄﾞｴﾗｰ
		call asErrorHTML(9)
		Exit Sub
	end select
	
	'WKダウンロードファイル取得
	if not afGetWKUploadFileData() then exit sub
	
	'登録画面表示
	call asHTML()
	
End Sub
%>
<%
Function afGetWKUploadFileData()
'************************************************************************
'*  関数名　　: Function afGetWKUploadFileData() 
'*  版数　　　: 001
'*  機能概要　: ファイル情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

	afGetWKUploadFileData = false
	
	xSql = "SELECT ファイル名 "
	xSql = xSql & "FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID=" & agStrSessionId & " AND 作成日時 = " & agStrCreateDate & " "
	xSql = xSql & "ORDER BY ファイル名 "
	select case cfMkArraySearchData(xSql,agintUploadFileCnt,agstrUploadFile,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetWKUploadFileData(file.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintUploadFileCnt = 0
	end select

	afGetWKUploadFileData = true

End Function
%>
<%
Function afDeleteUploadFileData()
'************************************************************************
'*  関数名　　: Function afDeleteUploadFileData() 
'*  版数　　　: 001
'*  機能概要　: ファイル削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next

	afDeleteUploadFileData = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'【削除】WM_ファイルアップロード
	xSql = "DELETE FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID = " & agStrSessionId & " AND 作成日時 = " & agStrCreateDate & " "
	xSql = xSql & "AND ファイル名 = '" & Request("hidSakujoNm") & "'"

	objConn.EXECUTE xSql
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteUploadFileData(file.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	objConn.CommitTrans 'コミット

	afDeleteUploadFileData = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名      : asHTML() 
'*  機能概要    : お知らせ情報表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.27  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xHeight

	'当インラインフレーム幅設定
 	xHeight = agintUploadFileCnt * 26
 	if CInt(xHeight) = 0 then
 		xHeight = "28"
 	else
 		xHeight = xHeight + 28
 	end if
 	
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//iframeの幅指定
function asHeightSet(){
		
	parent.document.getElementById("ifra_File").height="<%=xHeight%>px";

}
//ﾌｧｲﾙ追加時チェック
function afTsuikaChk(fullpath){
	
	var filename = fullpath.substring(fullpath.lastIndexOf("\\")+1, fullpath.length);
	if (filename.length == 0) {
	    alert("ファイルを選択してください");
	    return false;
	}
	if (filename.length > 100) {
	    alert("ファイル名が長すぎます");
	    return false;
	}
	
	if(frmUpLoad.hidUploadFileCnt.value > 0){
		if(frmUpLoad.hidUploadFileCnt.value == 1){
			if(filename==frmUpLoad.hidFileNm.value){
				alert("同名のファイルが既に設定されています");
				return false;
			}
		}else{
			for (i=0;i < frmUpLoad.hidUploadFileCnt.value;i++){
				if(filename==frmUpLoad.hidFileNm[i].value){
					alert("同名のファイルが既に設定されています");
					return false;
				}
			}
		}
	}
	
	return true;
	
}
//-->
</script>

<body onload="asHeightSet();" style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<%'ファイルアップロード用FORM%>
<form action="fileupload.asp" method="POST" name="frmUpLoad" enctype="multipart/form-data">
<table cellspacing="0" cellpadding="0" border="0" width="750px">
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
	<% for xIdx = 0 to agintUploadFileCnt - 1 %>
		<tr height="22px">
		<% if CInt(xIdx) = 0 then%>
		<td width="85px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
		<% else %>
		<td width="85px" align="right"></td>
		<% end if %>
		<td width="5px"></td>
		<td width="500px">
			<span style="display: inline-block; max-width: 480px; overflow-x: hidden;"><%=agstrUploadFile(0,xIdx)%></span>
			<input type="button" value="削除" style="width:55;height:auto;font-size:13;padding:0" 
			onClick="frmFile.hidSakujoNm.value='<%=agstrUploadFile(0,xIdx)%>';frmFile.hidPhase.value=2;frmFile.submit();" name="btnDelete">
			<input type ="hidden" name="hidFileNm" value="<%=agstrUploadFile(0,xIdx)%>">
		</td>
		<td>&nbsp;</td>
		</tr>
	<% next %>
		<tr>
		<% if CInt(agintUploadFileCnt) = 0 then%>
		<td width="85px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
		<% else %>
		<td width="85px" align="right"></td>
		<% end if %>
		<td width="5px"></td>
		<td width="550px">
				<input type="file" name="filSansho" width="240px" size="60">
				<input type="button" value="追加" onClick="if(afTsuikaChk(filSansho.value)){frmUpLoad.submit();}" name="btnTsuika"
				style="width:55;height:auto;font-size:13;padding:0">&nbsp;<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		</td>
		<td>&nbsp;</td>
	    </tr>
    </table>
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">
	<input type="hidden" name="hidUploadFileCnt" value="<%=agintUploadFileCnt%>">
</table>
</form>
<form action="file.asp" method="post" name="frmFile" target="ifra_File">
	<input type="hidden" name="hidSakujoNm">
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidPhase" value=0>
</form>
</body>
	
</html>
<% 
End sub
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/15 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim apstrMsg

	select case apintError
	case 9
		apstrMsg = "ファイルアップロードに失敗しました"
	case 999
		apstrMsg = "データベース接続に失敗しました"
	case 99
		apstrMsg = "ファイルアップロードはできません"
	end select	
	
	%>
	<body style="margin:0px;">
	<table width="750px" cellspacing="0" cellpadding="0" border="0"><tr><td>
		<tr><td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		<tr><td>&nbsp;</td></tr>
		</table>
		</td></tr>
		<form action="fileupload.asp" method="POST" name="frmUpLoad" enctype="multipart/form-data">
		<input type="hidden" name="hidUploadFileCnt" value=999>
		</form>
	</table>
	</body>
	</html>
	<% 

End sub
%>

