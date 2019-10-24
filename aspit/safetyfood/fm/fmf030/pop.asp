<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: pop.asp
'*  版数		: 002
'*  機能概要	: 仕入先入力ウィンドウ
'*  備考		: 
'*  更新履歴	: 2008/12/15 Ver 001 新規作成  by 北原
'************************************************************************
	Dim apintErrCd				'エラーコード
	Dim apstrSiiresakiData()	'検索結果データ
	Dim aplngSiiresakiCnt       '検索結果データ数
	Dim apstrSessionID          '引継SESSIONID
	Dim apstrDateTime           '引継日時
	Dim apstrGyosyaCd           '引継業者CD
	Dim apstrUpFlg              '更新ﾌﾗｸﾞ

	Const COL_SIIRESAKINM   = 0
	Const COL_POSTCOAD      = 1
	Const COL_ADDRESS1      = 2
	Const COL_ADDRESS2      = 3
	Const COL_TELLPHONE     = 4
	Const COL_FAXNUMBER     = 5
	
	Const COL_SOUSINMOTO    = 0
	Const COL_MEMO          = 1
	Const COL_HASHINMOTO    = 2

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報登録依頼表 ヘッダー情報入力</title>
</head>
<%
	'ﾒｲﾝ
	Call asMain
%>

<%
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub 
 
	'DB接続
	If Not cfConnectDatabase Then 
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisai.asp)" & err.Description, "Error","fmf030")
		Exit Sub
	End If
	
	'引継値取得
	apstrSessionID = Trim(CStr(Request("hidSessionID")))
	apstrDateTime  = Trim(CStr(Request("hidDateTime")))
	apstrGyosyaCd  = Trim(CStr(Request("hidGyosyaCd")))
	apstrUpFlg     = Trim(CStr(Request("hidUpFlg")))
	
	'ﾃﾞｰﾀ更新処理
	If apstrUpFlg = "1" Then
		If Not afUpdate() Then
			Call asMsgHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	'仕入先入力画面の表示
	If Not afSiiresakiHTML() Then
		Call asMsgHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'javascript書出
	Call asJavascript()
	
	'DB接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Function afUpdate
'************************************************************************
'*  関数名		: Function afUpdate()
'*  版数		: 002
'*  機能概要	: 明細出力画面呼出
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2008/12/15 Ver 001 新規作成  by 北原
'************************************************************************
	Dim xstrTempData
	
On Error Resume Next
	
    afUpdate = False
    
    'ワークデータ存在チェック
    xStr = ""
	xStr = xStr & "SELECT COUNT(*)"
	xStr = xStr & "  FROM WM_FDB商品登録依頼情報 "
	xStr = xStr & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xStr = xStr & "   AND 作成日時  = '" & apstrDateTime & "'"
	'SQL実行
	Select Case cfGetSearchData(xStr, xstrTempData, False)
		Case SQL_NG
			apintErrCd = SQL_NG
			Call csOutputLogTxt(err.number, "afUpdate(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
			Exit Function
	End Select
	
	xStr = ""
	If xstrTempData > 0 Then
		'**UPDATE**
		xStr = xStr & "UPDATE WM_FDB商品登録依頼情報"
		xStr = xStr & "   SET 送信先   = '" & Request("textSoushin") & "'"
		xStr = xStr & "     , コメント = '" & Request("textMsg") & "'"
		xStr = xStr & "     , 発信元   = '" & Request("textHashin") & "'"
		xStr = xStr & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xStr = xStr & "   AND 作成日時  = '" & apstrDateTime & "'"
	Else
		'**INSERT**
		xStr = xStr & "INSERT INTO WM_FDB商品登録依頼情報"
		xStr = xStr & "     ( SESSIONID"
		xStr = xStr & "     , 作成日時"
		xStr = xStr & "     , 送信先"
		xStr = xStr & "     , コメント"
		xStr = xStr & "     , 発信元"
		xStr = xStr & ") VALUES ("
		xStr = xStr & "       '" & apstrSessionID & "'"
		xStr = xStr & "     , '" & apstrDateTime & "'"
		xStr = xStr & "     , '" & request("textSoushin") & "'"
		xStr = xStr & "     , '" & request("textMsg") & "'"
		xStr = xStr & "     , '" & request("textHashin") & "'"
		xStr = xStr & ")"	
	End If
	'SQL実行
	objConn.execute xStr		
	If err <> 0 Then
		apintErrCd = SQL_NG
		Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		Exit Function
	End If
	
	afUpdate = True
		
End Function
%>

<%
Function afSiiresakiHTML()
'************************************************************************
'*  関数名		: Sub afSiiresakiHTML()
'*  版数		: 002
'*  機能概要	: 仕入先表示のHTML文作成
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: 2009/01/20 Ver 001 新規作成  by 北原
'************************************************************************
	Dim xWorkFlg 'ﾜｰｸから取得したかどうかのﾌﾗｸﾞ
	
	afSiiresakiHTML = False
	
	'**WM_FDB商品登録依頼情報に登録済みの場合はWM_FDB商品登録依頼情報から取得する**
	xStr = "SELECT 送信先,コメント,発信元 "
	xStr = xStr & "FROM WM_FDB商品登録依頼情報 "
	xStr = xStr & "WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時 = '" & apstrDateTime & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xStr, aplngSiiresakiCnt, apstrSiiresakiData, False)
		Case SQL_NG
			apintErrCd = SQL_NG
			Call csOutputLogTxt(err.number, "afSiiresakiHTML(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
			Exit Function
	End Select
	
	xWorkFlg = True
	
	If aplngSiiresakiCnt <= 0 Then 
	
		'**ﾜｰｸに未登録の場合は、M_仕入先より取得する**
		xStr = "SELECT 仕入先名称,所在地郵便番号,所在地1,所在地2,電話番号,FAX番号 "
		xStr = xStr & "FROM M_仕入先 "	
		xStr = xStr & "WHERE 仕入先CD = " & apstrGyosyaCd
		'SQL実行
		Select Case cfMkArraySearchData(xStr, aplngSiiresakiCnt, apstrSiiresakiData, False)
			Case SQL_NG
				apintErrCd = SQL_NG
				Call csOutputLogTxt(err.number, "afSiiresakiHTML(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintErrCd = SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "afSiiresakiHTML(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
				Exit Function
		
			Case SQL_SUCCESS
				xWorkFlg = False	
		End Select
	
	End If
	
	afSiiresakiHTML = True
	
%>
<center>
<body>
<form action="pop.asp" method="post" name="frmSiiresaki" onsubmit="return false">
	<table class="tblTitle" >
	<tr height="25px">
		<td nowrap width="370px" class="tdCategory" align="center">送信先</td>
		<td nowrap width="300px" class="tdCategory" align="center">発信元</td>
	</tr>
	<tr class="tdData">
		<td>
			<%If xWorkFlg = False Then%>
			<textarea name="textSoushin" cols="50" rows="5"></textarea>
			<%Else%>
			<textarea name="textSoushin" cols="50" rows="5"><%=apstrSiiresakiData(COL_SOUSINMOTO,0)%></textarea>
			<%End If%>
		</td>
		<td rowspan="3">
			<%If xWorkFlg = False Then%>
			<textarea name="textHashin" cols="40" rows="13"><%=apstrSiiresakiData(COL_SIIRESAKINM,0)%>&#10;〒<%=apstrSiiresakiData(COL_POSTCOAD,0)%>&#10;<%=apstrSiiresakiData(COL_ADDRESS1,0)%>&#10;<%=apstrSiiresakiData(COL_ADDRESS2,0)%>&#10;TEL：<%=apstrSiiresakiData(COL_TELLPHONE,0)%>&#10;FAX：<%=apstrSiiresakiData(COL_FAXNUMBER,0)%>&#10;担当：</textarea>
			<%Else%>
			<textarea name="textHashin" cols="40" rows="13"><%=apstrSiiresakiData(COL_HASHINMOTO,0)%></textarea>
			<%End If%>
		</td>
	</tr>
	<tr height="25px">	
		<td nowrap  class="tdCategory" align="center">コメント</td>
	</tr>
	<tr class="tdData">
		<td>
			<%If xWorkFlg = False Then%>
			<textarea name="textMsg" cols="50" rows="5"></textarea>
			<%Else%>
			<textarea name="textMsg" cols="50" rows="5"><%=apstrSiiresakiData(COL_MEMO,0)%></textarea>
			<%End If%>
		</td>
	</tr>
	</table>
	<table class="tblCommand">
	<tr height="30px">
		<td align="center" width="100px">
			<input type="button" style="width:80px" value="明細出力" name="btnReport" onclick="afjNyuryokuChk();afjReportOut();">
		</td>
		<td align="center" width="100px">
			<input type="button" style="width:80px" value="閉じる" name="btnClose" onclick="parent.close()">
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidSessionID" value="<%=apstrSessionID%>">
	<input type="hidden" name="hidDateTime"  value="<%=apstrDateTime%>">
	<input type="hidden" name="hidGyosyaCd"  value="<%=apstrGyosyaCd%>">
	<input type="hidden" name="hidUpFlg">
</form>
</body>
</center>
</html>
<%
End Function
%>

<%
Sub asMsgHTML()
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = "正常に更新しました"
		Case SQL_DATA_NONE 
			xMsg = "検索データはありませんでした"
		Case Else
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
%>
<body> 
<table class="tblCommand" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
%>

<script language="JavaScript">
<!--
<% call csFuncChkSQL %>
<% call csFuncChkLength %>

// 帳票出力前、入力チェック
function afjNyuryokuChk()
{
	if (csFuncChkSQL(frmSiiresaki.textSoushin)==false){return false};
	if (csFuncChkLength(frmSiiresaki.textSoushin,250)==false){return false};
	if (csFuncChkSQL(frmSiiresaki.textHashin)==false){return false};
	if (csFuncChkLength(frmSiiresaki.textHashin,200)==false){return false};
	if (csFuncChkSQL(frmSiiresaki.textMsg)==false){return false};
	if (csFuncChkLength(frmSiiresaki.textMsg,250)==false){return false};
	
	return true;
}

// 帳票出力実行
function afjReportOut()
{
    frmSiiresaki.hidUpFlg.value=1;
    frmSiiresaki.submit();
    parent.window.opener.parent.fraMeisai.ajCrwWindowChk();
    parent.window.opener.parent.fraMeisai.asCrwWindowOpen();
}

//-->
</script>

<%
End Sub
%>