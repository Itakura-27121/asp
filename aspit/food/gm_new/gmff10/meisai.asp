<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  版数            : 001
'*  機能概要        : メイン画面を表示
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
Dim aglngKigyoCd			'企業CD
Dim aglngPatternCd			'ﾊﾟﾀｰﾝCD
Dim agstrPatternNm			'ﾊﾟﾀｰﾝ名称
Dim agstrZikokuFrom			'ﾊﾟﾀｰﾝ時刻FROM
Dim agstrZikokuTo			'ﾊﾟﾀｰﾝ時刻TO
Dim agstrTblData()			'検索結果データ
Dim aglngRcdNum				'レコードナンバー
Dim agintPhase              'ﾌｪｰｽﾞ

	'メイン
	call asMain
	
	'DB接続解除
	Call cfCloseDatabase
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'変数設定
	aglngKigyoCd = Session("wk_ComCD")
	aglngPatternCd = Request("hidPatternCd")
	agstrPatternNm = Request("hidPatternNm")
	agstrZikokuFrom = Request("hidZikokuFrom")
	agstrZikokuTo = Request("hidZikokuTo")

	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>
<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名          : asHTML_HEADDER
'*  版数            : 001
'*  機能概要        : HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//新規登録＆複写登録＆更新データチェック
function afChkKoushin(xFlg)
{
	if(xFlg==1){
		//必須チェック(hidPatternCd)
		if (document.frmMeisai.hidPatternCd.value.length == 0){
			alert("パターンコードを入力してください");
			document.frmMeisai.hidPatternCd.focus();
			return false;
		}
		//ブランクチェック(hidPatternCd)
		<% csIsBlank "document.frmMeisai.hidPatternCd","パターンコード" %>
		//全角から半角へ変換(hidPatternCd)
		<% csToHankaku "document.frmMeisai.hidPatternCd" %>
		//数値チェック(hidPatternCd)
		<% csIsCode "document.frmMeisai.hidPatternCd" %>
	}	
	//必須チェック(hidPatternNm)
	if (document.frmMeisai.hidPatternNm.value.length == 0){
		alert("パターン名称を入力してください");
		document.frmMeisai.hidPatternNm.focus();
		return false;
	}	
	//文字数チェック(hidPatternNm)
	<% csChkSQL "document.frmMeisai.hidPatternNm" %>
	//桁数チェック(hidPatternNm)
	<% csChkLength "document.frmMeisai.hidPatternNm",30 %>	
	//ブランクチェック(hidPatternNm)
	<% csIsBlank "document.frmMeisai.hidPatternNm","パターン名称" %>

	//時刻のhiddenセット
	asSetZikoku(frmMeisai.selHourFrom.value,frmMeisai.selMinFrom.value,frmMeisai.selHourTo.value,frmMeisai.selMinTo.value);

	return true;
}
//指定時刻のセット
function asSetZikoku(xHourF,xMinF,xHourT,xMinT)
{
	frmMeisai.hidZikokuFrom.value = xHourF + ":" + xMinF;
	frmMeisai.hidZikokuTo.value = xHourT + ":" + xMinT;
}
//-->
</script>
<%
end sub
%>
<%
sub asGetMeisai()
'************************************************************************
'*  関数名          : asGetMeisai
'*  版数            : 001
'*  機能概要        : 明細データの取得
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************

	'SQL文
	xStr = "SELECT ﾊﾟﾀｰﾝ名称,開始時刻,終了時刻 FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = " & aglngPatternCd
	
	'検索データの取得
	select case cfMkArraySearchData(xStr,aglngRcdNum,agstrTblData,False)
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		Call asDisplayMsg(1)
		exit sub
	end select
	
	agstrPatternNm = agstrTblData(0,0)
	agstrZikokuFrom = agstrTblData(1,0)
	agstrZikokuTo = agstrTblData(2,0)

	Call asMeisaiHTML
	
end sub
%>
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名          : asMeisaiHTML
'*  版数            : 001
'*  機能概要        : 明細表示時のHTML文作成
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
Dim apstrEnable

	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
	'HTML作成
	call asHTML_HEADDER
%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="355px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターンコード</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngPatternCd %>
						<input type="hidden" name="hidPatternCd" value="<% = aglngPatternCd %>"></td></tr>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン名称</font></td>
					<td NOWRAP width="255px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="hidPatternNm" value="<% = agstrPatternNm %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="30">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン時刻</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<SELECT name=selHourFrom style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(0,agstrZikokuFrom,false)%>
						</SELECT>&nbsp;：
						<SELECT name=selMinFrom style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(1,agstrZikokuFrom,false)%>
						</SELECT>
						～
						<SELECT name=selHourTo style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(0,agstrZikokuTo,false)%>
						</SELECT>&nbsp;：
						<SELECT name=selMinTo style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(1,agstrZikokuTo,false)%>
						</SELECT>
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
						<input type="hidden" name="hidZikokuFrom">
						<input type="hidden" name="hidZikokuTo">
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmMeisai.hidPhase.value=9;
								 if (afChkKoushin(0)){frmMeisai.hidPhase.value=9;frmMeisai.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" 
						onclick="asSetZikoku(frmMeisai.selHourFrom.value,frmMeisai.selMinFrom.value,frmMeisai.selHourTo.value,frmMeisai.selMinTo.value);frmMeisai.hidPhase.value=7; frmMeisai.submit();" 
						id="button2" name="button2" <% = apstrEnable %>>
					</td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" 
						onclick="asSetZikoku(frmMeisai.selHourFrom.value,frmMeisai.selMinFrom.value,frmMeisai.selHourTo.value,frmMeisai.selMinTo.value);frmMeisai.action='meisai.asp';frmMeisai.hidPhase.value=4;frmMeisai.submit();" 
						id="button2" name="btnCopyAdd">
					</td>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>
<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名          : asShinkiHTML
'*  版数            : 001
'*  機能概要        : 新規・複写登録時のHTML文作成
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
'HTML作成
	call asHTML_HEADDER
%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="355px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターンコード</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="hidPatternCd" value="<%=aglngPatternCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="2">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン名称</font></td>
					<td NOWRAP width="255px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="hidPatternNm" value="<%=agstrPatternNm%>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="30">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン時刻</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<SELECT name=selHourFrom style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(0,agstrZikokuFrom,false)%>
						</SELECT>&nbsp;：
						<SELECT name=selMinFrom style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(1,agstrZikokuFrom,false)%>
						</SELECT>
						～
						<SELECT name=selHourTo style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(0,agstrZikokuTo,false)%>
						</SELECT>&nbsp;：
						<SELECT name=selMinTo style="HEIGHT: 22px;WIDTH: 40px;">
						<%call asDropbox_time(1,agstrZikokuTo,false)%>
						</SELECT>
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
						<input type="hidden" name="hidZikokuFrom">
						<input type="hidden" name="hidZikokuTo">
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmMeisai.hidPhase.value=9;
								 if (afChkKoushin(1)){frmMeisai.hidPhase.value=8;frmMeisai.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>
<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名          : asKoushinHTML
'*  版数            : 001
'*  機能概要        : データ更新時のHTML文作成
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
	Dim xTemp()
	Dim xRcdCount	'更新レコード件数

on error resume next
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%
	'データ削除チェック
	xStr = "SELECT * FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = " & aglngPatternCd
	select case cfMkArraySearchData(xStr,xRcdCount,xTemp,False)
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
	'データ無し処理
		Call asDisplayMsg(1)
		exit sub
	end select
	
	objConn.BeginTrans	'トランザクション開始
	
	'データ更新
	xStr = "UPDATE M_ｼﾌﾄﾊﾟﾀｰﾝ SET "
	xStr = xStr & "企業CD = " & aglngKigyoCd & ","
	xStr = xStr & "ﾊﾟﾀｰﾝCD = " & aglngPatternCd & ","
	xStr = xStr & "ﾊﾟﾀｰﾝ名称 = '" & agstrPatternNm & "',"
	xStr = xStr & "開始時刻 = '" & agstrZikokuFrom & "',"
	xStr = xStr & "終了時刻 = '" & agstrZikokuTo & "',"
	xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
	xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
	xStr = xStr & " where 企業CD = " & aglngKigyoCd  & " "
	xStr = xStr & "and ﾊﾟﾀｰﾝCD = " & aglngPatternCd
	
	objConn.EXECUTE xStr,xRcdCount
	If Err=0 Then
		'成功
		Call csInsLog(1,xStr,xRcdCount,Err.number,Err.description,False)
		Call asDisplayMsg(6)
	Else
		'エラー
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call csInsLog(1,xStr,0,Err.number,Err.description,False)
		Call asDisplayMsg(60)
		
		objConn.RollbackTrans 'ロールバック
		exit sub
		
	End If
	
	objConn.CommitTrans 'コミット

End sub
%>
<%
Sub asDelHTML()
'************************************************************************
'*  関数名          : asDelHTML
'*  版数            : 001
'*  機能概要        : データ削除時のHTML文作成
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
	Dim xRcdCount	'更新レコード件数

on error resume next
	
	objConn.BeginTrans	'トランザクション開始
	
	xStr ="DELETE FROM M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = " & aglngPatternCd
	
	objConn.EXECUTE xStr,xRcdCount
	If Err=0 Then
		'成功
		Call csInsLog(1,xStr,xRcdCount,Err.number,Err.description,False)
		Call asDisplayMsg(5)
	Else
		'エラー
		Call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call csInsLog(1,xStr,0,Err.number,Err.description,False)
		Call asDisplayMsg(50)
		
		objConn.RollbackTrans 'ロールバック
		exit sub
		
	End If
	
	objConn.CommitTrans 'コミット

End sub
%>
<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名          : asTourokuHTML
'*  版数            : 001
'*  機能概要        : データ登録時のHTML文作成
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
	Dim xTemp()
	Dim xRcdCount	'更新レコード件数
	
on error resume next
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	

	'データ削除チェック
	xStr = "SELECT * FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = " & aglngPatternCd
	select case cfMkArraySearchData(xStr,xRcdCount,xTemp,False)
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call asDisplayMsg(99)
		exit sub
	case SQL_SUCCESS
	'データ無し処理
		Call asDisplayMsg(2)
		exit sub
	case SQL_DATA_NONE
	
		objConn.BeginTrans	'トランザクション開始

		'データ登録
		xStr = "INSERT INTO M_ｼﾌﾄﾊﾟﾀｰﾝ ("
		xStr = xStr & "企業CD,ﾊﾟﾀｰﾝCD,ﾊﾟﾀｰﾝ名称,開始時刻,終了時刻,ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd & ","
		xStr = xStr & aglngPatternCd & ","
		xStr = xStr & "'" & agstrPatternNm & "',"
		xStr = xStr & "'" & agstrZikokuFrom & "',"
		xStr = xStr & "'" & agstrZikokuTo & "',"
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDateTime() & "')"

		objConn.EXECUTE xStr,xRcdCount
		If Err=0 Then
			'成功
			Call csInsLog(1,xStr,xRcdCount,Err.number,Err.description,False)
			Call asDisplayMsg(4)
		Else
			'エラー
			Call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
			Call csInsLog(1,xStr,0,Err.number,Err.description,False)
			Call asDisplayMsg(40)
			
			objConn.RollbackTrans 'ロールバック
			exit sub
		End If
	end select
	
	objConn.CommitTrans 'コミット
	
End sub
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名          : asDisplayMsg
'*  版数            : 001
'*  機能概要        : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　        : apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "パターンコード「" & aglngPatternCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "パターンコード「" & aglngPatternCd & "」は、登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 40
		apstrMsg = "登録に失敗しました"
	case 50
		apstrMsg = "削除に失敗しました"
	case 60
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>




