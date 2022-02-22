<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 項目表示順設定を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'*                : Rev 22.1.25 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）・No1 by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
<title>項目表示順設定</title>
</head>

<%

Dim agintDLTblID				'DLﾃｰﾌﾞﾙID
Dim agGetKoumokuTotal			'DLﾃｰﾌﾞﾙ項目数
Dim agGetKoumokuTblData()		'DLﾃｰﾌﾞﾙ項目配列
Dim agintComType				'利用区分(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR(ﾛｸﾞｲﾝ情報))
Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
Dim agintRiyoKbn				'利用区分(kensaku.aspより遷移)
Dim aglngDLKigyoCd				'DL企業CD


	'メイン処理
	call Main
	
sub Main
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: Main処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'ログイン情報から変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agintComType = Session("wk_ComType")
	agintDLTblID = request("hidDLTblID")
	aglngDLKigyoCd = request("hidDLKigyoCd")
	agintRiyoKbn = request("hidRiyoKbn")

	
	'項目表示順取得
	if Not(afGetKoumokuNm) then exit sub
					
	call asEditHtml
	
end sub
%>
<%
Sub asEditHtml
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xIdx


	
%>
<body>
	<center>
	<table width="300px" align="center">
	<tr valign="top"><td>
		<form action="meisai.asp" method="POST" name="frmlist" target="fraMeisai">
			<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
				<tr height="22px" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
					<td width="200px">
						<font color="white">項目</font>
					</td>
					<td width="50px">
						<font color="white">選択</font>
					</td>
					<td width="50px">
						<font color="white">集計</font>
					</td>
				</tr>
			<% for xIdx=0 to agGetKoumokuTotal-1	%>
				<tr height="22px"> 
					<td width="120px" nowrap align="left" bgcolor="<% = GI_TABLE_TITLE %>">
						<font color="white"><%=agGetKoumokuTblData(1,xIdx)%></font>
					</td> 
					<td nowrap align="center"  bgcolor="<% = GI_TABLE_TITLE %>">
						<input type="button" name="btnSel" value="選択" onclick="ajSelect(<%=xIdx%>);this.disabled=true;">
					</td>
					<td align="center" bgcolor="<% = GI_TABLE_FIELD %>">
						<% if cint(agGetKoumokuTblData(2,xIdx)) = 0 then	%>
							&nbsp;
						<% else	%>
							<input type="checkbox" name="chkSyukei<%=xIdx%>" value="0" >
						<% end if	%>
					</td>
				</tr>
			<% next	%>
			</table>
			<input type="hidden" name="hidDLTblID" value="agintDLTblID">
			<input type="hidden" name="hidCheck" >
			<input type="hidden" name="hidCount" value="0">
 		</form>
	</center>
</body>
</html>
<%
end sub
%>

<%
function afGetKoumokuNm()
'************************************************************************
'*  関数名　　: function afGetKoumokuNm() 
'*  版数　　　: 001
'*  機能概要　: 表示項目の表示順取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************

	afGetKoumokuNm = false
	
	xStr = "select 項目列番,DL項目名,集計対象区分 "
	xStr = xStr & " from M_DL管理"
	xStr = xStr & " where M_DL管理.DLﾃｰﾌﾞﾙID = " & agintDLTblID
	xStr = xStr & " and M_DL管理.企業CD = " & aglngDLKigyoCd
	xStr = xStr & " and M_DL管理.利用区分=" & agintRiyoKbn
	xStr = xStr & " order by 項目列番"

	select case cfMkArraySearchData(xStr,agGetKoumokuTotal,agGetKoumokuTblData,true)
	case SQL_NG
	'エラーログ
	    call csOutputLogTxt(err.number, "afGetKoumokuNm(list.asp):" & err.Description & "【SQL】" & xStr, "Error", "gif280")
		call asDispHTML(99)
		exit function
	case SQL_DATA_NONE
		call asDispHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetKoumokuNm = true
	
End function
%>
<%
Sub asDispHTML(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
'HTML作成
Dim xMsg

	select case apintMsgCd
		case 1
			xMsg="検索データがありませんでした"
		case 99
			xMsg="データベースエラー(管理者に問い合わせてください)"
	end select
%>
<body>
	
	<table width="100%" height="100%">
	<tr align="center"><td align="center">
		<strong><font color="red"><%=xMsg%></font></strong>
	</td></tr>
	</table>
</body>
</html>
<%
end sub
%>

<script Language="JavaScript">
<!--
//選択ボタン押下処理
function ajSelect(pjIdx){

	frmlist.hidCount.value=Number(frmlist.hidCount.value)+1;
	
	if (parent.fraMeisai.frmMeisai.hidCheck.value!=undefined && parent.fraMeisai.frmMeisai.hidCheck.value!=""){
		parent.fraMeisai.frmMeisai.hidCheck.value=frmlist.hidCount.value;
	}else{
		parent.fraMeisai.frmMeisai.hidCheck[pjIdx].value=frmlist.hidCount.value;
	}
	if(frmlist.elements["chkSyukei"+pjIdx]!=undefined){
		frmlist.elements["chkSyukei"+pjIdx].disabled=true;
		if(frmlist.elements["chkSyukei"+pjIdx].checked==true){
			parent.fraMeisai.frmMeisai.hidSyukeiKbn[pjIdx].value=1;
		}
	}
	parent.fraMeisai.frmMeisai.hidPhase.value=1;
	parent.fraMeisai.frmMeisai.action="meisai.asp"
	parent.fraMeisai.frmMeisai.target="_self"
	parent.fraMeisai.frmMeisai.submit();
}

//-->
</script>