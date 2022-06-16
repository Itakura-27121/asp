<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/02 Ver 001 ?A???d001?A??E?e  by ????
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngTaniCd		'単位コード
	Dim agstrTaniNm		'単位名称
	Dim agstrTaniKanaNm	'単位ｶﾅ名称
	Dim aglngRecCnt		'更新件数
	
	Dim agintPhase		'ﾌｪｰｽﾞ
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngTaniCd = Request("hidTaniCd")	'単位コード
	agstrTaniNm = Request("hidTaniNm")	'単位名称
	agstrTaniKanaNm = Request("hidTaniKanaNm")	'単位ｶﾅ名称
	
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
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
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
//更新データチェック
function afChkKakunin()
{
	//単位名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidTaniNm","単位名称" %>
	//単位名称文字数チェック
	var xValue=document.frmKakunin.hidTaniNm.value;
	if (!check_zenkaku(xValue)) {
		alert("全角で入力してください");
		document.frmKakunin.hidTaniNm.focus();
		document.frmKakunin.hidTaniNm.select();
		return false;
	} else {
		if (xValue.length > 4) {
			alert("全角4字以内で入力してください");
			document.frmKakunin.hidTaniNm.focus();
			document.frmKakunin.hidTaniNm.select();
			return false;
		}
	}
	//単位名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidTaniKanaNm","単位ｶﾅ名称" %>
	//単位名称文字数チェック
	<% csChkLength "document.frmKakunin.hidTaniKanaNm","4" %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//単位CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidTaniCd","単位CD" %>
	//単位CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidTaniCd" %>
	//単位CD数値チェック
	<% csIsCode "document.frmKakunin.hidTaniCd" %>
	//単位名称ブランクチェック,単位名称文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}
//全角チェック
function check_zenkaku(text){
	plus_numb="ア".length;;
	
	var cnst = "ｧｱｨｲｩｳｪｴｫｵｶｷｸｹｺｻｼｽｾｿﾀﾁｯﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓｬﾔｭﾕｮﾖﾗﾘﾙﾚﾛﾜｦﾝｰﾟﾞ";
	cnst+="1234567890ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz-_";
	cnst+="!#0&'()=`|~{+*}<>?^@[;:],./$\%\\";
	
	flg=true;
	i=0;
	while(1){
		temp=text.substring(i,i+1);
		if(cnst.indexOf(temp)>=0){
			flg=false;
			break;
		} else {
			i=i+plus_numb;
			if(i>=text.length){
				break;
			}
		}
	}
	return flg;
}
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select 単位CD,単位名称,単位ｶﾅ名称 from M_単位" 
	xStr = xStr & " where 単位CD = " & aglngTaniCd
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		agstrTaniNm = objRS("単位名称")	'単位名称
		agstrTaniKanaNm = objRS("単位ｶﾅ名称") 
		call asMeisaiHTML
	end if
	
	call cfCloseDatabase
end sub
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'************************************************************************

Dim apstrEnable
	
	'HTML作成
	call asHTML_HEADDER
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
%>
	<body OnLoad="frmKakunin.hidTaniNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="325px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単位コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngTaniCd %>
						<input type="hidden" name="hidTaniCd" value="<% = aglngTaniCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単位名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTaniNm" value="<% = agstrTaniNm %>" style="HEIGHT: 22px; WIDTH: 100px" maxlength="8" type="search">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単位ｶﾅ名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTaniKanaNm" value="<% = agstrTaniKanaNm %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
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
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'*            : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidTaniCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="325px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単位コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="4" type="text" name="hidTaniCd" style="HEIGHT: 22px; WIDTH: 50px;text-align:right" value="<% = aglngTaniCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単位名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTaniNm" value="<% = agstrTaniNm %>" style="HEIGHT: 22px; WIDTH: 100px" maxlength="8" type="search">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単位ｶﾅ名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTaniKanaNm" value="<% = agstrTaniKanaNm %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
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
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'************************************************************************
dim xTemp

	on Error Resume next

	'データベース接続
	call cfConnectDatabase
	
	xStr ="select 単位CD,単位名称,単位ｶﾅ名称,更新日付,ﾕｰｻﾞID from M_単位" 
	xStr = xStr & " where 単位CD = " & aglngTaniCd
	objRS.Open xStr,objConn,3,3

	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
'************* 変更 -S- Hayashida **************
		'データ更新
		'objRS("単位名称") = agstrTaniNm
		'objRS("単位ｶﾅ名称") = agstrTaniKanaNm
		'objRS("更新日付") = cfSetdatetime()
		'objRS("ﾕｰｻﾞID") = Session("LogonID")
		'objRS.Update 
	
		'データ更新
		xStr ="UPDATE M_単位 SET" & _ 
		      " 単位名称='" & agstrTaniNm & "'" & _
		      ",単位ｶﾅ名称='" & agstrTaniKanaNm & "'" & _
 		      ",更新日付='" & cfSetdatetime() & "'" & _
 		      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
 		      " WHERE 単位CD=" & aglngTaniCd
 	      
		objConn.execute xStr,aglngRecCnt
	
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
		End If

'************* 変更 -E- Hayashida **************
	end if

	'データベース接続解除
	call cfCloseDatabase
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'************************************************************************

	on Error Resume next

	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_単位" 
	xStr = xStr & " where 単位CD = " & aglngTaniCd
	
	objConn.execute xStr,aglngRecCnt

'************* 変更 -S- Hayashida **************

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(3)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
	End If

'************* 変更 -E- Hayashida **************

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 山本
'************************************************************************
dim xTemp

	on Error Resume next

	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 単位CD from M_単位" 
	xStr = xStr & " where 単位CD = " & aglngTaniCd
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	set objRS=nothing
'************* 変更 -S- Hayashida **************
'	xStr ="select 単位CD,単位名称,単位ｶﾅ名称,更新日付,ﾕｰｻﾞID from M_単位"
'	objRS.Open xStr,objConn,3,3
	
'	objRS.AddNew 
'	objRS("単位CD") = aglngTaniCd
'	objRS("単位名称") = agstrTaniNm
'	objRS("単位ｶﾅ名称") = agstrTaniKanaNm
'	objRS("更新日付") = cfSetdatetime() 
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS.Update
	
	'データ登録
	xStr ="INSERT INTO M_単位 (" & _
	      " 単位CD" & _
	      ",単位名称" & _
	      ",単位ｶﾅ名称" & _
	      ",更新日付" & _
	      ",ﾕｰｻﾞID" & _
		  ") VALUES (" & _
		  "" & aglngTaniCd & _
		  ",'" & agstrTaniNm & "'" & _
		  ",'" & agstrTaniKanaNm & "'" & _
		  ",'" & cfSetdatetime() & "'" & _
		  ",'" & Session("LogonID") & "')"

		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(2)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
		End If

'************* 変更 -E- Hayashida **************

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "単位コード「" & aglngTaniCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "単位マスタが登録されていません"
	case 6
		apstrMsg = "単位コード「" & aglngTaniCd & "」は登録済みです"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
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
	<% if apintMsgCd = 6 then %>
				<form action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidTaniCd" value="<% = aglngTaniCd %>">
					<input type="hidden" name="hidTaniNm" value="<% = agstrTaniNm %>">
					<input type="hidden" name="hidTaniKanaNm" value="<% = agstrTaniKanaNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
	<% end if %>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
    	         








