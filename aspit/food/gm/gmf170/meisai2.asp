<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//更新データチェック
function ChkKakunin()
{
	if (document.frmKakunin.selKamoku.value==""){
		alert("科目コードを選択してください");
		return false;
	}
	//大分類名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtDaibunruiNm","大分類名称" %>
	//大分類名称文字数チェック
	<% csChkLength "document.frmKakunin.txtDaibunruiNm","50" %>
	
	return true;
}
//新規登録＆複写登録データチェック
function ChkShinki()
{
	if (document.frmKakunin.selKamoku.value==""){
		alert("科目コードを選択してください");
		return false;
	}

	//大分類CDブランクチェック
	<% csIsBlank "document.frmKakunin.txtDaibunruiCd","大分類CD" %>
	//大分類CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.txtDaibunruiCd" %>
	//大分類CD数値チェック
	<% csIsCode "document.frmKakunin.txtDaibunruiCd" %>
	//大分類名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtDaibunruiNm","大分類名称" %>
	//大分類CDを全角から半角へ変換
	<% csChkLength "document.frmKakunin.txtDaibunruiNm","50" %>
	return true;
}
-->
</script>
</head>
<%
	Dim aglngKigyoCd
	Dim agintPhase
	Dim aglngRecCnt		'更新件数
	
	aglngKigyoCd=Session("wk_ComCD")
	
	'メイン
	call asMain
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	select Case cstr(agintPhase)
	Case "0"
	'明細表示
		call asMeisaiHTML
	Case "1"
	'更新キャンセル時表示
		call asCancelKoushinHTML
	Case "2"
	'新規登録
		call asShinkiHTML
	Case "3"
	'登録キャンセル時時表示
		call asCancelTourokuHTML	
	Case "4"
	'複写登録
		call asCopyTourokuHTML
	Case "7"
	'データ削除終了
		call asDelHTML
	Case "8"
	'データ登録終了
		call asTourokuHTML
	Case "9"
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub MeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim apstrSQL     'SQL文
	dim apstrArray() '配列
	dim aplngRecCnt  'レコードカウント
	dim aplngIdx        '添え字
    dim aplngKoushinCd
	'データベース接続
	call cfConnectDatabase
	
	'科目名称リストで使用する配列にデータセット			
	apstrSQL="SELECT M_科目.科目CD,M_科目.科目名称 FROM M_科目" & _
	         " Where 企業CD = " & aglngKigyoCd

	'配列セット
	call cfMkArraySearchData(apstrSQL,aplngRecCnt,apstrArray,false)
	
	'SQL文作成
	apstrSQL ="select 科目CD from M_大分類" 
	apstrSQL = apstrSQL & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open apstrSQL,objConn
	'すでに削除されている場合にはこの後のSQL文に流し,その条件により削除HTMLを読み込む
	if not objRS.EOF then
		aplngKoushinCd = objRS("科目CD")
	end if
	objRS.close
	'SQL文作成
	xStr ="select 大分類CD,大分類名称 from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		'HTML作成
		%>
		<body OnLoad="frmKakunin.txtDaibunruiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table WIDTH="340px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類CD</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = objRS("大分類CD") %></label>
		    <input type="hidden" name="txtDaibunruiCd" value="<% = objRS("大分類CD") %>"></td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
		    <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiNm" value="<% = objRS("大分類名称") %>" style="HEIGHT: 22px; WIDTH: 260px"></td></tr>    
		  <tr>
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>	
		  <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select id="KamokuList" name="selKamoku" size="5" align="left" style="width:200px"> 
				<%
				for aplngIdx=0 to aplngRecCnt-1
				    if clng(apstrArray(0,aplngIdx))=clng(aplngKoushinCd) then
				%>
				    <option value="<%=apstrArray(0,aplngIdx)%>" selected><%=apstrArray(1,aplngIdx)%></option>  
				<%
				    else
				%>
					<option value="<%=apstrArray(0,aplngIdx)%>"><%=apstrArray(1,aplngIdx)%></option>
				<%
				    end if
				next
				%>
			</select></td></tr>  

		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		  <td>
			<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
					 if (ChkKakunin()){
						frmKakunin.submit();}" id="button1" name="button1"></td>
		  <td>
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
		  <td>
			<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2"></td>
		</table>
		</form>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub KoushinHTML() 
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'************************************************************************
dim apTemp
dim apintRecCount

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,apTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="select 大分類CD,大分類名称,科目CD,ﾕｰｻﾞID,更新日付 from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
'************* 変更 -S- Hayashida **************
		'データ更新
		'objRS("大分類名称") = Request("hidDaibunruiNm")
		'objRS("ﾕｰｻﾞID") = Session("LogonID")
		'objRS("科目CD")=request("hidKamokuCd")
		'objRS("更新日付") = cfSetDatetime() 
		'objRS.Update 
	
		on Error Resume next

		'データ更新
		xStr ="UPDATE M_大分類 SET" & _ 
		      " 大分類名称='" & Request("hidDaibunruiNm") & "'" & _
		      " 科目CD=" & request("hidKamokuCd") & _
 		      ",更新日付='" & cfSetdatetime() & "'" & _
 		      ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
 			  " WHERE 企業CD=" & aglngKigyoCd & _
 			  " AND 大分類CD=" & Request("hidDaibunruiCd")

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
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub ShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
'HTML作成
dim apstrSQL     'SQL文
dim apstrArray() '配列
dim aplngRecCnt  'レコードカウント
dim aplngIdx        '添え字

'科目名称リストで使用する配列にデータセット			
apstrSQL="SELECT M_科目.科目CD,M_科目.科目名称 FROM M_科目" & _
         " Where 企業CD = " & aglngKigyoCd
'配列セット
call cfMkArraySearchData(apstrSQL,aplngRecCnt,apstrArray,true)

%>		
	<body OnLoad="frmKakunin.txtDaibunruiCd.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
	<td NOWRAP align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table WIDTH="340px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類CD</font></td>
	    <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 80px" maxlength="4"></td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
	    <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiNm" style="HEIGHT: 22px; WIDTH: 260px">
	    </td></tr>    
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>	
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select id="KamokuList" name="selKamoku" size="5" align="left"> 
				<%
				for aplngIdx=0 to aplngRecCnt-1
					if aplngIdx = 0 then %>
						<option value="<%=apstrArray(0,aplngIdx)%>" selected><%=apstrArray(1,aplngIdx)%></option>
                    <%
					else 
					%>
						<option value="<%=apstrArray(0,aplngIdx)%>"><%=apstrArray(1,aplngIdx)%></option>
                    <%					
					end if
				next
				%>
			</select></td></tr>  
	</table>
　　<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	  <td align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8
				 if (ChkShinki()){frmKakunin.submit();}" id="button1" name="button1"></td>
	  <td align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub DelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
dim apTemp

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,apTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="select 大分類CD,大分類名称 from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		'データ削除
		objRS.Close

		on Error Resume next

		xStr ="DELETE from M_大分類" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & aglngDaibunruiCd
	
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
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub TourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
dim apTemp


	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,apTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 大分類CD from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		call asDisplayMsg(6)
		'データベース接続解除
		call cfCloseDatabase
	exit sub
	end if
	
	objRS.Close

'************* 変更 -S- Hayashida **************

	'xStr ="select 企業CD,大分類CD,大分類名称,科目CD,ﾕｰｻﾞID,更新日付 from M_大分類"
	'objRS.Open xStr,objConn,3,3
	'データ登録
	'objRS.AddNew 
	'objRS("企業CD") = aglngKigyoCd
	'objRS("大分類CD") = Request("hidDaibunruiCd")
	'objRS("大分類名称") = Request("hidDaibunruiNm")
	'objRS("科目CD") = Request("hidKamokuCd")
	'objRS("ﾕｰｻﾞID") = Session("LogonID")
	'objRS("更新日付") = cfSetDatetime() 
	'objRS.Update
	
	on Error Resume next

	'データ登録
	xStr ="INSERT INTO M_大分類 (" & _
	      " 企業CD" & _
	      ",大分類CD" & _
	      ",大分類名称" & _
	      ",科目CD" & _
	      ",更新日付" & _
	      ",ﾕｰｻﾞID" & _
		   ") VALUES (" & _
		   "" & aglngKigyoCd & _
		   "," & Request("hidDaibunruiCd") & _
		   ",'" & Request("hidDaibunruiNm") & "'" & _
		   "," & Request("hidKamokuCd") & _
		   ",'" & cfSetdatetime() & "'" & _
		   ",'" & Session("LogonID") & "'"
	
		objConn.execute xStr,apintRecCount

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
Sub asCopyTourokuHTML()
'************************************************************************
'*  関数名　　: Sub CopyTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 複写登録表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim apTemp
	dim apstrSQL     'SQL文
	dim apstrArray() '配列
	dim aplngRecCnt  'レコードカウント
	dim aplngIdx     '添え字
    dim aplngKoushinCd

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,apTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'科目名称リストで使用する配列にデータセット			
	apstrSQL="SELECT M_科目.科目CD,M_科目.科目名称 FROM M_科目" & _
	         " Where 企業CD = " & aglngKigyoCd

	'配列セット
	call cfMkArraySearchData(apstrSQL,aplngRecCnt,apstrArray,false)
	
	'SQL文作成
	apstrSQL ="select 科目CD from M_大分類" 
	apstrSQL = apstrSQL & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open apstrSQL,objConn
	
	'すでに削除されている場合にはこの後のSQL文に流し,その条件により削除HTMLを読み込む
	if not objRS.EOF then
		aplngKoushinCd = objRS("科目CD")
	end if
	objRS.close

	xStr ="select 大分類CD,大分類名称 from M_大分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		'HTML作成
		%>
		<body OnLoad="frmKakunin.txtDaibunruiCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table WIDTH="340px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類CD</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 80px" maxlength="4" value="<% = objRS("大分類CD") %>"></td></tr>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
		    <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiNm" value="<% = objRS("大分類名称") %>" style="HEIGHT: 22px; WIDTH: 260px"></td></tr>    
		<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>	
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select id="KamokuList" name="selKamoku" size="5" align="left"> 
				<%
				for aplngIdx=0 to aplngRecCnt-1
				    if clng(apstrArray(0,aplngIdx))=clng(aplngKoushinCd) then
				%>
				    <option value="<%=apstrArray(0,aplngIdx)%>" selected><%=apstrArray(1,aplngIdx)%></option>  
				<%
				    else
				%>
					<option value="<%=apstrArray(0,aplngIdx)%>"><%=apstrArray(1,aplngIdx)%></option>
				<%
				    end if
				next
				%>
			</select></td></tr>  

		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		  <td align="center">
			<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8; if(ChkShinki()){frmKakunin.submit();}" id="button1" name="button1"></td>
		  <td align="center">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
		</table>
		</form>
		</td></tr></table>
		</body>
		</html>
	<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asCancelKoushinHTML()
'************************************************************************
'*  関数名　　: Sub CancelKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim apstrSQL     'SQL文
	dim apstrArray() '配列
	dim aplngRecCnt  'レコードカウント
	dim aplngIdx       '添え字
    dim aplngKoushinCd
	
	'データベース接続
	call cfConnectDatabase
	
	'科目名称リストで使用する配列にデータセット			
	apstrSQL="SELECT M_科目.科目CD,M_科目.科目名称 FROM M_科目" & _
	         " Where 企業CD = " & aglngKigyoCd

	'配列セット
	call cfMkArraySearchData(apstrSQL,aplngRecCnt,apstrArray,false)
	
	'SQL文作成
	apstrSQL ="select 科目CD from M_大分類" 
	apstrSQL = apstrSQL & " where 企業CD = " & aglngKigyoCd & " and 大分類CD = " & Request("hidDaibunruiCd")
	objRS.Open apstrSQL,objConn
	aplngKoushinCd = objRS("科目CD")
	objRS.close
	'HTML作成
	%>
	<body OnLoad="frmKakunin.txtDaibunruiNm.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
	<td NOWRAP align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table WIDTH="340px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類CD</font></td>
	    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidDaibunruiCd") %></label>
	    <input type="hidden" name="txtDaibunruiCd" value="<% = Request("hidDaibunruiCd") %>"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
	    <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiNm" value="<% = Request("hidDaibunruiNm") %>" style="HEIGHT: 22px; WIDTH: 260px"></td></tr>    
	  <tr>
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>	
		  <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select id="KamokuList" name="selKamoku" size="5" align="left"> 
				<%
				for aplngIdx = 0 to aplngRecCnt-1
				    if clng(apstrArray(0,aplngIdx))=clng(aplngKoushinCd) then
				%>
				    <option value="<%=apstrArray(0,aplngIdx)%>" selected><%=apstrArray(1,aplngIdx)%></option>  
				<%
				    else
				%>
					<option value="<%=apstrArray(0,aplngIdx)%>"><%=apstrArray(1,aplngIdx)%></option>
				<%
				    end if
				next
				%>
			</select></td></tr>  

	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	  <td>
		<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9
				 if (ChkKakunin()){
					frmKakunin.submit();}" id="button1" name="button1"></td>
	  <td>
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
	  <td>
		<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="button2"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asCancelTourokuHTML()
'************************************************************************
'*  関数名　　: Sub CancelTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
dim apstrSQL     'SQL文
dim apstrArray() '配列
dim aplngRecCnt  'レコードカウント
dim aplngIdx        '添え字

'科目名称リストで使用する配列にデータセット			
apstrSQL="SELECT M_科目.科目CD,M_科目.科目名称 FROM M_科目" & _
         " Where 企業CD = " & aglngKigyoCd

'配列セット
call cfMkArraySearchData(apstrSQL,aplngRecCnt,apstrArray,true)

'HTML作成
	%>
	<body OnLoad="frmKakunin.txtDaibunruiCd.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
	<td NOWRAP align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table WIDTH="340px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類CD</font></td>
	    <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiCd" style="text-align:right" value="<% = Request("hidDaibunruiCd") %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="4"></td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類名称</font></td>
	    <td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>"><input name="txtDaibunruiNm" value="<% = Request("hidDaibunruiNm") %>" style="HEIGHT: 22px; WIDTH: 260px"></td></tr>    
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>	
		<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select id="KamokuList" name="selKamoku" size="5" align="left"> 
				<%
				for aplngIdx=0 to aplngRecCnt-1
					if clng(request("hidKamokuCd")) = clng(apstrArray(0,aplngIdx)) then %>
						<option value="<%=apstrArray(0,aplngIdx)%>" selected><%=apstrArray(1,aplngIdx)%></option>
                    <%
					else 
					%>
						<option value="<%=apstrArray(0,aplngIdx)%>"><%=apstrArray(1,aplngIdx)%></option>
                    <%					
					end if
				next
				%>
			</select></td></tr>  
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	  <td align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8
				 if (ChkShinki()){
					frmKakunin.submit();}" id="button1" name="button1"></td>
	  <td align="center">
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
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
		apstrMsg = "大分類コード「" & Request("hidDaibunruiCd") & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "大分類マスタが登録されていません"
	case 6
		apstrMsg = "大分類コード「" & Request("hidDaibunruiCd") & "」は登録済みです"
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
			<form action="meisai2.asp" method="post" target="fraMeisai" id="form1" name="form1">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="DaibunruiCd" value="<% = Request("hidDaibunruiCd") %>">
				<input type="hidden" name="DaibunruiNm" value="<% = Request("hidDaibunruiNm") %>">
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


