<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/02 Ver 001 ?A???d001?A??E?e  by ?c??
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=20
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%

	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngTenpoCd		'店舗コード
	Dim agstrTenpoNm		'店舗名称
	Dim aglngBumonCd		'部屋コード
	Dim agstrBumonNm		'部屋名称

	Dim agstrTenpoData()	'店舗検索結果データ
	Dim aglngTotalData		'店舗検索データ総数
	Dim agstrResultFlg		'検索結果フラグ
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim aglngKigyoCd		'企業コード
	Dim agstrBumonKana		'部屋かな名称
	
'本部・店舗区分処理分岐用変数定義
	Dim agintKbn			'店舗区分
	'メイン
	call asMain
	
sub asMain()

'本部・店舗区分処理分岐用変数定義
Dim xTempData()
Dim xTemp
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngTenpoCd = Request("hidTenpoCd")	'店舗コード
	agstrTenpoNm = Request("hidTenpoNm")	'店舗名称
	aglngBumonCd = Request("hidBumonCd")	'部屋コード
	agstrBumonNm = Request("hidBumonNm")	'部屋名称
	aglngKigyoCd = Session("wk_ComCD")		'企業コード
	'agstrBumonKana = Request("hidBumonKana")	'部屋ｶﾅ名称

	'フェイズ設定(hidPhaseは明細のボタンにより決定する)
	agintPhase = Request("hidPhase")
	
	
'本部・店舗区分処理分岐用変数定義
	xStr = "SELECT 店舗区分,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Session("WK_BrcCD")
	'cfMkArraySearchData
	'・・・xStr(指定抽出ﾃﾞｰﾀ)より,xTemp(件数),xTempData(検索結果を配列に格納),データベース接続解除ありなし
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_SUCCESS
		agintKbn = xTempData(0,0)
		if cint(agintKbn)<>1 then
			aglngTenpoCd = Session("wk_BrcCd")		'店舗コード
			agstrTenpoNm = xTempData(1,0)			'店舗名称
		end if

	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	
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
	//店舗ブランクチェック
	<% csIsBlank "document.frmKakunin.hidTenpoCd","店舗名称" %>
	//部屋名ブランクチェック
	<% csIsBlank "document.frmKakunin.hidBumonNm","部屋名称" %>
	//部屋名文字数チェック
	<% csChkLength "document.frmKakunin.hidBumonNm",NAME_MAXLENGTH %>	
	//部門ｶﾅ名ブランクチェック
	//<% 'csIsBlank "document.frmKakunin.hidBumonKana","部門ｶﾅ名称" %>
	//部門ｶﾅ名文字数チェック
	//<% 'csChkLength "document.frmKakunin.hidBumonKana",NAME_MAXLENGTH %>	
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{

	//部屋CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidBumonCd","部屋コード" %>
	//部屋CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidBumonCd" %>
	//部屋CD数値チェック
	<% csIsCode "document.frmKakunin.hidBumonCd" %>
	//店舗名称ブランクチェック,店舗名称文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}

//店舗名称の取得
function afSendTenpoNm()
{
//本部の場合,リストより店舗名称の取得
//??if (Session("wk_ComType") == "3") document.frmKakunin.hidTenpoNm.value = document.frmKakunin.hidTenpoCd[document.frmKakunin.hidTenpoCd.selectedIndex].text;
<% if Session("wk_ComType")="3" then %>	
	//alert(document.frmKakunin.hidTenpoCd[document.frmKakunin.hidTenpoCd.selectedIndex].text)
	document.frmKakunin.hidTenpoNm.value = document.frmKakunin.hidTenpoCd[document.frmKakunin.hidTenpoCd.selectedIndex].text;
<% end if %>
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
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="Select 店舗CD,店舗名称 from M_店舗 where 店舗区分=0 And 店舗CD = " & aglngTenpoCd & " and M_店舗.企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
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
					<font color="red"><strong>店舗コード「<% = aglngTenpoCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
		exit sub
	end if
	objRS.close
	set objRS=nothing

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="Select M_部屋.店舗CD,M_部屋.部屋CD,M_部屋.部屋名称,M_店舗.店舗名称 " &_
	      "from M_部屋 inner join M_店舗 on M_部屋.店舗CD = M_店舗.店舗CD and M_部屋.企業CD = M_店舗.企業CD " & _
		  "where M_部屋.店舗CD = " & aglngTenpoCd & " and M_部屋.部屋CD = " & aglngBumonCd & " and M_部屋.企業CD = " & aglngKigyoCd
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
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
					<font color="red"><strong>部屋コード「<% = aglngBumonCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		agstrTenpoNm = objRS("店舗名称")		'店舗名称
		agstrBumonNm = objRS("部屋名称")		'部屋名称
		'agstrBumonKana = objRS("部門ｶﾅ名称")	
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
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
	<body OnLoad="frmKakunin.hidBumonNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<!--
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngTenpoCd %></label>
						<input type="hidden" name="hidTenpoCd" value="<% =aglngTenpoCd %>"></td></tr>
				-->
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
						<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
						<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
				<tr>
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋コード</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngBumonCd %>
						<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>"></td></tr>
						
				<tr>
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonNm" value="<% = agstrBumonNm %>" style="HEIGHT: 22px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<!--
				<tr> 
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門ｶﾅ名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonKana" value="<% = agstrBumonKana %>" style="HEIGHT: 22px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    				
				-->
				
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
'HTML作成
	'M_店舗検索
	'SQL文
	xStr = "Select 店舗CD,店舗名称,店舗区分 from M_店舗 where 店舗区分=0 And M_店舗.企業CD = " & aglngKigyoCd & " order by 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asNullHTML_TenpoM
	case SQL_NG
	'Dbエラー時処理
		 call asErrorHTML_TenpoM
	end select
	
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidBumonCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table width="385px" height="26px" ALIGN="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

				<%'**** 5)本部の場合、店舗選択可能
				if cint(agintKbn)=1 then
				%>
					<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%'check%>
						<select size="1" id="GinkoCdList" name="hidTenpoCd" style="HEIGHT: 22px; WIDTH: 260px">
						<%
						
							call csMakeList(agstrTenpoData,0,1,aglngTenpoCd,false,aglngTotalData)
						%>	
						</select>
						<input type="hidden" name="hidTenpoNm">
						</td></tr>

				<%else%>
				
					<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
						<input type="hidden" name="hidTenpoCd" value="<% =aglngTenpoCd %>"></td></tr>
						<input type="hidden" name="hidTenpoNm" value="<% =agstrTenpoNm %>"></td></tr>  
				<%end if%>			
						
						
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋コード</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4" value="<%=aglngBumonCd%>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonNm" style="HEIGHT: 22px; WIDTH: 260px" value="<%=agstrBumonNm%>" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>                                         
				<!--  <tr>   				
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門ｶﾅ名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonKana" value="<% = agstrBumonKana %>" style="HEIGHT: 22px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    				
				-->
				</table>
				<p>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
				  <td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendTenpoNm();frmKakunin.hidPhase.value=8;
							 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apintRecCont	'更新レコード件数
on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="Select 部屋名称,更新日付,ﾕｰｻﾞID from M_部屋"
	xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部屋CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn,3,3
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4"><strong>部屋コード「<% = aglngBumonCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
'		objRS("部屋名称") = agstrBumonNm
'		objRS("部屋ｶﾅ名称")	= agstrBumonKana 
'		objRS("更新日付") = cfSetdatetime()
'		objRS("ﾕｰｻﾞID") = Session("LogonID")
'		objRS.Update 
		xStr = "UPDATE M_部屋 SET "
		xStr = xStr & "部屋名称 = '" & agstrBumonNm & "',"
		'xStr = xStr & "部屋ｶﾅ名称 = '" & agstrBumonKana & "',"
		xStr = xStr & "ユーザID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部屋CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
	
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_部屋 where 店舗CD = " & aglngTenpoCd & " AND 部屋CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd

	
	objConn.execute xStr,apintRecCont
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if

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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数
on error resume next

	'M_店舗存在チェック
	xStr ="Select 店舗CD from M_店舗 "
	xStr = xStr & "where 店舗CD = " & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 店舗CD,部屋CD from M_部屋"
	xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部屋CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	
	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4"><strong>部屋コード「<% = aglngBumonCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
				<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>">
				<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
				<input type="hidden" name="hidBumonNm" value="<% = agstrBumonNm %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
'	xStr ="Select 企業CD,店舗CD,部屋CD,部屋名称,部屋ｶﾅ名称,ユーザID,更新日付 from M_部屋"
'	xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部屋CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = aglngKigyoCd
'	objRS("店舗CD") = aglngTenpoCd
'	objRS("部屋CD") = aglngBumonCd
'	objRS("部屋名称") = agstrBumonNm
'	objRS("部屋ｶﾅ名称")	= agstrBumonKana 
'	objRS("更新日付") = cfSetdatetime() 
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS.Update

	xStr = "INSERT INTO M_部屋 ("
	xStr = xStr & "企業CD,店舗CD,部屋CD,部屋名称,ユーザID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & ","
	xStr = xStr & "'" & aglngTenpoCd & "',"
	xStr = xStr & "'" & aglngBumonCd & "',"
	xStr = xStr & "'" & agstrBumonNm & "',"
	'xStr = xStr & "'" & agstrBumonKana & "',"
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asNullHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afTenpoM_NONE_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=店舗マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afTenpoM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afTenpoM_ERROR_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afTenpoM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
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
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		'apstrMsg="DELETE from M_部屋 where 店舗CD = " & aglngTenpoCd & " AND 部屋CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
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




