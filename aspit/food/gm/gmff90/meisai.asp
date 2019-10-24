<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 1.1.0
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngKamokuCd		'科目コード
	Dim agstrKamokuNm		'科目名称
	Dim	aglngKigyoCd		'企業CD
	Dim aglngRecCnt			'更新件数
	Dim agstrKamokuTbl()	'集計科目配列
	Dim agstrSyukeiKubun	'集計区分
	Dim agstrSyukeiKamoku	'集計科目
	Dim agstrKeihiKubun		'経費区分
	Dim agstrYosanKubun		'予算区分
	Dim agstrRiritsu		'利率
	Dim agintKanrihiKbn		'管理費区分
	Dim agintGyoNo			'行番号
	Dim agstrJinkenhiKubun  '人件費区分

	Dim agintPhase		'ﾌｪｰｽﾞ

	dim apstrEigyouTbl()    '企業テーブル
	Dim apEigyouIdCnt		'企業検索件数
	dim aglngCnt            'ループｶｳﾝﾄで使用
	dim agEigyoucdhid		'営業所CDの保持用
	dim aglngEigyoukuNo	'営業所コードの保存用
	dim aglngEigyoukuName'営業所名
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngEigyoukuNo = Request("hidEigyoukuNo")		'営業コード
	aglngEigyoukuName = Request("hidEigyoukuName")		'営業コード
	aglngKamokuCd = Request("hidKamokuCd")			'科目コード
	agstrKamokuNm = Request("hidKamokuNm")			'科目名称
	agstrSyukeiKubun = Request("hidSyukeiKubun")	'集計区分
	agstrSyukeiKamoku = Request("hidSyukeiKamoku")	'集計科目
	agstrKeihiKubun = Request("hidKeihiKubun")		'経費区分
	agstrYosanKubun = Request("hidYosanKubun")		'予算区分
	agstrRiritsu = Request("hidRiritsu")			'利率

	if agstrRiritsu = "" then
		agstrRiritsu = 0
	end if
	
	if Request("hidPhase") = "" then '初期起動チェック
		Call asDisplayMsg(95)
		exit sub
	end if
	
	if Request("hidKanrihiKbn") = "" Then
		agintKanrihiKbn = 0		'管理費区分
	else
		agintKanrihiKbn = Request("hidKanrihiKbn")		'管理費区分
	end if

	agintGyoNo = Request("hidGyoNo")				'行番号

	if Request("hidJinkenhiKbn") = "" Then
		agstrJinkenhiKubun = 0		                    '人件費区分
	else
		agstrJinkenhiKubun = Request("hidJinkenhiKbn")	'人件費区分
	end if

	aglngKigyoCd = Session("wk_ComCD")
	
	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	if agintphase ="" then asDisplayMsg(100)
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asGetEigyouName(1)		'営業所検索
		call asMeisaiHTML
	Case 2
	'新規登録
		call asGetEigyouName(0)		'営業所検索
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asGetEigyouName(0)		'営業所検索
		call asShinkiHTML	
	Case 4
	'複写登録
		call asGetEigyouName(0)		'営業所検索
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
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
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

	
	//科目名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidKamokuNm","仕分ｸﾞﾙｰﾌﾟ名称" %>
	<% csChkLength "document.frmKakunin.hidKamokuNm","20" %>
	

	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//科目CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidKamokuCd","仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ" %>
	<% csToHankaku "document.frmKakunin.hidKamokuCd" %>
	<% csIsCode "document.frmKakunin.hidKamokuCd" %>
	
	if (afChkKakunin()==false){return false};
	return true;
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
'*  機能概要　: 明細表示時のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xTempTbl()
Dim xTemp
	
	'SQL文作成
	xStr =" SELECT 仕分ｸﾞﾙｰﾌﾟ名称, 仕分ｸﾞﾙｰﾌﾟCD, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ "
	xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
	xStr = xStr & " AND 営業所CD=" & aglngEigyoukuNo
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aglngKamokuCd 
	
	Select case cfMkArraySearchData(xStr,xTemp,xTempTbl,True)
	case SQL_SUCCESS
		agstrKamokuNm = xTempTbl(0,0)
		agstrSyukeiKubun = xTempTbl(1,0)

		call asMeisaiHTML
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmff90")
		call asDisplayMsg(99)
	end select
end sub
%>

<%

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
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************

Dim apstrEnable
Dim i 

	'HTML作成
	call asHTML_HEADDER
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	

%>
	<body OnLoad="frmKakunin.hidKamokuNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="400px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr><P><CENTER><FONT color=red >　</FONT></CENTER></tr>
				<tr>
					<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名</font></td>
					
					<td bgcolor="<% = MASTER_TABLE_FIELD %>"><%= aglngEigyoukuName%>
						<input type="hidden" name="hidEigyoukuNo" value="<% =aglngEigyoukuNo  %>" style="HEIGHT: 22px; WIDTH: 220px" maxlength="20">
						<input type="hidden" name="hidEigyoukuName" value="<% =aglngEigyoukuName  %>" style="HEIGHT: 22px; WIDTH: 220px" maxlength="20">

					</td>
				</tr>
				
				<tr>
					<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white" maxlength="4">仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td width="280px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngKamokuCd %>
						<input type="hidden" name="hidKamokuCd" value="<% = aglngKamokuCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕分ｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKamokuNm"  maxlength="20" value="<% = agstrKamokuNm %>" style="HEIGHT: 22px; WIDTH: 220px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    

				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px"
								 onclick="if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px"  
								onclick="if (afChkKakunin()){frmKakunin.hidPhase.value=7;frmKakunin.submit();}" id="button2" name="button2" <%=apstrEnable%>></td>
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
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim i 
'HTML作成
	call asHTML_HEADDER
	
%>
	<body OnLoad="frmKakunin.hidKamokuCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="400px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr><P><CENTER><FONT color=red >　</FONT></CENTER></tr>

				<tr>
					<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名</font></td>
					
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" name="hidEigyoukuNo" style="HEIGHT: 20px; WIDTH: 300px">
		
						<%  aglngCnt=0
							do until aglngCnt >= apEigyouIdCnt  
								if clng(Request("hidEigyoukuNo")) = clng(apstrEigyouTbl(0,aglngCnt)) then %>
									<option value="<%= apstrEigyouTbl(0,aglngCnt)%>" selected ><%= apstrEigyouTbl(1,aglngCnt) %></option>
								<% else %>
									
									<option value="<%= apstrEigyouTbl(0,aglngCnt)%>" ><%= apstrEigyouTbl(1,aglngCnt) %></option>
								<%  
							    end if
							aglngCnt = aglngCnt + 1
							loop  %>
							
					</select>
					</td>
				</tr>
				<tr>
					<td width="90px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td width="280px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="4" type="text" name="hidKamokuCd" style="HEIGHT: 22px; WIDTH: 50px;text-align:right" value="<% = aglngKamokuCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕分ｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="20" name="hidKamokuNm" value="<% = agstrKamokuNm %>" style="HEIGHT: 22px; WIDTH: 220px">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    


				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();" id="reset1" name="reset1"></td></tr>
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
'*  版数　　　: 002
'*  機能概要　: データ更新時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
dim xTemp

	'データベース接続
	call cfConnectDatabase
	
	'企業仕入先マスタ内データ存在チェック
	xStr ="select 仕入先CD from M_仕入先 where 仕入先CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	

	xStr =" SELECT 仕入先CD, 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ "
	xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
	xStr = xStr & " AND 営業所CD=" & aglngEigyoukuNo
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aglngKamokuCd 
	

	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else

		on Error Resume next

		if agintKanrihikbn = -1 Then
			agintKanrihikbn = 0 
		end if
	
		if agintGyoNo = "" Then
			agintGyoNo = 0 
		end if
			
		'データ更新
		xStr ="UPDATE M_仕分ｸﾞﾙｰﾌﾟ SET"  
		xStr = xStr & " 仕分ｸﾞﾙｰﾌﾟ名称='" & agstrKamokuNm & "'" 
		xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
		xStr = xStr & " AND 営業所CD=" & aglngEigyoukuNo
		xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aglngKamokuCd 

	      
		objConn.execute xStr,aglngRecCnt
		
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		Else
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmff90")
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(94)
		End If

	end if
	objRS.Close
	'データベース接続解除
	call cfCloseDatabase
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apintValue
	
	on Error Resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr =" delete FROM M_仕分ｸﾞﾙｰﾌﾟ設定 " 
	xStr = xStr & " WHERE  " 
	xStr = xStr & " 仕入先CD= " & aglngKigyoCd
	xStr = xStr & " AND 営業所CD=" &  aglngEigyoukuNo
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aglngKamokuCd

	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		'ｸﾞﾙｰﾌﾟ設定の削除完了
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
	End If


	xStr ="delete from M_仕分ｸﾞﾙｰﾌﾟ "  
	xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
	xStr = xStr & " AND 営業所CD=" & aglngEigyoukuNo
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aglngKamokuCd 
	
	objConn.execute xStr,aglngRecCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(3)
	Else
		'ｴﾗｰﾛｸﾞ
		call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmff90")
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(93)
	End If

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: データ登録時のHTML文作成(確認asp→明細.asp)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
dim xTemp

	'データベース接続
	call cfConnectDatabase
	
	'企業仕入先マスタ内データ存在チェック
	xStr ="select 仕入先CD from M_仕入先 where 仕入先CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	
	
	xStr =" SELECT 仕入先CD, 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " FROM M_仕分ｸﾞﾙｰﾌﾟ "
	xStr = xStr & " WHERE 仕入先CD=" & aglngKigyoCd 
	xStr = xStr & " AND 営業所CD=" & aglngEigyoukuNo
	xStr = xStr & " AND 仕分ｸﾞﾙｰﾌﾟCD=" & aglngKamokuCd 
	

	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	objRS.Close
	
	xStr =" INSERT INTO M_仕分ｸﾞﾙｰﾌﾟ(" 
	xStr = xStr & " 仕入先CD, 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD, 仕分ｸﾞﾙｰﾌﾟ名称, ﾕｰｻﾞID, 更新日付 "
	xStr = xStr & " ) VALUES ("
	xStr = xStr & "'" & aglngKigyoCd & "'"
	xStr = xStr & ",'" & aglngEigyoukuNo & "'"
	xStr = xStr & ",'" & aglngKamokuCd & "'"
	xStr = xStr & ",'" & agstrKamokuNm & "'"
	xStr = xStr & ",'" & Session("LogonID") & "'"
	xStr = xStr & ",'" & cfSetdatetime() & "'" & ")"

		objConn.execute xStr,aglngRecCnt
		If ERR.NUMBER = 0 Then
		
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(2)
		Else
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "afGetMeisai(meisai.asp):" & err.Description, "Error","gmff90")

			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(92)
		End If

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>
<%
sub asGetEigyouName(xflgas)
'************************************************************************
'*  関数名　　: asGetKigyouName() 
'*  版数　　　: 001
'*  機能概要　: 営業所データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:  xflgas = 0 新規処理　　　= 1 更新処理
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	dim agstrResultFlg
	
	
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	


	xstr = "SELECT 営業所CD, 営業所略称 FROM M_仕入先営業所 "
	xstr = xstr &  "where 仕入先CD = " & aglngKigyoCd 
	
	If Session("Wk_BrcCd") <> "0" Then
		xStr = xStr & " AND 営業所CD = " & clng(Session("Wk_BrcCd"))
	Else
		xstr = xstr &  "UNION SELECT 9999,'全営業所' "
		xStr = xStr & " UNION SELECT 0, '未設定'"
	End If
	
		
	agstrResultFlg = cfMkArraySearchData(xStr,apEigyouIdCnt, apstrEigyouTbl, false)
	Select Case agstrResultFlg
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xstr, "Error", "gmff90")
			Call asDisplayMsg(99)
			Exit sub
	End Select


	call cfCloseDatabase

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
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrMsg
Dim apstrKubun

	select case apintMsgCd
	case 1
		apstrMsg = "仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ「" & aglngKamokuCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 6
		apstrMsg = "仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ「" & aglngKamokuCd & "」は登録済みです"
	case 7
		apstrMsg = "仕分ｸﾞﾙｰﾌﾟｺｰﾄﾞ「" & agstrSyukeiKamoku & "」は、他のユーザにより<br>データが削除されています"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください" 		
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
					<input type="hidden" name="hidKamokuCd" value="<% = aglngKamokuCd %>">
					<input type="hidden" name="hidKamokuNm" value="<% = agstrKamokuNm %>">
					<input type="hidden" name="hidSyukeiKubun" value="<% = agstrSyukeiKubun %>">
					<input type="hidden" name="hidSyukeiKamoku" value="<% = agstrSyukeiKamoku %>">
					<input type="hidden" name="hidKeihiKubun" value="<% = agstrKeihiKubun %>">
					<input type="hidden" name="hidJinkenhiKbn" value="<% = agstrJinkenhiKubun %>">
					<input type="hidden" name="hidYosanKubun" value="<% = agstrYosanKubun %>">
					<input type="hidden" name="hidRiritsu" value="<% = agstrRiritsu %>">
					<input type="hidden" name="hidKanrihiKbn" value="<% = agintKanrihikbn %>">
					<input type="hidden" name="hidGyoNo" value="<% = agintGyoNo %>">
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
    	         



