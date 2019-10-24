<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/11 Ver 001 版数を001とする  by 志藤
'*  　　　　　　　: 2001/09/27 Ver 002 項目追加  by 林田
'*  　　　　　　　: 2002/01/15 Ver 2.0.0 項目追加  by にしむら
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=30
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngBusyoCd		'部署コード
	Dim agstrBusyoNm		'部署名称
	Dim agstrSeisansei		'標準生産性
	Dim agstrSekkyakusu		'標準接客数
	Dim agintPhase			'ﾌｪｰｽﾞ
'Ins Hayashida -S- 2001/09/27
	Dim aglngBusyoJyoiCd	'部署上位コード
'Ins Hayashida -E- 2001/09/27
'ins-sta Rev 2.0.0 by にしむら
	Dim agcurMentTime		'調整時間
	Dim agcurMentDirect		'調整方向
'ins-end Rev 2.0.0 

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngBusyoCd = Request("hidBusyoCd")		'部署コード
	agstrBusyoNm = Request("hidBusyoNm")		'部署名称
	agstrSeisansei = Request("hidSeisansei")	'標準生産性
	agstrSekkyakusu = Request("hidSekkyakusu")	'標準接客数
'Ins Hayashida -S- 2001/09/27
	aglngBusyoJyoiCd = Request("hidBusyoJyoiCd")'部署上位コード
	if aglngBusyoJyoiCd<>"0" and aglngBusyoJyoiCd<>"1" then
		aglngBusyoJyoiCd="0"
	end if
'Ins Hayashida -E- 2001/09/27
'ins-sta Rev 2.0.0 by にしむら 
	agcurMentTime= ccur(Request("hidMentTimehh")) + ccur(Request("hidMentTimemm")) / 60		'調整時間
	agcurMentDirect= Request("hidMentDirect")	'調整方向
'ins-end Rev 2.0.0 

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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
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
	//部署名ブランクチェック
	<% csIsBlank "document.frmKakunin.hidBusyoNm","部署名" %>
	//部署名文字数チェック
	<% csChkLength "document.frmKakunin.hidBusyoNm",NAME_MAXLENGTH %>
	//標準生産性チェック
	if (csFuncIsBlank(document.frmKakunin.hidSeisansei,"標準生産性")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidSeisansei)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidSeisansei,5,0)==false){return false;}
	//標準接客数チェック
	if (csFuncIsBlank(document.frmKakunin.hidSekkyakusu,"標準接客数")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidSekkyakusu)==false){return false;}
	if (csFuncIsNumeric2(document.frmKakunin.hidSekkyakusu,2,3)==false){return false;}
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//部署CDブランクチェック
	if (csFuncIsBlank(document.frmKakunin.hidBusyoCd,"部署CD")==false){return false;}
	//部署CDを全角から半角へ変換
	if (csFuncToHankaku(document.frmKakunin.hidBusyoCd)==false){return false;}
	//部署CD数値チェック
	<% csIsCode "document.frmKakunin.hidBusyoCd" %>
	//部署名ブランクチェック,部署名文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2002/01/15 Ver 2.0.0 版数を001とする  by にしむら
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	'-------------------- ins-sta Rev 2.0.0 by にしむら --------------------
	xStr = "Select 部署CD,部署上位CD,部署名称,標準生産性,標準接客数,調整時間,調整方向 from M_部署 where 部署CD = " & aglngBusyoCd 
	'xStr = "Select 部署CD,部署上位CD,部署名称,標準生産性,標準接客数 from M_部署 where 部署CD = " & aglngBusyoCd 
	'-------------------------- ins-end Rev 2.0.0 -------------------------
	xStr = xStr & " and 企業CD = " & Session("wk_ComCD")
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
					<font color="red"><strong>部署コード「<% = aglngBusyoCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
	else
		agstrBusyoNm = objRS("部署名称")				'部署名称
		agstrSeisansei = objRS("標準生産性")			'標準生産性
		agstrSekkyakusu = objRS("標準接客数")		'標準接客数
		aglngBusyoJyoiCd=objRS("部署上位CD")			'部署上位CD
		'-------------------- ins-sta Rev 2.0.0 by にしむら --------------------
		agcurMentTime= ccur(objRS("調整時間"))		'調整時間
		agcurMentDirect= ccur(objRS("調整方向"))		'調整方向
		'-------------------------- ins-end Rev 2.0.0 -------------------------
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2002/01/15 Ver 2.0.0 版数を001とする  by にしむら
'************************************************************************
Dim apstrEnable
'ins-sta Rev 2.0.0 by にしむら
dim apintIdx
'ins-end Rev 2.0.0	

	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
	'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidBusyoNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="405px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

				<!-- Ins Hayashida 2001/09/27 S -->
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署上位コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<SELECT name="hidBusyoJyoiCd" style="HEIGHT: 22px;WIDTH: 80px;">
							<OPTION value="0" <%if aglngBusyoJyoiCd="0" then %>SELECTED<%end if%>>ホール</OPTION>
							<OPTION value="1" <%if aglngBusyoJyoiCd="1" then %>SELECTED<%end if%>>キッチン</OPTION>
						</SELECT>
						</td></tr>
				<!-- Ins Hayashida 2001/09/27 E -->

				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngBusyoCd %>
						<input type="hidden" name="hidBusyoCd" value="<% = aglngBusyoCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署名称</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBusyoNm" value="<% = agstrBusyoNm %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">標準生産性</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidSeisansei" value="<% = agstrSeisansei %>" style="HEIGHT: 21px; WIDTH: 60px;text-align:right" maxlength="5">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">標準接客数</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidSekkyakusu" value="<% = agstrSekkyakusu %>" style="HEIGHT: 21px; WIDTH: 60px;text-align:right" maxlength="6">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>      
				
				<!-- Ins-sta Rev 2.0.0 by にしむら -->
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調整時間</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<SELECT name="hidMentTimehh" style="HEIGHT: 22px;WIDTH: 35px;">
					<% for apintIdx = 0 to 3 %>
						<% if apintidx = fix(agcurMentTime) then %>
							<OPTION value=" <% = apintIdx %> "SELECTED><% = apintIdx %></OPTION>
						<% else %>
							<OPTION value=" <% = apintIdx %> "><% = apintIdx %></OPTION>
						<% end if %>
					<% next %>
						</SELECT>時間
						<SELECT name="hidMentTimemm" style="HEIGHT: 22px;WIDTH: 40px;">
					<% for apintIdx = 0 to 3 %>
						<% if apintidx * 15 = (agcurMentTime - fix(agcurMentTime)) * 60 then %>
							<OPTION value=" <% = apintIdx * 15 %> "SELECTED>
						<% else %>
							<OPTION value=" <% = apintIdx * 15 %> ">
						<% end if %>
						<% if apintIdx = 0 then %>
							00</OPTION>
						<% else %>
							<% = apintIdx * 15 %></OPTION>
						<% end if %>
					<% next %>
						</SELECT>分</td></tr>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調整方向</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if agcurMentDirect = 0 then %>
					<input type="radio" value="0" name="hidMentDirect" checked>前
					<input type="radio" value="1" name="hidMentDirect">後</td></tr>
				<% else %>
					<input type="radio" value="0" name="hidMentDirect">前
					<input type="radio" value="1" name="hidMentDirect" checked>後</td></tr>
				<% end if %>
				<!-- Ins-end Rev 2.0.0 -->
				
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
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <% = apstrEnable %>></td>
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
'HTML作成
	call asHTML_HEADDER
'ins-sta Rev 2.0.0 by にしむら
dim apintIdx
'ins-end Rev 2.0.0	
%>
	<body OnLoad="frmKakunin.hidBusyoCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="405px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

				<!-- Ins Hayashida 2001/09/27 S -->
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署上位コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<SELECT name="hidBusyoJyoiCd" style="HEIGHT: 22px;WIDTH: 80px;">
							<OPTION value="0" <%if aglngBusyoJyoiCd="0" then %>SELECTED<%end if%>>ホール</OPTION>
							<OPTION value="1" <%if aglngBusyoJyoiCd="1" then %>SELECTED<%end if%>>キッチン</OPTION>
						</SELECT>
						</td></tr>
				<!-- Ins Hayashida 2001/09/27 E -->

				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="4" type="text" name="hidBusyoCd" style="HEIGHT: 21px; WIDTH: 50px;text-align:right" value="<% = aglngBusyoCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署名称</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBusyoNm" value="<% = agstrBusyoNm %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>   
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">標準生産性</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidSeisansei" value="<% = agstrSeisansei %>" style="HEIGHT: 21px; WIDTH: 60px;text-align:right" maxlength="5">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">標準接客数</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidSekkyakusu" value="<% = agstrSekkyakusu %>" style="HEIGHT: 21px; WIDTH: 60px;text-align:right" maxlength="6">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>     

				<!-- Ins-sta Rev 2.0.0 by にしむら -->
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調整時間</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<SELECT name="hidMentTimehh" style="HEIGHT: 22px;WIDTH: 35px;">
					<% for apintIdx = 0 to 3 %>
						<% if apintidx = fix(agcurMentTime) then %>
							<OPTION value=" <% = apintIdx %> "SELECTED><% = apintIdx %></OPTION>
						<% else %>
							<OPTION value=" <% = apintIdx %> "><% = apintIdx %></OPTION>
						<% end if %>
					<% next %>
						</SELECT>時間
						<SELECT name="hidMentTimemm" style="HEIGHT: 22px;WIDTH: 40px;">
					<% for apintIdx = 0 to 3 %>
						<% if apintidx * 15 = (agcurMentTime - fix(agcurMentTime)) * 60 then %>
							<OPTION value=" <% = apintIdx * 15 %> "SELECTED>
						<% else %>
							<OPTION value=" <% = apintIdx * 15 %> ">
						<% end if %>
						<% if apintIdx = 0 then %>
							00</OPTION>
						<% else %>
							<% = apintIdx * 15 %></OPTION>
						<% end if %>
					<% next %>
						</SELECT>分</td></tr>
				<tr>
					<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調整方向</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if agcurMentDirect = 0 then %>
					<input type="radio" value="0" name="hidMentDirect" checked>前
					<input type="radio" value="1" name="hidMentDirect">後</td></tr>
				<% else %>
					<input type="radio" value="0" name="hidMentDirect">前
					<input type="radio" value="1" name="hidMentDirect" checked>後</td></tr>
				<% end if %>
				<!-- Ins-end Rev 2.0.0 -->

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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	Dim apintRecCont	'更新レコード件数
on error resume next
	'データベース接続
	call cfConnectDatabase
	
	'-------------------- ins-sta Rev 2.0.0 by にしむら --------------------
	xStr ="Select 部署CD,部署上位CD,部署名称,標準生産性,標準接客数,調整時間,調整方向,更新日付,ﾕｰｻﾞID from M_部署 where 部署CD = " & aglngBusyoCd 
	'xStr ="Select 部署CD,部署上位CD,部署名称,標準生産性,標準接客数,更新日付,ﾕｰｻﾞID from M_部署 where 部署CD = " & aglngBusyoCd 
	'-------------------------- ins-end Rev 2.0.0 -------------------------
	xStr = xStr & " and 企業CD = " & Session("wk_ComCD")	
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
				<center><font color="red"><strong>部署コード「<% = aglngBusyoCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		xStr = "UPDATE M_部署 SET "
		xStr = xStr & "部署上位CD = " & aglngBusyoJyoiCd & ","
		xStr = xStr & "部署名称 = '" & agstrBusyoNm & "',"
		xStr = xStr & "標準生産性 = " & agstrSeisansei & ","
		xStr = xStr & "標準接客数 = " & agstrSekkyakusu & ","
		'-------------------- ins-sta Rev 2.0.0 by にしむら --------------------
		xStr = xStr & "調整時間 = " & agcurMentTime & ","
		xStr = xStr & "調整方向 = " & agcurMentDirect & ","
		'-------------------------- ins-end Rev 2.0.0 -------------------------
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 部署CD = " & aglngBusyoCd  & " "
		xStr = xStr & "and 企業CD = " & Session("wk_ComCD")	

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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_部署 where 部署CD = " & aglngBusyoCd
	xStr = xStr & " and 企業CD = " & Session("wk_ComCD")	
	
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apintRecCont	'更新レコード件数
on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 部署CD from M_部署 where 部署CD = " & aglngBusyoCd 
	xStr = xStr & " and 企業CD = " & Session("wk_ComCD")	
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
				<center><font color="red" size="4"><strong>部署コード「<% = aglngBusyoCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidBusyoCd" value="<% = aglngBusyoCd %>">
				<input type="hidden" name="hidBusyoNm" value="<% = agstrBusyoNm %>">
	<!-- Ins Hayashida 2001/09/27 S -->
				<input type="hidden" name="hidSeisansei" value="<% = agstrSeisansei %>">
				<input type="hidden" name="hidSekkyakusu" value="<% = agstrSekkyakusu %>">
				<input type="hidden" name="hidBusyoJyoiCd" value="<% = aglngBusyoJyoiCd %>">
	<!-- Ins Hayashida 2001/09/27 E -->
	<!-- ins-sta Rev 2.0.0 by にしむら -->
				<input type="hidden" name="hidMentTimehh" value="<% = fix(agcurMentTime) %>">
				<input type="hidden" name="hidMentTimemm" value="<% = agcurMentTime - fix(agcurMentTime) * 60 %>">
				<input type="hidden" name="hidMentDirect" value="<% = agcurMentDirect %>">
	<!-- ins-sta Rev 2.0.0 -->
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
	
	'データ登録
	xStr = "INSERT INTO M_部署 ("
	'-------------------- ins-sta Rev 2.0.0 by にしむら --------------------
	xStr = xStr & "企業CD,部署CD,部署上位CD,部署名称,標準生産性,標準接客数,調整時間,調整方向,ﾕｰｻﾞID,更新日付"
	'xStr = xStr & "企業CD,部署CD,部署上位CD,部署名称,標準生産性,標準接客数,ﾕｰｻﾞID,更新日付"
	'-------------------------- ins-end Rev 2.0.0 -------------------------
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("wk_ComCD") & ","
	xStr = xStr & aglngBusyoCd & ","
	xStr = xStr & aglngBusyoJyoiCd & ","
	xStr = xStr & "'" & agstrBusyoNm & "',"
	xStr = xStr & agstrSeisansei & ","
	xStr = xStr & agstrSekkyakusu & ","
	'-------------------- ins-sta Rev 2.0.0 by にしむら --------------------
	xStr = xStr & agcurMentTime & ","
	xStr = xStr & agcurMentDirect & ","
	'-------------------------- ins-end Rev 2.0.0 -------------------------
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
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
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




