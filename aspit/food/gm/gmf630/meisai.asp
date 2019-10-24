<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/09/25 Ver 001 版数を001とする  by 志藤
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
	Dim aglngTokuisakiCd	'得意先コード
	Dim agstrTokuisakiNm	'得意先名称
	Dim agstrBusyoNm		'部署名
	Dim agstrNm				'氏名
	Dim agstrYubin			'郵便番号
	Dim agstrAddress1		'住所1
	Dim agstrAddress2		'住所2
	Dim agstrTel			'電話番号
	Dim agstrFax			'FAX番号
	Dim agstrMailAdd		'ﾒｰﾙｱﾄﾞﾚｽ
	Dim agstrShimebi		'締日
	Dim agstrSite			'ｻｲﾄ
	Dim agstrNyukinbi		'入金日
	Dim agstrNyukinhou		'入金方法

	Dim agintPhase			'ﾌｪｰｽﾞ
		
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngTokuisakiCd = Request("hidTokuisakiCd")		'得意先コード
	agstrTokuisakiNm = Request("hidTokuisakiNm")		'得意先名称
	agstrBusyoNm = Request("hidBusyoNm")				'部署名
	agstrNm = Request("hidNm")							'氏名
	agstrYubin = Request("hidYubin")					'郵便番号
	agstrAddress1 = Request("hidAddress1")				'住所1
	agstrAddress2 = Request("hidAddress2")				'住所2
	agstrTel = Request("hidTel")						'電話番号
	agstrFax = Request("hidFax")						'FAX番号
	agstrMailAdd = Request("hidMailAdd")				'ﾒｰﾙｱﾄﾞﾚｽ
	agstrShimebi = Request("hidShimebi")				'締日
	agstrSite = Request("hidSite")						'ｻｲﾄ
	agstrNyukinbi = Request("hidNyukinbi")				'入金日
	agstrNyukinhou = Request("hidNyukinhou")			'入金方法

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
		agstrShimebi = 0
		agstrNyukinbi = 99
		call asShinkiHTML
	Case 3
	'登録キャンセル時表示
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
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
	//得意先名チェック
	if (csFuncIsBlank(document.frmKakunin.hidTokuisakiNm,"得意先名")==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidTokuisakiNm,50)==false){return false;}
	//部署名チェック
	if (csFuncChkLength(document.frmKakunin.hidBusyoNm,30)==false){return false;}
	//氏名チェック
	if (csFuncIsBlank(document.frmKakunin.hidNm,"氏名")==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidNm,50)==false){return false;}
	//郵便番号チェック
	if (csFuncIsBlank(document.frmKakunin.hidYubin,"郵便番号")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidYubin)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidYubin,8)==false){return false;}
	//住所1&2チェック
	if (csFuncIsBlank(document.frmKakunin.hidAddress1,"住所1")==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidAddress1,50)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidAddress2,50)==false){return false;}
	//電話番号&FAX&メールアドレスチェック
	if (csFuncIsBlank(document.frmKakunin.hidTel,"電話番号")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidTel)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidTel,13)==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidFax)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidFax,13)==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidMailAdd)==false){return false;}
	if (csFuncChkLength(document.frmKakunin.hidMailAdd,50)==false){return false;}
	if (csFuncChkZenkaku(document.frmKakunin.hidMailAdd)==false){return false};			
	//締日,サイト,入金日,入金方法設定
	afSetList();
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//得意先CDブランクチェック
	if (csFuncIsBlank(document.frmKakunin.hidTokuisakiCd,"得意先CD")==false){return false;}
	if (csFuncToHankaku(document.frmKakunin.hidTokuisakiCd)==false){return false;}
	<% csIsCode "document.frmKakunin.hidTokuisakiCd" %>

	if (afChkKakunin()==false){return false};
	return true;
}
//リストボックスのデータを設定
function afSetList()
{
	//締日,サイト,入金日,入金方法設定
	frmKakunin.hidShimebi.value = frmKakunin.selShimebi.value;
	frmKakunin.hidSite.value = frmKakunin.selSite.value;
	frmKakunin.hidNyukinbi.value = frmKakunin.selNyukinbi.value;
	frmKakunin.hidNyukinhou.value = frmKakunin.selNyukinhou.value;
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncChkLength %>
<% call csFuncChkZenkaku %>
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr = "Select 得意先CD,得意先名称,部署名,氏名,郵便番号,住所1,住所2,電話番号,FAX番号,ﾒｰﾙｱﾄﾞﾚｽ,"
	xStr = xStr & "締日,ｻｲﾄ,入金日,入金方法 from M_得意先 where 得意先CD = " & aglngTokuisakiCd 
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
					<font color="red" size="4"><strong>得意先コード「<% = aglngTokuisakiCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
	else
		agstrTokuisakiNm = objRS("得意先名称")		'得意先名称
		agstrBusyoNm = objRS("部署名")				'部署名
		agstrNm = objRS("氏名")						'氏名
		agstrYubin = objRS("郵便番号")				'郵便番号
		agstrAddress1 = objRS("住所1")				'住所1
		agstrAddress2 = objRS("住所2")				'住所2
		agstrTel = objRS("電話番号")					'電話番号
		agstrFax = objRS("FAX番号")					'FAX番号
		agstrMailAdd = objRS("ﾒｰﾙｱﾄﾞﾚｽ")			'ﾒｰﾙｱﾄﾞﾚｽ
		agstrShimebi = objRS("締日")					'締日
		agstrSite = objRS("ｻｲﾄ")					'ｻｲﾄ
		agstrNyukinbi = objRS("入金日")				'入金日
		agstrNyukinhou = objRS("入金方法")			'入金方法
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apstrEnable
Dim i
Dim apstrTemp

	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
	'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidTokuisakiNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="460px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">得意先コード</font></td>
					<td noWrap width="360px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngTokuisakiCd %>
						<input type="hidden" name="hidTokuisakiCd" value="<% = aglngTokuisakiCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">得意先名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTokuisakiNm" value="<% = agstrTokuisakiNm %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署名</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBusyoNm" value="<% = agstrBusyoNm %>" style="HEIGHT: 21px; WIDTH: 260px;" maxlength="30">
						</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">氏名</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidNm" value="<% = agstrNm %>" style="HEIGHT: 21px; WIDTH: 260px;" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">郵便番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidYubin" value="<% = agstrYubin %>" style="HEIGHT: 21px; WIDTH: 70px;" maxlength="8">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						(例) 999-9999</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">住所1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidAddress1" value="<% = agstrAddress1 %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">住所2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidAddress2" value="<% = agstrAddress2 %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTel" value="<% = agstrTel %>" style="HEIGHT: 21px; WIDTH: 105px;" maxlength="13">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						(例) 999-999-9999</td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidFax" value="<% = agstrFax %>" style="HEIGHT: 21px; WIDTH: 105px;" maxlength="13">
						(例) 999-999-9999</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メールアドレス</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMailAdd" value="<% = agstrMailAdd %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">締日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selShimebi" style="WIDTH: 55px">
						<%for i=1 to 27
							if cstr(agstrShimebi) = cstr(i) then%>
								<option selected value="<%=i%>"><%=i%></option>
							<%else%>
								<option value="<%=i%>"><%=i%></option>
							<%end if
						next
						if cstr(agstrShimebi) = "99" then%>
							<option selected value="99">月末</option>
						<%else%>
							<option value="99">月末</option>
						<%end if
						if cstr(agstrShimebi) = "0" then%>
							<option selected value="0">随時</option>
						<%else%>
							<option value="0">随時</option>
						<%end if%>
						</select><input type="hidden" name="hidShimebi">
					</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">サイト</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selSite" style="WIDTH: 70px">
						<%for i=0 to 9
							select case i
							case 0
								apstrTemp = "当月"
							case 1
								apstrTemp = "翌月"
							case 2
								apstrTemp = "翌々月"
							case else
								apstrTemp = i & "ヵ月後"
							end select
							if cstr(agstrSite) = cstr(i) then%>
								<option selected value="<%=i%>"><%=apstrTemp%></option>
							<%else%>
								<option value="<%=i%>"><%=apstrTemp%></option>
							<%end if
						next%>
						</select><input type="hidden" name="hidSite">
					</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入金日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selNyukinbi" style="WIDTH: 55px">
						<%for i=1 to 27
							if cstr(agstrNyukinbi) = cstr(i) then%>
								<option selected value="<%=i%>"><%=i%></option>
							<%else%>
								<option value="<%=i%>"><%=i%></option>
							<%end if
						next
						if cstr(agstrNyukinbi) = "99" then%>
							<option selected value="99">月末</option>
						<%else%>
							<option value="99">月末</option>
						<%end if%>
						</select><input type="hidden" name="hidNyukinbi">
					</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入金方法</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selNyukinhou" style="WIDTH: 70px">
						<%for i=0 to 4
							select case i
							case 0
								apstrTemp = "振込"
							case 1
								apstrTemp = "現金"
							case 2
								apstrTemp = "小切手"
							case 3
								apstrTemp = "手形"
							case 4
								apstrTemp = "相殺"
							end select
							if cstr(agstrNyukinhou) = cstr(i) then%>
								<option selected value="<%=i%>"><%=apstrTemp%></option>
							<%else%>
								<option value="<%=i%>"><%=apstrTemp%></option>
							<%end if
						next%>
						</select><input type="hidden" name="hidNyukinhou">
					</td></tr>       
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
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetList();frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <% = apstrEnable %>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSetList();frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim apstrTemp

'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidTokuisakiCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="460px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">得意先コード</font></td>
					<td noWrap width="360px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="8" type="text" name="hidTokuisakiCd" style="HEIGHT: 21px; WIDTH: 70px;text-align:right" value="<% = aglngTokuisakiCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">得意先名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTokuisakiNm" value="<% = agstrTokuisakiNm %>" style="HEIGHT: 21px; WIDTH: 260px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部署名</font></td>
					<td noWrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBusyoNm" value="<% = agstrBusyoNm %>" style="HEIGHT: 21px; WIDTH: 260px;" maxlength="30">
						</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">氏名</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidNm" value="<% = agstrNm %>" style="HEIGHT: 21px; WIDTH: 260px;" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">郵便番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidYubin" value="<% = agstrYubin %>" style="HEIGHT: 21px; WIDTH: 70px;" maxlength="8">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						(例) 999-9999</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">住所1</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidAddress1" value="<% = agstrAddress1 %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">住所2</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidAddress2" value="<% = agstrAddress2 %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidTel" value="<% = agstrTel %>" style="HEIGHT: 21px; WIDTH: 105px;" maxlength="13">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						(例) 999-999-9999</td></tr>  
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidFax" value="<% = agstrFax %>" style="HEIGHT: 21px; WIDTH: 105px;" maxlength="13">
						(例) 999-999-9999</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メールアドレス</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMailAdd" value="<% = agstrMailAdd %>" style="HEIGHT: 21px; WIDTH: 300px;" maxlength="50">
						</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">締日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selShimebi" style="WIDTH: 55px">
						<%for i=1 to 27
							if cstr(agstrShimebi) = cstr(i) then%>
								<option selected value="<%=i%>"><%=i%></option>
							<%else%>
								<option value="<%=i%>"><%=i%></option>
							<%end if
						next
						if cstr(agstrShimebi) = "99" then%>
							<option selected value="99">月末</option>
						<%else%>
							<option value="99">月末</option>
						<%end if
						if cstr(agstrShimebi) = "0" then%>
							<option selected value="0">随時</option>
						<%else%>
							<option value="0">随時</option>
						<%end if%>
						</select><input type="hidden" name="hidShimebi">
					</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">サイト</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selSite" style="WIDTH: 70px">
						<%for i=0 to 9
							select case i
							case 0
								apstrTemp = "当月"
							case 1
								apstrTemp = "翌月"
							case 2
								apstrTemp = "翌々月"
							case else
								apstrTemp = i & "ヵ月後"
							end select
							if cstr(agstrSite) = cstr(i) then%>
								<option selected value="<%=i%>"><%=apstrTemp%></option>
							<%else%>
								<option value="<%=i%>"><%=apstrTemp%></option>
							<%end if
						next%>
						</select><input type="hidden" name="hidSite">
					</td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入金日</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selNyukinbi" style="WIDTH: 55px">
						<%for i=1 to 27
							if cstr(agstrNyukinbi) = cstr(i) then%>
								<option selected value="<%=i%>"><%=i%></option>
							<%else%>
								<option value="<%=i%>"><%=i%></option>
							<%end if
						next
						if cstr(agstrNyukinbi) = "99" then%>
							<option selected value="99">月末</option>
						<%else%>
							<option value="99">月末</option>
						<%end if%>
						</select><input type="hidden" name="hidNyukinbi">
					</td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入金方法</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select name="selNyukinhou" style="WIDTH: 70px">
						<%for i=0 to 4
							select case i
							case 0
								apstrTemp = "振込"
							case 1
								apstrTemp = "現金"
							case 2
								apstrTemp = "小切手"
							case 3
								apstrTemp = "手形"
							case 4
								apstrTemp = "相殺"
							end select
							if cstr(agstrNyukinhou) = cstr(i) then%>
								<option selected value="<%=i%>"><%=apstrTemp%></option>
							<%else%>
								<option value="<%=i%>"><%=apstrTemp%></option>
							<%end if
						next%>
						</select><input type="hidden" name="hidNyukinhou">
					</td></tr>       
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	Dim apintRecCont	'更新レコード件数
on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr = "Select 得意先CD,得意先名称,部署名,氏名,郵便番号,住所1,住所2,電話番号,FAX番号,ﾒｰﾙｱﾄﾞﾚｽ,"
	xStr = xStr & "締日,ｻｲﾄ,入金日,入金方法 from M_得意先 where 得意先CD = " & aglngTokuisakiCd 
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
				<center><font color="red" size="4"><strong>得意先コード「<% = aglngTokuisakiCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		xStr = "UPDATE M_得意先 SET "
		xStr = xStr & "得意先名称 = '" & agstrTokuisakiNm & "',"
		xStr = xStr & "部署名 = '" & agstrBusyoNm & "',"
		xStr = xStr & "氏名 = '" & agstrNm & "',"
		xStr = xStr & "郵便番号 = '" & agstrYubin & "',"
		xStr = xStr & "住所1 = '" & agstrAddress1 & "',"
		xStr = xStr & "住所2 = '" & agstrAddress2 & "',"
		xStr = xStr & "電話番号 = '" & agstrTel & "',"
		xStr = xStr & "FAX番号 = '" & agstrFax & "',"
		xStr = xStr & "ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrMailAdd & "',"
		xStr = xStr & "締日 = " & agstrShimebi & ","
		xStr = xStr & "ｻｲﾄ = " & agstrSite & ","
		xStr = xStr & "入金日 = " & agstrNyukinbi & ","
		xStr = xStr & "入金方法 = " & agstrNyukinhou & ","
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 得意先CD = " & aglngTokuisakiCd  & " "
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_得意先 where 得意先CD = " & aglngTokuisakiCd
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apintRecCont	'更新レコード件数
on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 得意先CD from M_得意先 where 得意先CD = " & aglngTokuisakiCd 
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
				<center><font color="red" size="4"><strong>得意先コード「<% = aglngTokuisakiCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidTokuisakiCd" value="<% = aglngTokuisakiCd %>">
				<input type="hidden" name="hidTokuisakiNm" value="<% = agstrTokuisakiNm %>">
				<input type="hidden" name="hidBusyoNm" value="<% = agstrBusyoNm %>">
				<input type="hidden" name="hidNm" value="<% = agstrNm %>">
				<input type="hidden" name="hidYubin" value="<% = agstrYubin %>">
				<input type="hidden" name="hidAddress1" value="<% = agstrAddress1 %>">
				<input type="hidden" name="hidAddress2" value="<% = agstrAddress2 %>">
				<input type="hidden" name="hidTel" value="<% = agstrTel %>">
				<input type="hidden" name="hidFax" value="<% = agstrFax %>">
				<input type="hidden" name="hidMailAdd" value="<% = agstrMailAdd %>">
				<input type="hidden" name="hidShimebi" value="<% = agstrShimebi %>">
				<input type="hidden" name="hidSite" value="<% = agstrSite %>">
				<input type="hidden" name="hidNyukinbi" value="<% = agstrNyukinbi %>">
				<input type="hidden" name="hidNyukinhou" value="<% = agstrNyukinhou %>">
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
	xStr = "INSERT INTO M_得意先 ("
	xStr = xStr & "企業CD,得意先CD,得意先名称,部署名,氏名,郵便番号,住所1,住所2,電話番号,FAX番号,ﾒｰﾙｱﾄﾞﾚｽ,"
	xStr = xStr & "締日,ｻｲﾄ,入金日,入金方法,ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("wk_ComCD") & ","
	xStr = xStr & aglngTokuisakiCd & ","
	xStr = xStr & "'" & agstrTokuisakiNm & "',"
	xStr = xStr & "'" & agstrBusyoNm & "',"
	xStr = xStr & "'" & agstrNm & "',"
	xStr = xStr & "'" & agstrYubin & "',"
	xStr = xStr & "'" & agstrAddress1 & "',"
	xStr = xStr & "'" & agstrAddress2 & "',"
	xStr = xStr & "'" & agstrTel & "',"
	xStr = xStr & "'" & agstrFax & "',"
	xStr = xStr & "'" & agstrMailAdd & "',"
	xStr = xStr & agstrShimebi & ","
	xStr = xStr & agstrSite & ","
	xStr = xStr & agstrNyukinbi & ","
	xStr = xStr & agstrNyukinhou & ","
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
'*  更新履歴　: 2001/09/25 Ver 1.0.0 版数を001とする  by 志藤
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




