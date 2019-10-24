<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: テーブルマスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************
Const NAME_MAXLENGTH = "30"		

	Dim agstrComboFlg
	Dim agstrComboCnt
	Dim agstrTenpoTbl()		'店舗配列
	Dim agstrHeyaTbl()		'部屋配列
	Dim aglngKigyoCd		'企業コード
	Dim aglngTenpoCd		'店舗CD
	Dim agintHeyaCd			'部屋CD
	Dim agstrTenpoNm		'店舗名称
	Dim agstrHeyaNm			'部屋名称
	Dim agintTableNum		'テーブル№
	Dim agintTeiin			'定員
	

	Dim apintRecCont
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	aglngTenpoCd = Request("selTenpoCd")	'店舗CD
	agintHeyaCd = Request("txtHeyaCd")		'部屋CD
	agstrTenpoNm = Request("hidTenpoNm")	'店舗名称
	agstrHeyaNm = Request("hidHeyaNm")		'部屋名称
	agintTableNum = Request("txtTableNum")	'テーブル№
	agintTeiin = Request("txtTeiin")		'定員

	'フェイズ設定
	apintPhase = Request("hidPhase")

	select Case apintPhase
	Case 0
	'明細表示
		call asMeisaiHTML
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		if afGetMeisai = false then exit sub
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
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************

%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	//更新データチェック
	function ChkKakunin()
	{
		//定員ブランクチェック
		<% csIsBlank "document.frmKakunin.txtTeiin","定員" %>
		//定員を全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtTeiin" %>
		//定員数値チェック
		<% csIsCode "document.frmKakunin.txtTeiin" %>
		return true;
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//部屋CDブランクチェック
		<% csIsBlank "document.frmKakunin.txtTableNum","部屋コード" %>
		<% csToHankaku "document.frmKakunin.txtTableNum" %>
		<% csIsCode "document.frmKakunin.txtTableNum" %>
		if (ChkKakunin()==false){return false}
	<%'4=店舗,3=本部
	if cint(Session("WK_ComType"))=3 then%>
		if (frmKakunin.txtHeyaCd.value == "NOSELECT"){
			alert("部屋を選択してください");return false;}
		frmKakunin.hidTenpoNm.value=frmKakunin.selTenpoCd.options[frmKakunin.selTenpoCd.selectedIndex].text;
		frmKakunin.hidHeyaNm.value=frmKakunin.txtHeyaCd.options[frmKakunin.txtHeyaCd.selectedIndex].text;
	<%else%>
		frmKakunin.hidHeyaNm.value=frmKakunin.txtHeyaCd.options[frmKakunin.txtHeyaCd.selectedIndex].text;
	<%end if%>
		return true;
	}
	//-->
	</script>
<%
end Sub
%>

<%
function afGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xTemp

	afGetMeisai = false
	
	'4=店舗,3=本部
	if cint(Session("WK_ComType"))=3 then
		xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "AND 店舗区分 = 0 "
		xStr = xStr & "ORDER BY 店舗CD"
		agstrComboFlg = cfMkArraySearchData(xStr,agstrComboCnt,agstrTenpoTbl,true)
		select case agstrComboFlg
		case SQL_SUCCESS

		case SQL_DATA_NONE
			call asDisplayMsg(1)
			exit function
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			exit function
		end select
	
		xStr = "SELECT 店舗CD,部屋CD,部屋名称 FROM M_部屋 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "ORDER BY 店舗CD,部屋CD"
		select case cfMkArraySearchData(xStr,xTemp,agstrHeyaTbl,true)
		case SQL_SUCCESS

		case SQL_DATA_NONE
			call asDisplayMsg(9)
			exit function
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			exit function
		end select
	else
	'4=店舗
		xStr = "SELECT 店舗CD,部屋CD,部屋名称 FROM M_部屋 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & "AND 店舗CD = " & Session("wk_BrcCd") & " "
		xStr = xStr & "ORDER BY 部屋CD"
		select case cfMkArraySearchData(xStr,xTemp,agstrHeyaTbl,true)
		case SQL_SUCCESS

		case SQL_DATA_NONE
			call asDisplayMsg(9)
			exit function
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			exit function
		end select
	end if
	afGetMeisai = true
end function
%>
	
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************
	'HTML作成
	call asHTML_HEADDER
%>
<body onLoad="frmKakunin.txtTeiin.focus();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="380px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗</font></td>
				<td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><font color="black"><% = agstrTenpoNm %></font></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrHeyaNm %></label>
					<input type="hidden" name="txtHeyaCd" value="<% = agintHeyaCd %>"></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">テーブル№</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintTableNum %></label>
					<input type="hidden" name="txtTableNum" value="<% = agintTableNum %>"></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">定員</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="txtTeiin" value="<% = agintTeiin %>" style="HEIGHT: 22px; WIDTH:50px; text-align:right" maxlength="4">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
			
			</table>		
		<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
			<tr>
				<td align="center">
					<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
				<td align="center">
					<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" name="resReset"></td>
				<td align="center">
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="btnDelete"></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
			</table>
		<input type="hidden" name="hidHeyaNm" value="<% = agstrHeyaNm %>">
		<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>">
		</form>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="selHyoujiKensuList"></form></td></tr>
	</table>
</body>
</html>
<%
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 新規登録/複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************
'HTML作成
dim i

	call asHTML_HEADDER
	
'4=店舗,3=本部
if cint(Session("WK_ComType"))=3 then
	cgstrSecondValueNm	= "valHeya"								'部屋リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHeya"								'部屋リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHeya"								'部屋リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoTbl,cgintFirst)					'配列セット(店舗)
	call csMoveArray(agstrHeyaTbl,cgintSecond)					'配列セット(部屋)
	call csMakeSecondArray(agstrComboFlg,agstrComboCnt,0,0,1,2)	'Java配列セット
	call csChgSecondListValue%>
	<body OnLoad="frmKakunin.txtTableNum.focus();
	csChgSecondListValue(frmKakunin.txtHeyaCd,frmKakunin.selTenpoCd.selectedIndex,'<%=agintHeyaCd%>',false,false,valHeya,txtHeya,cntHeya);">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
			<table WIDTH="380px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selTenpoCd" style="WIDTH: 240px" 
				onchange="csChgSecondListValue(frmKakunin.txtHeyaCd,this.selectedIndex,null,false,false,valHeya,txtHeya,cntHeya);">
				<%for i=0 to ubound(agstrTenpoTbl,2)
					if i=0 and cstr(aglngTenpoCd) = "" then%>
						<option selected value="<% = agstrTenpoTbl(0,i) %>"><% = agstrTenpoTbl(1,i) %></option>
					<%else
						if cstr(aglngTenpoCd) = cstr(agstrTenpoTbl(0,i)) then%>
							<option selected value="<% = agstrTenpoTbl(0,i) %>"><% = agstrTenpoTbl(1,i) %></option>
						<%else%>
							<option value="<% = agstrTenpoTbl(0,i) %>"><% = agstrTenpoTbl(1,i) %></option>
						<%end if
					end if
				next%>
				</select></td>
				</tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=txtHeyaCd style="WIDTH: 240px">
				</SELECT></td></tr>
			<tr>
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">テーブル№</font></td>	
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtTableNum" value="<% = agintTableNum %>" style="HEIGHT: 22px; WIDTH:50px; text-align:right" maxlength="4">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">定員</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="txtTeiin" value="<% = agintTeiin %>" style="HEIGHT: 22px; WIDTH:50px; text-align:right" maxlength="4">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
			</table>		
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
			<tr>
				<td NOWRAP align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;if (ChkShinki()){frmKakunin.submit();}" name="btnTouroku"></td>
				<td NOWRAP align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();csChgSecondListValue(frmKakunin.txtHeyaCd,frmKakunin.selTenpoCd.selectedIndex,'<%=agintHeyaCd%>',false,false,valHeya,txtHeya,cntHeya);"></td></tr>
			</table>
			<input type="hidden" name="hidTenpoNm">
			<input type="hidden" name="hidHeyaNm">
			</form>
			<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase">
				<input type="hidden" name="selHyoujiKensuList"></form></td></tr>
		</table>
	</body>
	</html>
<%else
'4=店舗%>
	<body OnLoad="frmKakunin.txtTableNum.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
			<table WIDTH="380px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% = Session("wk_BrcName") %></td>
				</tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name=txtHeyaCd style="WIDTH: 240px">
				<%if cstr(agintHeyaCd)="" or cstr(agintHeyaCd)="0" then%>
					<option value="<%=agstrHeyaTbl(1,0)%>" selected><%=agstrHeyaTbl(2,0)%></option>
					<%for i=1 to ubound(agstrHeyaTbl,2)%>
						<option value="<%=agstrHeyaTbl(1,i)%>"><%=agstrHeyaTbl(2,i)%></option>
					<%next
				else
					for i=0 to ubound(agstrHeyaTbl,2)
						if cstr(agintHeyaCd)=cstr(agstrHeyaTbl(1,i)) then%>
							<option value="<%=agstrHeyaTbl(1,i)%>" selected><%=agstrHeyaTbl(2,i)%></option>
						<%else%>
							<option value="<%=agstrHeyaTbl(1,i)%>"><%=agstrHeyaTbl(2,i)%></option>
						<%end if
					next
				end if%>
				</SELECT></td></tr>
			<tr>
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">テーブル№</font></td>	
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input name="txtTableNum" value="<% = agintTableNum %>" style="HEIGHT: 22px; WIDTH:50px; text-align:right" maxlength="4">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">定員</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="txtTeiin" value="<% = agintTeiin %>" style="HEIGHT: 22px; WIDTH:50px; text-align:right" maxlength="4">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
			
			</table>		
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
			<tr>
				<td NOWRAP align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;if (ChkShinki()){frmKakunin.submit();}" name="btnTouroku"></td>
				<td NOWRAP align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" onclick="reset();"></td></tr>
			</table>
			<input type="hidden" name="selTenpoCd" value="<% = Session("wk_BrcCd") %>">
			<input type="hidden" name="hidTenpoNm" value="<% = Session("wk_BrcName") %>">
			<input type="hidden" name="hidHeyaNm">
			</form>
			<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase">
				<input type="hidden" name="selHyoujiKensuList"></form></td></tr>
		</table>
	</body>
	</html><%
end if
End sub
%>

<%
function afChkMaster()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xTempArray()
Dim xTemp
Dim xblnResult

	afChkMaster = false
	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,True)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(8)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = "  & aglngTenpoCd
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,True)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select

	'M_部屋存在チェック
	xStr ="SELECT 部屋CD FROM M_部屋 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = "  & aglngTenpoCd & " "
	xStr = xStr & "AND 部屋CD = " & agintHeyaCd
	xblnResult = cfMkArraySearchData(xStr,xTemp,xTempArray,True)
	select case xblnResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(9)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select

	afChkMaster = true

end function
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
	dim xTemp

on error resume next

	
	if not(afChkMaster) then exit sub
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT 部屋CD FROM M_ﾃｰﾌﾞﾙ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND 部屋CD = " & agintHeyaCd & " AND [ﾃｰﾌﾞﾙ№] = " & agintTableNum
	
	objRS.Open xStr,objConn,3,3

	if err<>0 then
		call asDisplayMsg(99)
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
			xStr = " UPDATE M_ﾃｰﾌﾞﾙ SET" & _
				   " 定員 = " & agintTeiin & _
				   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				   ",更新日付 = '" & cfSetDatetime() & "'" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 店舗CD = " & aglngTenpoCd & _
				   " AND 部屋CD = " & agintHeyaCd & _
				   " AND [ﾃｰﾌﾞﾙ№] = " & agintTableNum	
			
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
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
	dim xTemp

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="DELETE FROM M_ﾃｰﾌﾞﾙ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND 部屋CD = " & agintHeyaCd & " AND [ﾃｰﾌﾞﾙ№] = " & agintTableNum	

	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		call asDisplayMsg(99)
	else	
		call asDisplayMsg(5)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
	dim xTemp

on error resume next

	if not(afChkMaster) then exit sub

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'データ重複チェック
	xStr ="SELECT 部屋CD FROM M_ﾃｰﾌﾞﾙ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xStr = xStr & " AND 部屋CD = " & agintHeyaCd & " AND [ﾃｰﾌﾞﾙ№] = " & agintTableNum	

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(3)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	objRS.Close
	
	xStr=" INSERT INTO M_ﾃｰﾌﾞﾙ (企業CD,店舗CD,部屋CD,[ﾃｰﾌﾞﾙ№],定員," & _
		 " ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & "," & aglngTenpoCd & _
		 "," & agintHeyaCd & "," & agintTableNum & "," & agintTeiin & _
		 ",'" & Session("LogonID") & "'" & _
		 ",'" & cfSetDatetime() & "'" & ")"
	'SQL実行
	objConn.EXECUTE xStr,apintRecCont
		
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
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg
Dim apstrFlg

	apstrFlg = ""
	select case apintMsgCd
	case 1
		apstrMsg = "店舗コード「" & aglngTenpoCd & "」は、他のユーザによりデータが削除されています"
	case 2
		apstrMsg = "テーブル№「" & agintTableNum & "」は、他のユーザによりデータが削除されています"
	case 3
		apstrMsg = "テーブル№「" & agintTableNum & "」は登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
		apstrFlg = "1"
	case 5
		apstrMsg = "削除が終了しました"
		apstrFlg = "1"
	case 6
		apstrMsg = "更新が終了しました"
		apstrFlg = "1"
	case 7
		apstrMsg = "部屋マスタが登録されていません"
	case 8
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザによりデータが削除されています"
	case 9
		apstrMsg = "部屋データが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	function StartUp(){
		parent.fraTitle.asSetKensu();
	}
	history.forward();
	//-->
	</script>
	</head>
	<%if apstrFlg = "1" then%>
	<body onload="StartUp();">
	<%else%>
	<body>
	<%end if%>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
<%
	if apintMsgCd=3 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtHeyaCd" value="<% = agintHeyaCd %>">
					<input type="hidden" name="selTenpoCd" value="<% = aglngTenpoCd %>">
					<input type="hidden" name="hidMenuNm" value="<% = agstrHeyaNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

