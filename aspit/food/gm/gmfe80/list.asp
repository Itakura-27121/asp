<%@ Language=VBScript %>
<% Option Explicit 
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
'*  機能概要　　　: メニュー部門マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴      : 2007/10/01 Ver 7.10.1 新規作成  by Iiduka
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

//検索範囲From＆Toのチェック
function ChkFromTo()
{	
	//全角から半角へ変更(txtMenuFrom)
	<% csToHankaku "document.frmChgPage.txtMenuFrom" %>
	//数値チェック(txtMenuFrom)
	<% csIsNumeric "document.frmChgPage.txtMenuFrom" %>
	//全角から半角へ変更(txtMenuTo)
	<% csToHankaku "document.frmChgPage.txtMenuTo" %>
	//数値チェック(txtMenuTo)
	<% csIsNumeric "document.frmChgPage.txtMenuTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmChgPage.txtMenuFrom","document.frmChgPage.txtMenuTo" %>
	if ((document.frmChgPage.txtYear.value==''&&document.frmChgPage.txtMonth.value==99&&document.frmChgPage.txtDay.value==99)==false){
		//現開始年を全角から半角へ変換
		<% csToHankaku "document.frmChgPage.txtYear" %>
		//現開始年数値チェック
		<% csIsCode "document.frmChgPage.txtYear" %>
		//現開始日チェック
		<%csChkDate "document.frmChgPage.txtYear","document.frmChgPage.txtMonth","document.frmChgPage.txtDay"%>
	}
	
	return true;
}

//メニュー部門データ選択時に業態CDをコマンド画面のフォーム(hidGyotaiCd,hidMenuCd)に送る
function asDataSend(apintGyotaiCd,apintMenuCd)
{
	//明細表示用
	frmMeisai.hidGyotaiCd.value = apintGyotaiCd;
	frmMeisai.hidMenuCd.value = apintMenuCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}


//-->
</script>

<%
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintHyoujiKensu		'表示件数
	Dim agintGyotaiCd			'業態CD
	Dim agintGroupCd            'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	Dim agintBumonCd            'ﾒﾆｭｰ部門CD
	Dim aglngMenuCdFrom         'ﾒﾆｭｰCD_From
	Dim aglngMenuCdTo           'ﾒﾆｭｰCD_To
	Dim agstrMenuNm             'ﾒﾆｭｰ名称
	Dim agstrYear               '年
	Dim agstrMonth              '月
	Dim agstrDay                '日
	Dim agstrDate               '日付
	Dim aglngKigyoCd			'企業CD
	Dim agintIndex

	Dim agstrGyotaiResult
	Dim agstrMenuGroupResult
	Dim agstrMenuBumonResult
	Dim agstrGyotai()		
	Dim agstrMenuGroup()
	Dim agstrMenuBumon()
	Dim agintGyotaiCnt	
	Dim agintMenuGroupCnt
	Dim agintMenuBumonCnt
	
	'メイン
	call asMain
	'DB接続解除
	call cfCloseDatabase

	call csSetCookie
	
Sub asMain()
Dim xSql
Dim xWhere

	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	
	'表示件数
	agintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	
	agintGyotaiCd = Request("selGyotaiList")
	if agintGyotaiCd="" then
		agintGyotaiCd = Request("hidGyotaiCd")
	end if
	agintGroupCd = Request("selGroupList")
	if agintGroupCd="" then
		agintGroupCd = Request("hidGroupCd")
	end if
	agintBumonCd = Request("selBumonList")
	if agintBumonCd="" then
		agintBumonCd = Request("hidBumonCd")
	end if
	aglngMenuCdFrom = Request("txtMenuFrom")
	aglngMenuCdTo = Request("txtMenuTo")
	agstrMenuNm = Request("txtMenuNm")
	agstrYear = Request("txtYear")
	agstrMonth = Request("txtMonth")
	agstrDay = Request("txtDay")
	agstrDate = agstrYear & "/" & agstrMonth & "/" & agstrDay
	if agstrDate = "//" then agstrDate = "9999/99/99"
	if agstrDate = "/99/99"  then agstrDate = "9999/99/99"
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		if Not(afGetMst) then exit sub
		'HTML文作成
		call asEditHTML_Kensaku
		exit sub
	end if
		
	'検索結果表示
	xWhere = ""
	'[業態]
	if agintGyotaiCd<>"NOSELECT" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ詳細.業態CD=" & agintGyotaiCd
	end if
	'[ﾒﾆｭｰｸﾞﾙｰﾌﾟ]
	if agintGroupCd<>"NOSELECT" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=" & agintGroupCd
	end if
	'[ﾒﾆｭｰ部門]
	if agintBumonCd<>"NOSELECT" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD=" & agintBumonCd
	end if
	'[ﾒﾆｭｰCD_From]
	if aglngMenuCdFrom<>"" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD>=" & aglngMenuCdFrom
	end if
	'[ﾒﾆｭｰCD_To]
	if aglngMenuCdTo<>"" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD<=" & aglngMenuCdTo
	end if
	'[ﾒﾆｭｰ名称]
	if agstrMenuNm<>"" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ名称 LIKE '%" & agstrMenuNm & "%'"
	end if
	'[日付]
	if agstrDate<> "9999/99/99" then
		xWhere = xWhere & " AND 終了日 > '" & agstrDate & "' AND 開始日 <= '" & agstrDate & "'"
	end if
	
	xSql = "SELECT M_ﾒﾆｭｰ詳細.業態CD,M_業態.業態名称,M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD,M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ名称"
	xSql = xSql & ",M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " FROM M_ﾒﾆｭｰ詳細 "
	xSql = xSql & " LEFT JOIN M_業態"
	xsql = xSql &   " ON M_ﾒﾆｭｰ詳細.企業CD=M_業態.企業CD"
	xsql = xSql &  " AND M_ﾒﾆｭｰ詳細.業態CD=M_業態.業態CD"
	xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ部門"
	xsql = xSql &   " ON M_ﾒﾆｭｰ詳細.企業CD=M_ﾒﾆｭｰ部門.企業CD"
	xsql = xSql &  " AND M_ﾒﾆｭｰ詳細.業態CD=M_ﾒﾆｭｰ部門.業態CD"
	xsql = xSql &  " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	xSql = xSql & " WHERE M_ﾒﾆｭｰ詳細.企業CD = " & aglngKigyoCd
	xSql = xSql & xWhere
	xSql = xSql & " ORDER BY M_ﾒﾆｭｰ詳細.業態CD,M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD"
		
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,false)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call  asDisplayMsg(10)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call  asDisplayMsg(20)
	case SQL_NG
	'DBエラー時の処理
		call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe80")
		call  asDisplayMsg(99)
	case else
	'HTML文作成
		call asEditHTML
	end select
end sub
%>

<%
function afGetMst()
Dim xSql	'SQL

	afGetMst=false
	
	'【業態マスタ】
	xSql = "SELECT 業態CD,業態名称 FROM M_業態 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD"

	'検索データの取得
	agstrGyotaiResult = cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotai,false)
	select case agstrGyotaiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetMst(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe80")
		call asDisplayMsg(99)
		exit function
	case else
	end select

	'【メニューグループマスタ】
	xSql = " SELECT 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"

	'検索データの取得
	agstrMenuGroupResult = cfMkArraySearchData(xSql,agintMenuGroupCnt,agstrMenuGroup,false)
	select case agstrMenuGroupResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetMst(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe80")
		call asDisplayMsg(99)
		exit Function
	end select
	
	'【メニュー部門マスタ】
	xSql = " SELECT 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 FROM M_ﾒﾆｭｰ部門"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	agstrMenuBumonResult = cfMkArraySearchData(xSql,agintMenuBumonCnt,agstrMenuBumon,false)
	select case agstrMenuBumonResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(3)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetMst(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe80")
		call asDisplayMsg(99)
		exit Function
	end select

	afGetMst=true
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/01 Ver 001 新規作成  by M.Iiduka
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agintResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<INPUT type="hidden" name="hidGyotaiCd" value=<%=agintGyotaiCd%>>
		<INPUT type="hidden" name="hidGroupCd" value=<%=agintGroupCd%>>
		<INPUT type="hidden" name="hidBumonCd" value=<%=agintBumonCd%>>
		<INPUT type="hidden" name="txtMenuFrom" value=<%=aglngMenuCdFrom%>>
		<INPUT type="hidden" name="txtMenuTo" value=<%=aglngMenuCdTo%>>
		<INPUT type="hidden" name="txtMenuNm" value=<%=agstrMenuNm%>>
		<INPUT type="hidden" name="txtYear" value=<%=agstrYear%>>
		<INPUT type="hidden" name="txtMonth" value=<%=agstrMonth%>>
		<INPUT type="hidden" name="txtDay" value=<%=agstrDay%>>
	</FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/01 Ver 001 新規作成  by M.Iiduka
'************************************************************************
Dim apintIndx 
Dim apintGyotaiCd
Dim apintBumonCd
	%>
	<form action="list.asp" method="post" name="frmList">
	<table WIDTH="235px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr><td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">件（</font>
		<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
		<%for apintIndx=1 to (clng(aglngTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
			if apintIndx = clng(aglngRcdNum)/clng(agintHyoujiKensu)+1 then
				%><option value="<%=apintIndx%>" selected><%=apintIndx%></option><%
			else
				%><option value="<%=apintIndx%>"><%=apintIndx%></option><%
			end if
		next%></select>
		<font color="white"> / <% = (clng(aglngTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="235px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰCD</font></td>
		<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td></tr>
	<%
	apintIndx = 0
	apintGyotaiCd=99999
	apintBumonCd=99999
	Do until apintIndx > ubound(agstrTblData,2)
	
		if clng(apintGyotaiCd)<>clng(agstrTblData(0,apintIndx)) or _
			 clng(apintBumonCd)<>clng(agstrTblData(4,apintIndx)) then  %>
			<% if clng(apintGyotaiCd)<>clng(agstrTblData(0,apintIndx)) then
				apintGyotaiCd=clng(agstrTblData(0,apintIndx))
				apintBumonCd=clng(agstrTblData(4,apintIndx)) %>
				<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<td colspan=2><%=agstrTblData(1,apintIndx)%></td>
				</tr>
				<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<td colspan=2><%=agstrTblData(5,apintIndx)%></td>
				</tr>
		    <% else 
				apintBumonCd=clng(agstrTblData(4,apintIndx)) %>
				<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<td colspan=2><%=agstrTblData(5,apintIndx)%></td>
				</tr>
		    <% end if %>
		    
		<% else %>
			<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
				<!--メニューCD-->
				<td align="right">
				<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(2,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
				<!--メニュー名称-->
				<td WRAP>
				<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(2,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(3,apintIndx) %></a></td>
			</tr>
			<%
			 apintIndx = apintIndx + 1
			
		end if
	Loop
	%>
	</table>
	</form>
<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidGyotaiCd"> 
	<input type="hidden" name="hidMenuCd">  
</form>

<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmChgPage.hidKensakuHoukou.value=1;
	frmChgPage.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmChgPage.submit();
}
//-->
</script>
	<%
end sub
%>

<%
Sub asEditHTML_Kensaku()
'************************************************************************
'*  関数名　　: asEditHTML_Kensaku
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ検索HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/01 Ver 001 版数を001とする  by M.Iiduka
'************************************************************************
Dim apintIndx 

	cgstrSecondValueNm	= "valGroup"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtGroup"							    'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGroup"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrGyotai,cgintFirst)					'配列セット(業態)
	call csMoveArray(agstrMenuGroup,cgintSecond)				'配列セット(ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
	call csMakeSecondArray(agstrMenuGroupResult,agintGyotaiCnt,0,0,1,2)	'Java配列セット
	
	cgstrThirdValueNm	= "valBumon"							'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtBumon"							    'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntBumon"							'ﾒﾆｭｰ部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrMenuBumon,cgintThird)				    '配列セット(ﾒﾆｭｰ部門)
	call csMakeThirdArray(agstrMenuBumonResult,agintGyotaiCnt,0,0,1,0,1,2,3)	'Java配列セット
	call csChgSecondListValue
	call csChgThirdListValue 
		
	'検索結果データ表示
	%>
	<CENTER>
	<BODY onload="document.frmChgPage.selHyoujiKensuList.focus();
	csChgSecondListValue(frmChgPage.selGroupList,0,null,true,true,valGroup,txtGroup,cntGroup);
	csChgThirdListValue(frmChgPage.selBumonList,0,0,null,true,true,true,valBumon,txtBumon,cntBumon);">
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
	<INPUT type="hidden" name="hidKensakuHoukou" value="0">
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="245px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td ALIGN="center"><font color="white">メニュー検索</font></td>
	</tr>
	</table>

	<table WIDTH="245px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="75px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
			for apintIndx=5 to 25 step 5
				if apintIndx=cint(agintHyoujiKensu) then
%>
					<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
<%
				else
%>
					<option value="<%=apintIndx%>"><%=apintIndx%></option>
<%
				end if
			next
%>
				</select>
				<font color="black">件</font></td></tr>		
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">業態名称</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="GyotaiList" name="selGyotaiList" style="WIDTH:100%"
				onchange="csChgSecondListValue(frmChgPage.selGroupList,frmChgPage.selGyotaiList.selectedIndex,null,true,true,valGroup,txtGroup,cntGroup);
				          csChgThirdListValue(frmChgPage.selBumonList,frmChgPage.selGyotaiList.selectedIndex,frmChgPage.selGroupList.selectedIndex,null,true,true,true,valBumon,txtBumon,cntBumon);">
<%
		call csMakeList(agstrGyotai,0,1,"NOSELECT",true,agintGyotaiCnt)
%>
				</select>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="GroupList" name="selGroupList" style="WIDTH:100%"
				onchange="csChgThirdListValue(frmChgPage.selBumonList,frmChgPage.selGyotaiList.selectedIndex,frmChgPage.selGroupList.selectedIndex,null,true,true,true,valBumon,txtBumon,cntBumon);">
				</select>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ部門</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="BumonList" name="selBumonList" style="WIDTH:100%">
				</select>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰCD</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtMenuFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right" value=<%=aglngMenuCdTo%>>
			～
			<input type="text" name="txtMenuTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right" value=<%=aglngMenuCdTo%>>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">名称</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtMenuNm" style="HEIGHT: 22px; WIDTH: 120px" value=<%=agstrMenuNm%>>＊
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">日付</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type ="text" name="txtYear" style="WIDTH: 35px" maxlength="4" value=<%=agstrYear%>>年
				<select size="1" name="txtMonth" style="WIDTH: 40px" value=<%=agstrMonth%>>
					<option value="99" >&nbsp;</option>
	               <%for agintIndex = 1 to 12%>
						 <%if cint(agintIndex) = cint(MONTH(NOW)) then%>
						<option value="<%=right("00" & agintIndex,2)%>" ><%=agintIndex %></option>
						<%else%>
						 <option value="<%=right("00" & agintIndex,2)%>"><%=agintIndex %></option>
						<%end if%>
				   <%next %>
	               </select>月
	            <select size ="1" name="txtDay" style="WIDTH: 40px" value=<%=agstrDay%>>
	                 <option value="99">&nbsp;</option>
	               <%for agintIndex = 1 to 31%>
	                 <%if cint(agintIndex) = cint(DAY(NOW)) then%>
						<option value="<%=right("00" & agintIndex,2)%>" ><%=agintIndex %></option>
						<%else%>
						 <option value="<%=right("00" & agintIndex,2)%>"><%=agintIndex %></option>
						<%end if%>
	               <%next %>
	            </select>日
	         </td>
		</tr>
	</table>
	<INPUT type="hidden" name="hidGyotaiCd" value=<%=agintGyotaiCd%>>
	<INPUT type="hidden" name="hidGroupCd" value=<%=agintGroupCd%>>
	<INPUT type="hidden" name="hidBumonCd" value=<%=agintBumonCd%>>
	<p>
	<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
	 onclick=" if (ChkFromTo()){asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}" id="button1" name="btnSerch">
	<INPUT type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
	</FORM>
	</CENTER>		
	</BODY>
</HTML>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/01 Ver 7.10.01 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg
	select case apintMsgCd
	case 1
		apstrMsg = "業態マスタに該当データがありません"
	case 2
		apstrMsg = "メニューグループマスタに該当データがありません"
	case 2
		apstrMsg = "メニュー部門マスタに該当データがありません"
	case 10
		apstrMsg = "検索データはありませんでした"
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
	if apintMsgCd < 10 then
%>
		<script language="JavaScript">
		<!--
		function Display_HTML()
		{
			parent.location.href="data_none.asp?xMsg=<%=apstrMsg%>";
		}
		-->
		</script>
		<body onload="Display_HTML();">
		</body>
		</html>
<%	
	else
%>
		<body>
			<center>
			<strong><font color="red"><%=apstrMsg%></font></strong>
			<p>
			<form action="list.asp" method="post" name="frmChgPage" target="fraList">
				<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
				<input type="hidden" name="hidKensakuHoukou" value="">
				<INPUT type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
			</form>
			</center>
		</body>
		</html>
<%
	end if
	
end sub
%>

