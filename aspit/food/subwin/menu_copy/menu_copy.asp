<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<script Language="JavaScript">
<!--
function ajSubmit()
{
	var jMsg;
	jMsg = "店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ，店舗ﾒﾆｭｰ部門，店舗ﾒﾆｭｰ，POSﾒﾆｭｰﾘﾝｸ全て複写されます。よろしいですか？"
	if (confirm(jMsg)){frmCopy.submit();}
}
//-->
</script>

<%
Dim aplngKigyoCd		'企業CD
Dim apSelTenpoCd		'選択店舗CD
Dim apintKbn			'ﾒﾆｭｰ区分 (0:現ﾒﾆｭｰ,1:新ﾒﾆｭｰ)
Dim apLogon

Dim apstrTenpo()		'M_店舗データ
Dim apTenpoCnt

	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	if Request("selTenpoMoto")="" then
		call asErrorHTML(0)
		exit sub
	end if

	aplngKigyoCd = Session("Wk_ComCd")
	apLogon = Session("LogonID")
	apSelTenpoCd = Request("selTenpoMoto")
	apintKbn = Request("rdoMenu")
		
	'HTML文作成
	Select case Request("hidUpFlg")
	case "1"	'複写ﾎﾞﾀﾝ押下時
		if afUpdate = false then exit sub
		call asErrorHTML(3)
	case else	'初期表示
		'ﾘｽﾄﾎﾞｯｸｽ表示ﾃﾞｰﾀ取得
		if afGetData = false then exit sub
		call asEditHTML()
	end Select
			
End Sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 001
'*  機能概要　: ﾘｽﾄﾎﾞｯｸｽ表示ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt

	afGetData = false

	xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_店舗.業態CD"
	xSql = xSql & ",IsNull(CNT_GRP,0),IsNull(CNT_BMN,0),IsNull(CNT_MEN,0),IsNull(CNT_LNK,0)" 
	xSql = xSql & ",IsNull(CNT_NEWGRP,0),IsNull(CNT_NEWBMN,0),IsNull(CNT_NEWMEN,0),IsNull(CNT_NEWLNK,0)" 
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) CNT_GRP FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ GROUP BY 企業CD,店舗CD) TBL_GRP"
	xSql = xSql & " ON M_店舗.企業CD=TBL_GRP.企業CD AND M_店舗.店舗CD=TBL_GRP.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰ部門CD) CNT_BMN FROM M_ｻﾝ店舗ﾒﾆｭｰ部門 GROUP BY 企業CD,店舗CD) TBL_BMN"
	xSql = xSql & " ON M_店舗.企業CD=TBL_BMN.企業CD AND M_店舗.店舗CD=TBL_BMN.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰCD) CNT_MEN FROM M_ｻﾝ店舗ﾒﾆｭｰ GROUP BY 企業CD,店舗CD) TBL_MEN"
	xSql = xSql & " ON M_店舗.企業CD=TBL_MEN.企業CD AND M_店舗.店舗CD=TBL_MEN.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰCD) CNT_LNK FROM M_POSﾒﾆｭｰﾘﾝｸ GROUP BY 企業CD,店舗CD) TBL_LNK"
	xSql = xSql & " ON M_店舗.企業CD=TBL_LNK.企業CD AND M_店舗.店舗CD=TBL_LNK.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) CNT_NEWGRP FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約 GROUP BY 企業CD,店舗CD) TBL_NEWGRP"
	xSql = xSql & " ON M_店舗.企業CD=TBL_NEWGRP.企業CD AND M_店舗.店舗CD=TBL_NEWGRP.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰ部門CD) CNT_NEWBMN FROM M_ｻﾝ店舗ﾒﾆｭｰ部門予約 GROUP BY 企業CD,店舗CD) TBL_NEWBMN"
	xSql = xSql & " ON M_店舗.企業CD=TBL_NEWBMN.企業CD AND M_店舗.店舗CD=TBL_NEWBMN.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰCD) CNT_NEWMEN FROM M_ｻﾝ店舗ﾒﾆｭｰ予約 GROUP BY 企業CD,店舗CD) TBL_NEWMEN"
	xSql = xSql & " ON M_店舗.企業CD=TBL_NEWMEN.企業CD AND M_店舗.店舗CD=TBL_NEWMEN.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰCD) CNT_NEWLNK FROM M_POSﾒﾆｭｰﾘﾝｸ予約 GROUP BY 企業CD,店舗CD) TBL_NEWLNK"
	xSql = xSql & " ON M_店舗.企業CD=TBL_NEWLNK.企業CD AND M_店舗.店舗CD=TBL_NEWLNK.店舗CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd 
	xSql = xSql & " AND M_店舗.店舗区分=0"
	xSql = xSql & " ORDER BY M_店舗.店舗CD" 

	'検索データの取得
	xResult = cfMkArraySearchData(xSql,apTenpoCnt,apstrTenpo,True)
		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function 
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function 
	end select
		
	afGetData = true

end function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 001
'*  機能概要　: ﾘｽﾄﾎﾞｯｸｽ表示ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xTaisyo		'複写先対象
Dim xTenpo
Dim xGyotai
Dim xTbl
Dim xMotoTbl
Dim xCnt
Dim xIdx
Dim xUpdDate

	afUpdate=false
	
	On error Resume Next

	if Request("chkMenu")="" then
		call asErrorHTML(4)
	end if
			
	'データベース接続
	if cfConnectDatabase=false then
		call asErrorHTML(99)
		exit function
	end if
	
	xTaisyo = Split(Request("chkMenu"),",")
	
	xUpdDate = Format(Now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	if cint(apintKbn)=1 then
		xMotoTbl="予約"
	else
		xMotoTbl=""
	end if
	
	objConn.BeginTrans
	
	for xIdx=0 to ubound(xTaisyo)
		xTenpo=right(Trim(xTaisyo(xIdx)),4)
		xGyotai=mid(Trim(xTaisyo(xIdx)),2,4)
		if left(Trim(xTaisyo(xIdx)),1)="1" then
			xTbl="予約"
		else
			xTbl=""
		end if
		
		'店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟの更新
		xSql = "DELETE FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ" & xTbl & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & xTenpo
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
		end if
		xSql = "INSERT INTO M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ" & xTbl 
		xSql = xSql & " (企業CD,業態CD,店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,売上形態,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " SELECT 企業CD," & xGyotai & "," & xTenpo & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,売上形態"
		xSql = xSql & ",'" & apLogon & "','" & xUpdDate & "' FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ" & xMotoTbl
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & apSelTenpoCd
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
		end if

		'店舗ﾒﾆｭｰ部門の更新
		xSql = "DELETE FROM M_ｻﾝ店舗ﾒﾆｭｰ部門" & xTbl & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & xTenpo
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(1)
		end if
		xSql = "INSERT INTO M_ｻﾝ店舗ﾒﾆｭｰ部門" & xTbl 
		xSql = xSql & " (企業CD,業態CD,店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,DM売上対象区分,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " SELECT 企業CD," & xGyotai & "," & xTenpo & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,DM売上対象区分"
		xSql = xSql & ",'" & apLogon & "','" & xUpdDate & "' FROM M_ｻﾝ店舗ﾒﾆｭｰ部門" & xMotoTbl
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & apSelTenpoCd
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(1)
		end if

		'店舗ﾒﾆｭｰの更新
		xSql = "DELETE FROM M_ｻﾝ店舗ﾒﾆｭｰ" & xTbl & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & xTenpo
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
		end if
		xSql = "INSERT INTO M_ｻﾝ店舗ﾒﾆｭｰ" & xTbl 
		xSql = xSql & " (企業CD,業態CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰCDX,ﾒﾆｭｰ名称,売価,原価,原価率,内容量,ﾁｹｯﾄ区分,ﾁｹｯﾄﾒﾆｭｰCD,ｶｳﾝﾀ,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " SELECT 企業CD," & xGyotai & "," & xTenpo & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰCDX,ﾒﾆｭｰ名称,売価,原価,原価率,内容量,ﾁｹｯﾄ区分,ﾁｹｯﾄﾒﾆｭｰCD,ｶｳﾝﾀ"
		xSql = xSql & ",'" & apLogon & "','" & xUpdDate & "' FROM M_ｻﾝ店舗ﾒﾆｭｰ" & xMotoTbl
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & apSelTenpoCd
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
		end if

		'POSﾒﾆｭｰﾘﾝｸの更新
		xSql = "DELETE FROM M_POSﾒﾆｭｰﾘﾝｸ" & xTbl & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & xTenpo
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
		end if
		xSql = "INSERT INTO M_POSﾒﾆｭｰﾘﾝｸ" & xTbl 
		xSql = xSql & " (企業CD,店舗CD,POSﾒﾆｭｰCD,ﾒﾆｭｰCD,内容量,増量,DM区分,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " SELECT 企業CD," & xTenpo & ",POSﾒﾆｭｰCD,ﾒﾆｭｰCD,内容量,増量,DM区分"
		xSql = xSql & ",'" & apLogon & "','" & xUpdDate & "' FROM M_POSﾒﾆｭｰﾘﾝｸ" & xMotoTbl
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & apSelTenpoCd
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
		end if

		'履歴の更新
		xSql = "INSERT INTO M_ｻﾝ複写履歴 (企業CD,複写元店舗CD,複写先店舗CD,複写元ﾒﾆｭｰ,複写先ﾒﾆｭｰ,ﾕｰｻﾞID,複写日時)"
		xSql = xSql & " VALUES (" & aplngKigyoCd & "," & apSelTenpoCd & "," & xTenpo & "," & apintKbn & "," & left(Trim(xTaisyo(xIdx)),1)
		xSql = xSql & ",'" & apLogon & "','" & xUpdDate & "')"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call asErrorHTML(99)
		end if
		
	next

	objConn.CommitTrans
	
	call cfCloseDatabase()
	
	afUpdate=true

end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xRowSpan
Dim xMenu

	if cint(apintKbn)=1 then
		xMenu="(予約ﾒﾆｭｰ)"
	else
		xMenu="(現行ﾒﾆｭｰ)"
	end if
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<script language="JavaScript">
<!--
//-->
</script>
</head>

<BODY>

	<div id="Layer_Top" style="position:absolute; width:100%; height:50px; overflow: auto;z-index:1; top: 0px; left:15px;">
	<table width="650px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<TD ALIGN="center" width="10%"><FONT color=white>複写元</font></TD>
		<TD ALIGN="left" width="30%" bgcolor=<% = SUBWIN_TABLE_FIELD %>><%=Request("hidTenpoNm") & xMenu%></TD>
		<TD ALIGN="center" colspan="4"><FONT color=white>複写先登録ﾒﾆｭｰ件数</FONT></TD>
		<TD ALIGN="center" bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<input type="button" value="複写" style="HEIGHT:50%; WIDTH:100%" onclick="ajSubmit();" name="btnCopy"></TD></tr>
	<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<TD ALIGN="center" width="40%" colspan="2"><FONT color=white>複写先店舗名称</FONT></TD>
		<TD ALIGN="center" width="20%"><FONT color=white>複写先選択</FONT></TD>
		<TD ALIGN="center" width="10%"><FONT color=white>ｸﾞﾙｰﾌﾟ</FONT></TD>
		<TD ALIGN="center" width="10%"><FONT color=white>部門</FONT></TD>
		<TD ALIGN="center" width="10%"><FONT color=white>ﾒﾆｭｰ</FONT></TD>
		<TD ALIGN="center" width="10%"><FONT color=white>ﾘﾝｸ設定</FONT></TD></TR></table></div>
	<div id="Layer_Bottom" style="position:absolute; WIDTH:100%; height:100%; overflow: auto;z-index:0; top: 0px; left:15px;">
	<FORM action="menu_copy.asp" method="post" name="frmCopy" target="fraCopy">
	<table width="650px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>><td colspan="6" height="46px">
		<INPUT type="hidden" name="selTenpoMoto" value="<%=apSelTenpoCd%>">
		<INPUT type="hidden" name="rdoMenu" value="<%=apintKbn%>">
		<INPUT type="hidden" name="hidUpFlg" value="1">
	</td></tr>
<%
	for xIdx=0 to apTenpoCnt-1
		if ccur(apSelTenpoCd)=ccur(apstrTenpo(0,xIdx)) then
			xRowSpan="1"
		else
			xRowSpan="2"
		end if
%>
	<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
		<td NOWRAP align="left" rowspan="<%=xRowSpan%>" width="40%"><%=apstrTenpo(1,xIdx)%></td>
<%
		if ccur(apSelTenpoCd)<>ccur(apstrTenpo(0,xIdx)) or cint(apintKbn)=1 then
%>
		<td NOWRAP align="left" width="20%" bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<INPUT type="checkbox" name="chkMenu" value="<%="0" & cfZerofmt(clng(apstrTenpo(2,xIdx)),4) & cfZerofmt(clng(apstrTenpo(0,xIdx)),4) %>">現行ﾒﾆｭｰ</td>
		<td NOWRAP align="right" width="10%" bgcolor=<% = SUBWIN_TABLE_FIELD %>><%=apstrTenpo(3,xIdx)%></td>
		<td NOWRAP align="right" width="10%" bgcolor=<% = SUBWIN_TABLE_FIELD %>><%=apstrTenpo(4,xIdx)%></td>
		<td NOWRAP align="right" width="10%" bgcolor=<% = SUBWIN_TABLE_FIELD %>><%=apstrTenpo(5,xIdx)%></td>
		<td NOWRAP align="right" width="10%" bgcolor=<% = SUBWIN_TABLE_FIELD %>><%=apstrTenpo(6,xIdx)%></td></tr>
<%		end if
		if ccur(apSelTenpoCd)<>ccur(apstrTenpo(0,xIdx)) or cint(apintKbn)=0 then
			if ccur(apSelTenpoCd)<>ccur(apstrTenpo(0,xIdx)) then
%>
	<TR bgcolor="white">
<%
			end if
%>
		<td NOWRAP align="left" width="20%" bgcolor="white">
			<INPUT type="checkbox" name="chkMenu" value="<%="1" & cfZerofmt(clng(apstrTenpo(2,xIdx)),4) & cfZerofmt(clng(apstrTenpo(0,xIdx)),4)%>">予約ﾒﾆｭｰ</td>
		<td NOWRAP align="right" width="9%" bgcolor="white"><%=apstrTenpo(7,xIdx)%></td>
		<td NOWRAP align="right" width="9%" bgcolor="white"><%=apstrTenpo(8,xIdx)%></td>
		<td NOWRAP align="right" width="9%" bgcolor="white"><%=apstrTenpo(9,xIdx)%></td>
		<td NOWRAP align="right" width="9%" bgcolor="white"><%=apstrTenpo(10,xIdx)%></td></tr>
<%
		end if
	next
%>
	</div></TABLE>
	</FORM>

</BODY>
</html>

<%
end Sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg
Dim xButton

	select case pErr
	case "0"
		xMsg=""
	case "1"
		xMsg="マスタに必要なデータが存在しませんでした"
	case "3"
		xMsg="複写登録が正常に終了しました"
	case "4"
		xMsg="複写対象が選択されていません"
	case else
		xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
'HTML作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</head>

<body>

	<FORM action="menu_copy.asp" method="post" name="frmCopy" target="fraCopy">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red"><strong><%=xMsg%><br></strong></font></TD></TR>				
	</TABLE>

	</FORM>

</body>
</HTML>
<%
end sub
%>
