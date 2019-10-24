<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<title>ﾒﾆｭｰ情報複写処理</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>

<%
Dim aplngKigyoCd		'企業CD

Dim apstrTenpo()		'M_店舗データ
Dim apTenpoCnt

	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	aplngKigyoCd = Session("Wk_ComCd")

	if afGetData = false then exit sub
	call asEditHTML
			
End Sub
 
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

	xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称"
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
	
	call asMK_Array
	
	afGetData = true

end function
%>

<%
Sub asMK_Array()
'************************************************************************
'*  関数名　　: Sub asMK_Arrow() 
'*  版数　　　: 001
'*  機能概要　: Java用の配列に店舗マスタ情報、業態マスタ情報を格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/06 Ver 001 版数を001とする  by 中本 
'************************************************************************
Dim xIdx
%>
<SCRIPT LANGUAGE="JavaScript">
<!--

	var jIdx;
	var	jArray = new Array;
	//店舗情報
	for (jIdx=0;jIdx < <%=ubound(apstrTenpo,2) + 1%>;jIdx++) {
		jArray[jIdx] = new Array;
	}
<%	for xIdx =0 to ubound(apstrTenpo,2)%>		
		jArray[<%=xIdx%>][0] = "<%= apstrTenpo(2,xIdx) %>";
		jArray[<%=xIdx%>][1] = "<%= apstrTenpo(6,xIdx) %>";
		jArray[<%=xIdx%>][2] = "<%= apstrTenpo(3,xIdx) %>";
		jArray[<%=xIdx%>][3] = "<%= apstrTenpo(7,xIdx) %>";
		jArray[<%=xIdx%>][4] = "<%= apstrTenpo(4,xIdx) %>";
		jArray[<%=xIdx%>][5] = "<%= apstrTenpo(8,xIdx) %>";
		jArray[<%=xIdx%>][6] = "<%= apstrTenpo(5,xIdx) %>";
		jArray[<%=xIdx%>][7] = "<%= apstrTenpo(9,xIdx) %>";
<%	next%>

function ajSetCnt()
{
	var jIdx=0;
	frmCopy.hidTenpoNm.value=frmCopy.selTenpoMoto[frmCopy.selTenpoMoto.selectedIndex].text;
	if (frmCopy.rdoMenu[1].checked==true){jIdx=1;}
	idGrp.innerText=jArray[frmCopy.selTenpoMoto.selectedIndex][0+jIdx];
	idBmn.innerText=jArray[frmCopy.selTenpoMoto.selectedIndex][2+jIdx];
	idMen.innerText=jArray[frmCopy.selTenpoMoto.selectedIndex][4+jIdx];
	idLnk.innerText=jArray[frmCopy.selTenpoMoto.selectedIndex][6+jIdx];
}
//-->
</script>

<%
end sub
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
'*  更新履歴　: 2004/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************

%>
<body>

	<FORM action="menu_copy.asp" method="post" name="frmCopy" target="fraCopy">
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
	<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<TD ALIGN="center" width="190px"><FONT color=white>複写元</FONT></TD>
		<TD ALIGN="center" colspan="5"><FONT color=white>複写元登録ﾒﾆｭｰ件数</FONT></TD>
		<TD ALIGN="center" rowspan="2" width="60px" bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<input type="button" value="閉じる" style="HEIGHT:50%; WIDTH:100%" onclick="top.window.close();" name="btnClose"></TD></tr>
	<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<TD ALIGN="center" width="190px"><FONT color=white>店舗名称</FONT></TD>
		<TD ALIGN="center" width="160px"><FONT color=white>現行/予約ﾒﾆｭｰ</FONT></TD>
		<TD ALIGN="center" width="55px"><FONT color=white>ｸﾞﾙｰﾌﾟ</FONT></TD>
		<TD ALIGN="center" width="55px"><FONT color=white>部門</FONT></TD>
		<TD ALIGN="center" width="55px"><FONT color=white>ﾒﾆｭｰ</FONT></TD>
		<TD ALIGN="center" width="55px"><FONT color=white>ﾘﾝｸ設定</FONT></TD></TR>
	<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
		<td NOWRAP align="left">
			<select name="selTenpoMoto" size="1" style="width:100%" onchange="ajSetCnt();">
<%
			call csMakeList(apstrTenpo,0,1,null,false,apTenpoCnt)
%>	
			</select>
			<INPUT type="hidden" name="hidTenpoNm" value="<%=apstrTenpo(1,0)%>">	
			</td>
		<td NOWRAP align="left">
			<INPUT type="radio" name="rdoMenu" value="0" checked onclick="ajSetCnt();">現行ﾒﾆｭｰ
			<INPUT type="radio" name="rdoMenu" value="1" onclick="ajSetCnt();">予約ﾒﾆｭｰ
		<td NOWRAP align="right" id="idGrp"><%=apstrTenpo(2,0)%></td>
		<td NOWRAP align="right" id="idBmn"><%=apstrTenpo(3,0)%></td>
		<td NOWRAP align="right" id="idMen"><%=apstrTenpo(4,0)%></td>
		<td NOWRAP align="right" id="idLnk"><%=apstrTenpo(5,0)%></td>
		<td NOWRAP align="right">
			<input type="button" value="検索" style="HEIGHT:100%;WIDTH: 100%" onclick="frmCopy.submit();" name="btnSearch"></td></tr>	
	</TABLE>
	</FORM>
</BODY>
</html>

<%
end Sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg="店舗マスタに必要なデータが存在しませんでした"
	case else
		xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
'HTML作成
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red"><strong><%=xMsg%><br></strong></font>
		<INPUT type="button" value="閉じる" style="HEIGHT: 23px; WIDTH: 60px" onclick="top.window.close();" name="btnClose">
	</TD>
	</TR>				
	</TABLE>

</body>
</HTML>
<%
end sub
%>

