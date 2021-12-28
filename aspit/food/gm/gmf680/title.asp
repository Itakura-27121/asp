<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : title.asp
'*  機能概要    : 
'*  備考        :
'*  更新履歴    : 2001/12/05 Ver 001 版数を001とする  by 田代
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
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
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
		}
		
	frmList.selHyoujiKensuList.value=apintKensu;
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	frmList.submit();
	frmCommand.submit();
}
-->
</script>

<% 
	call csGetCookie

    call asMain()

Sub asMain()
    Dim apstrWork
    Dim apintResultFlg
    
    '社員マスタ存在チェック
	'SQL文
	xStr = "SELECT 科目CD FROM M_科目"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD") 
	xStr = xStr & " AND 集計区分 = 0"
	xStr = xStr & " AND 経費区分 = 1"
	xStr = xStr & " ORDER BY 科目CD"

	'検索データの取得
	apintResultFlg = cfGetSearchData(xStr,apstrWork,True)
	
	select case apintResultFlg
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call asDisplayMsg(9)
		exit sub
	end select
%>
<body onload="asSetKensu();">
    <div style="min-width: 325px;">
        <table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
        <tr>
            <td NOWRAP width="175px" valign="top">
                <!--タイトル画像-->
                <img SRC="images/gmf680.gif" WIDTH="170" HEIGHT="40">
            </td>
        </tr>
        </table>
        <table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
        <tr>
            <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
                <font color="white">USER</font>
            </td>
            <td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
                <% = Session("LogonID") %>
            </td>
        </tr>
        <tr>
            <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
                <font color="white">企業名</font>
            </td>
            <td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
                <% = Session("wk_ComName") %>
            </td>
        </tr>
        </table>
    </div>
    <form name="frmList" target="fraList" action="list.asp" method="post">
        <input type="hidden" name="hidKensakuHoukou" value="0">
        <input type="hidden" name="selHyoujiKensuList">
    </form>
    <form name="frmCommand" target="fraCommand" action="command.asp" method="post">
        <input type="hidden" name="selHyoujiKensuList">
    </form>
</body>
</html>
<%	
end sub
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "科目マスタに該当データがありません"
	case 9
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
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
end sub
%>


