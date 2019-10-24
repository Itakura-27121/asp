<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 買掛伝票概要情報を表示（FCジー）
'*  備考            :
'*  更新履歴        : 2002/11/29 Ver 001 版数を001とする  by 山村
'*                  : 2003/03/25 Ver 002 売上日表示対応  by toho大森
'*                  : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*                  : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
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
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<title>買掛明細照合</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
'グローバル定数定義
Const TABLE_WIDTH = "390px"
Const COL1_WIDTH = "130px"
Const COL2_WIDTH = "260px"

'グローバル変数定義
Dim agstrKigyo			'企業コード
Dim agstrSiire			'仕入先コード
Dim agstrTenpo			'店舗コード
Dim agstrNouhinbi		'納品日
Dim agstrSeisanbi		'精算仕入日
Dim agstrDenpyoNo		'伝票番号
Dim agstrSaiKingaku		'差異金額
Dim agstrSaiZeinuki		'差異税抜金額
Dim agstrSaiTax         '差異消費税
Dim agstrUriagebi		'売上日
Dim agstrSiireNM		'仕入先名
Dim agstrTenpoNM		'店舗名
Dim agstrKigyoNM		'企業名

Dim agstrMsg			'メッセージ

	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2002/11/29 Ver 001 版数を001とする  by 山村
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'************************************************************************
Dim xSql
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	agstrKigyo = Request("hdnselKigyo")
	agstrSiire = Request("hdnSiireCD")
	agstrTenpo = Request("hdnTenpoCD")
	agstrNouhinbi = Request("hdnNouhinbi")
	agstrSeisanbi = Request("hdnSeisanbi")
	If IsNull(agstrSeisanbi) or Trim(agstrSeisanbi)="" Then
		agstrSeisanbi="　"
	End If
	agstrDenpyoNo = Request("hdnDenpyoNo")
	agstrSaiKingaku = Request("hdnSai")
    agstrSaiZeinuki = Request("hdnSaiZeinuki")
    agstrSaiTax = Request("hdnSaiTax")

	agstrUriagebi = Request("hdnUriagebi")
	If IsNull(agstrUriagebi) or Trim(agstrUriagebi)="" Then
		agstrUriagebi="　"
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．仕入先名取得
	xSql = "SELECT 仕入先略称 FROM M_仕入先"
	xSql = xSql & " WHERE 仕入先CD=" & Clng(agstrSiire)
	'検索データの取得
	'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
	'Response.End
	Select Case cfGetSearchData(xSql,agstrSiireNM,True)
	'Case SQL_DATA_NONE
	'	'データ無し処理
	'	Call asErrorHTML(1)
	'	Exit Sub
	Case SQL_NG
		Response.Write "<!--" & xSql & "-->"
		Call asErrorHTML(99)
		Exit Sub
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．店舗名取得
	xSql = "SELECT 店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD=" & Clng(agstrKigyo)
	xSql = xSql & " AND 店舗CD=" & Clng(agstrTenpo)
	'検索データの取得
	'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
	'Response.End
	Select Case cfGetSearchData(xSql,agstrTenpoNM,True)
	'Case SQL_DATA_NONE
	'	'データ無し処理
	'	Call asErrorHTML(2)
	'	Exit Sub
	Case SQL_NG
		Response.Write "<!--" & xSql & "-->"
		Call asErrorHTML(99)
		Exit Sub
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．企業名取得
	xSql = "SELECT 企業略称 FROM M_企業"
	xSql = xSql & " WHERE 企業CD=" & Clng(agstrKigyo)
	'検索データの取得
	'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
	'Response.End
	Select Case cfGetSearchData(xSql,agstrKigyoNM,True)
	'Case SQL_DATA_NONE
	'	'データ無し処理
	'	Call asErrorHTML(3)
	'	Exit Sub
	Case SQL_NG
		Response.Write "<!--" & xSql & "-->"
		Call asErrorHTML(99)
		Exit Sub
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Call asCreate_HTML
	
End Sub


Sub asCreate_HTML()
'************************************************************************
'*  関数名      : asCreate_HTML()
'*  版数        : 001
'*  機能概要    : 画面表示HTML
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'************************************************************************
%>
<body>
	<table width="100%" height="100%">
	<tr>
		<td align="center">
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<table width="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		 BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<!--仕入先名-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">仕入先名</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrSiireNM %>
			</td>
		</tr>
		<!--企業名-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">企業名</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrKigyoNM %>
			</td>
		</tr>
		<!--店舗名-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">店舗名</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrTenpoNM %>
			</td>
		</tr>
		<!--納品日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">仕入日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrNouhinbi %>
			</td>
		</tr>
		<!--精算仕入日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">精算仕入日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrSeisanbi %>
			</td>
		</tr>
		<!--売上日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">売上日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =agstrUriagebi %>
			</td>
		</tr>
		<!--伝票番号-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				<font color="white">伝票番号</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				<% =Clng(agstrDenpyoNo) %>
			</td>
		</tr>
        <% If cint(Request("hdnOldFlg")) = 1 then %>
		    <!--差異金額-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				    <font color="white">差異金額（円）</font>
			    </td>
			    <td name="SaiKingaku" WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				    <% =FormatNumber(Clng(agstrSaiKingaku),0) %>
			    </td>
		    </tr>
        <% Else %>
		    <!--差異税抜金額-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				    <font color="white">差異税抜金額（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				    <% =FormatNumber(Clng(agstrSaiZeinuki),0) %>
			    </td>
		    </tr>
		    <!--差異消費税-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_TITLE %>">
				    <font color="white">差異消費税（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
				    <% =FormatNumber(Clng(agstrSaiTax),0) %>
			    </td>
		    </tr>
        <% End If %>


		</table>
		</form>
		</td>
	</tr>
	</table>

</body>
</html>
<%
End Sub


Sub asErrorHTML(apintMsgCd)
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2002/11/29 Ver 001 版数を001とする  by 山村
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'************************************************************************
Dim xMsg
	Select Case apintMsgCd
	Case 1
		xMsg = "仕入先マスタにデータがありませんでした"
	Case 2
		xMsg = "店舗マスタにデータがありませんでした"
	Case 3
		xMsg = "企業マスタにデータがありませんでした"
	Case Else
		'xMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		parent.location.href="data_none.asp?xMsg=<% =xMsg %>";
	}
	-->
	</script>
	<body onload="GotoError();">
	<center>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<font color="red"><strong><% =xMsg %><strong></font>
			</td>
		</tr>
		</table>
	</center>
	</body>
</html>
<%
End Sub
%>

