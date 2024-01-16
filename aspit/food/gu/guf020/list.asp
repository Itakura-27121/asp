<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 007
'*  機能概要        : 売掛伝票概要情報を表示
'*  備考            :
'*  更新履歴        : 2000/01/26 Ver 001 版数を001とする  by 林田
'*                  : 2003/03/21 Ver 002 精算仕入日表示対応  by toho大森
'*                  : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'*  　　　　　　    : 2011/09/20 Rev 11.9.20 金額非表示対応 by y.ikematsu
'*  　　　　　　　  : 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*  　　　　　　　  : 2020/01/23 Rev 20.1.23 No.34 店舗価格、本部価格の表示の改修（s-1014) by 田中
'*				    : 2024/01/11 Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
<title>売掛明細照合</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
'グローバル定数定義
Const TABLE_WIDTH = "380px"
Const COL1_WIDTH = "130px"
Const COL2_WIDTH = "250px"  

'グローバル変数定義
Dim agstrKigyo			'企業コード
Dim agstrTenpo			'店舗コード
Dim agstrNouhinbi		'納品日
Dim agstrShiirebi		'精算仕入日
Dim agstrDenpyoNo		'伝票番号
Dim agstrSaiKingaku		'差異金額
Dim agstrUriagebi		'売上日
Dim agstrKigyoNM		'企業名
Dim agstrTenpoNM		'店舗名
' --- add sta Rev 11.9.20 ---
Dim apstrKingakuHyojiFlg '金額表示ﾌﾗｸﾞ
' --- add end Rev 11.9.20 ---
Dim agstrSaiZeinuki		'差異税抜金額
Dim agstrSaiTax         '差異消費税
' --- add end Rev 24.1.11 ---
Dim agstrChoaiFlg               '帳合フラグ
Dim agstrJuchuShiiresakiCD      '受注仕入先コード
Dim agstrJuchuEigyoshoCD        '受注営業所コード
Dim agstrJuchuShiiresakiName    '受注仕入先名
Dim agstrJuchuEigyoshoName      '受注営業所名

	Dim agstrSql			'SQL文
	Dim agblnResultFlg		'結果フラグ

	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 005
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*  　　　　　　: 2011/09/20 Rev 11.9.20 金額非表示対応 by y.ikematsu
'*  　　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*				: 2024/01/11 Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
Dim xSql
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	agstrKigyo = Request("KigyoCD")
	agstrTenpo = Request("TenpoCD")
	agstrNouhinbi = Request("Nouhinbi")
	agstrShiirebi = Request("Shiirebi")
	If IsNull(agstrShiirebi) or Trim(agstrShiirebi)="" Then
		agstrShiirebi="　"
	End If
	agstrDenpyoNo = Request("DenpyoNo")
	agstrSaiKingaku = Request("SaiKingaku")
	agstrUriagebi = Request("Uriagebi")
	If IsNull(agstrUriagebi) or Trim(agstrUriagebi)="" Then
		agstrUriagebi="　"
	End If
' --- add sta Rev 11.9.20 ---
	apstrKingakuHyojiFlg = Request("KingakuHyoji")
' --- add end Rev 11.9.20 ---
    agstrSaiZeinuki = Request("hdnSaiZeinuki")
    agstrSaiTax = Request("hdnSaiTax")
' --- add end Rev 24.1.11 ---
    if Request("isChoai") = "1" then
        agstrChoaiFlg = 1
    else 
        agstrChoaiFlg = 0
    end if
    agstrJuchuShiiresakiCD = Request("juchuShiiresakiCD")
    agstrJuchuEigyoshoCD = Request("juchuEigyoshoCD")
    	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．企業名取得
	xSql = "SELECT 企業略称 FROM M_企業"
	xSql = xSql & " WHERE 企業CD=" & CLng(agstrKigyo)
	'検索データの取得
	'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
	'Response.End
	Select Case cfGetSearchData(xSql,agstrKigyoNM,True)
	Case SQL_DATA_NONE
		'データ無し処理
		Call asErrorHTML(1)
		Exit Sub
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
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
	Case SQL_DATA_NONE
		'データ無し処理
		Call asErrorHTML(2)
		Exit Sub
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
		Call asErrorHTML(99)
		Exit Sub
	End Select

    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．受注仕入先名取得
	xSql = "SELECT 仕入先略称 FROM M_仕入先"
	xSql = xSql & " WHERE 仕入先CD=" & Clng(agstrJuchuShiiresakiCD)
	'検索データの取得
	'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
	'Response.End
    Call csOutputLogTxt(err.number, xSql , "Error", "GUF020")
    
	Select Case cfGetSearchData(xSql,agstrJuchuShiiresakiName,True)
	Case SQL_DATA_NONE
		'データ無し処理
		Call asErrorHTML(2)
		Exit Sub
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
		Call asErrorHTML(99)
		Exit Sub
	End Select
    
    '@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．受注営業所名取得
	xSql = "SELECT 営業所名称 FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD=" & Clng(agstrJuchuShiiresakiCD)
    xSql = xSql & "     AND 営業所CD=" & Clng(agstrJuchuEigyoshoCD)
	'検索データの取得
	'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
	'Response.End
	Select Case cfGetSearchData(xSql,agstrJuchuEigyoshoName,True)
	Case SQL_DATA_NONE
		'データ無し処理
		agstrJuchuEigyoshoName = ""
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
		Call asErrorHTML(99)
		Exit Sub
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Call asCreate_HTML
	
End Sub


Sub asCreate_HTML()
'************************************************************************
'*  関数名      : asCreate_HTML()
'*  版数        : 004
'*  機能概要    : 画面表示HTML
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'*  　　　　　　: 2011/09/20 Rev 11.9.20 金額非表示対応 by y.ikematsu
'*  　　　　　　: 2020/01/23 Rev 20.1.23 No.34 店舗価格、本部価格の表示の改修（s-1014) by 田中
'*				: 2024/01/11 Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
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
		<!--企業名-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				<font color="white">企業名</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				<% =agstrKigyoNM %>
			</td>
		</tr>
		<!--店舗名-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				<font color="white">店舗名</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				<% =agstrTenpoNM %>
			</td>
		</tr>
        <% if agstrChoaiFlg = 1 then %>
            <!--受注仕入先名-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				    <font color="white">受注仕入先名</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				    <% =agstrJuchuShiiresakiName %>
			    </td>
		    </tr>
            <!--受注営業所名-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				    <font color="white">受注営業所名</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				    <% =agstrJuchuEigyoshoName %>
			    </td>
		    </tr>
        <% end if %>

		<!--納品日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				<font color="white">出荷日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				<% =agstrNouhinbi %>
			</td>
		</tr>
		<!--精算仕入日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				<font color="white">精算仕入日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				<% =agstrShiirebi %>
			</td>
		</tr>
		<!--売上日-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				<font color="white">売上日</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				<% =agstrUriagebi %>
			</td>
		</tr>

		<!--伝票番号-->
		<tr HEIGHT="20px">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				<font color="white">伝票番号</font>
			</td>
			<td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
				<% =CLng(agstrDenpyoNo) %>
			</td>
		</tr>
        <% If cint(Request("hdnOldFlg")) = 1 then %>
		<!-- 内税未対応モードの表示制御-->
		    <!--差異金額-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				    <font color="white">差異金額（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			    <% ' --- upd sta Rev 11.9.20 --- %>
			        <%' =FormatNumber(CLng(agstrSaiKingaku),0) %>
    <%			    If apstrKingakuHyojiFlg = "1" Then %> 
					    &nbsp;
    <%				Else
					    Response.Write FormatNumber(CLng(agstrSaiKingaku),0)
			        End If		
			    ' --- upd end Rev 11.9.20 --- %>
			    </td>
		    </tr>
        <% Else %>
            <!-- 内税対応済モードの表示制御-->
		    <!--差異税抜金額-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				    <font color="white">差異税抜金額（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
                    <%
                        If apstrKingakuHyojiFlg = "1" Then
                                Response.Write "&nbsp;"
                        Else
                                Response.Write FormatNumber(CLng(agstrSaiZeinuki),0)
                        End If
                     %>
			    </td>
		    </tr>
		    <!--差異消費税-->
		    <tr HEIGHT="20px">
			    <td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_TITLE %>">
				    <font color="white">差異消費税（円）</font>
			    </td>
			    <td WIDTH="<% = COL2_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
                     <%
                        If apstrKingakuHyojiFlg = "1" Then
                                Response.Write "&nbsp;"
                        Else
                                Response.Write FormatNumber(CLng(agstrSaiTax),0)
                        End If
                     %>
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
'*  更新履歴    : 2000/01/24 Ver 001 版数を001とする  by 林田
'*              : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'************************************************************************
Dim xMsg
	Select Case apintMsgCd
	Case 1
		xMsg = "企業マスタにデータがありませんでした"
	Case 2
		xMsg = "店舗マスタにデータがありませんでした"
	Case Else
		'xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		xMsg = "データベースエラー<br>(管理者に問い合わせてください)"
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

