<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : head.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../portal/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../vbscript.asp"-->
<%
	'■ 変数宣言
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_SUBWIN_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
// 検索ボタン押下処理
function afOnclickSubmit()
{
	// ◆ 入力チェック ◆
	// 企業CDFrom - コードチェック
	<% csIsCode "document.frmSearch.txtKigyoCdFrom"%>
	// 企業CDTo - コードチェック
	<% csIsCode "document.frmSearch.txtKigyoCdTo"%>
	// 企業CD - 大小比較
	<% csNumcompare "document.frmSearch.txtKigyoCdFrom","document.frmSearch.txtKigyoCdTo" %>
	// 企業名称 - SQL不正文字列チェック
	<% csChkSQL "document.frmSearch.txtKigyoName" %>
	// 店舗系チェックはフォーム部品が存在する場合のみ行う
	if (document.frmSearch.txtTenpoCdFrom != undefined) {
		// 店舗CDFrom - コードチェック
		<% csIsCode "document.frmSearch.txtTenpoCdFrom"%>
		// 店舗CDTo - コードチェック
		<% csIsCode "document.frmSearch.txtTenpoCdTo"%>
		// 店舗CD - 大小比較
		<% csNumcompare "document.frmSearch.txtTenpoCdFrom","document.frmSearch.txtTenpoCdTo" %>
		// 店舗名称 - SQL不正文字列チェック
		<% csChkSQL "document.frmSearch.txtTenpoName" %>
	}
	
	// フォームサブミット
	document.frmSearch.submit();
}
-->
</SCRIPT>
</HEAD>

<%	
	'メイン処理実行
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Dim xstrSrcKbnName1		'検索区分名称1
	Dim xstrSrcKbnName2		'検索区分名称2
	Dim	xblnDispSrcKigyo	'企業検索表示ﾌﾗｸﾞ
	Dim	xblnDispSrcTenpo	'店舗検索表示ﾌﾗｸﾞ
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'検索区分別設定
	Select Case CInt(Request("hidSrcKbn"))
		Case 2
			xstrSrcKbnName1  = "仕入先"
			xstrSrcKbnName2  = "営業所"
			xblnDispSrcKigyo = True
			xblnDispSrcTenpo = True
		Case 3
			xstrSrcKbnName1 = "企業"
			xstrSrcKbnName2 = "店舗"
			xblnDispSrcKigyo = True
			xblnDispSrcTenpo = True
		Case 6
			xstrSrcKbnName1 = "メーカー"
			xstrSrcKbnName2 = ""
			xblnDispSrcKigyo = True
			xblnDispSrcTenpo = False
	End Select
	
	
	'HTML文作成
%>
<BODY onload ="frmSearch.submit();" bgcolor="papayawhip">
<FORM action="body.asp" method="post" name="frmSearch" target="fraBody">
	<%'****** ヘッダ *****%>
	<TABLE WIDTH="260px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		   bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		   bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
	<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<TD ALIGN="center">
			<FONT color=white>
				<%= xstrSrcKbnName1%>選択
			</FONT>
		</TD>
	</TR>
	</TABLE>
	<%'****** 検索条件入力 *****%>
	<TABLE WIDTH="260px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		   bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		   bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align="center">
	<%'----- 表示件数 -----%>
	<TR>
		<TD NOWRAP WIDTH="85px" bgcolor=<% = SUBWIN_TABLE_TITLE %> >
			<FONT color="white">表示件数</FONT>
		</TD>
		<TD NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>" >
			<SELECT size="1" name="selDispNum" style="WIDTH:45px">
				<OPTION value=5>5</OPTION>
				<OPTION value=10 selected>10</OPTION>
				<OPTION value=15>15</OPTION>
				<OPTION value=20>20</OPTION>
				<OPTION value=25>25</OPTION>
			</SELECT>件
		</TD>
	</TR>
	<%If xblnDispSrcKigyo Then%>
	<%'----- 企業コード -----%>
	<TR>
		<TD NOWRAP WIDTH=85px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<FONT color=white>
				<%= xstrSrcKbnName1%>コード
			</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			<INPUT type="text" name="txtKigyoCdFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
			～
			<INPUT type="text" name="txtKigyoCdTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
		</TD>
	</TR>
	<%'----- 企業名称 -----%>
	<TR>
		<TD NOWRAP WIDTH=85px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<FONT color=white>
				<%= xstrSrcKbnName1%>名称
			</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			＊<INPUT type="text" name="txtKigyoName" style="HEIGHT: 22px; WIDTH: 135px">＊
		</TD>
	</TR>
	<%End If%>
	<%If xblnDispSrcTenpo Then%>
	<%'----- 店舗コード -----%>
	<TR>
		<TD NOWRAP WIDTH=85px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<FONT color=white>
				<%= xstrSrcKbnName2%>コード
			</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			<INPUT type="text" name="txtTenpoCdFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
			～
			<INPUT type="text" name="txtTenpoCdTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
		</TD>
	</TR>
	<%'----- 店舗名称 -----%>
	<TR>
		<TD NOWRAP WIDTH=85px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<FONT color=white>
				<%= xstrSrcKbnName2%>名称
			</FONT>
		</TD>
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			＊<INPUT type="text" name="txtTenpoName" style="HEIGHT: 22px; WIDTH: 135px">＊
		</TD>
	</TR>
	</TABLE>
	<%End If%>
	<%'****** 隠し項目 *****%>
	<INPUT type="hidden" name="hidSrcKbn"   value="<%= Request("hidSrcKbn")%>">
	<INPUT type="hidden" name="hidSelId"    value="<%= Request("hidSelId")%>">
	<INPUT type="hidden" name="hidCurPage"  value="1">
	<INPUT type="hidden" name="hidProcid"   value="<%= Request("hidProcid")%>">
</FORM>

</BODY>
</HTML>
<%
End Sub
%>
