<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : FAQ/FAQ.asp
'*  版数　　　　　: 001
'*  機能概要　　　: FAQ画面
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<title>株式会社トーホービジネスサービス：品質管理代行サービス　FAQ～よくあるご質問～</title>
</head>
<%
	Dim apstrFAQBunrui()
	Dim apintFAQBunruiCnt
	Dim apstrFAQ()
	Dim apintFAQCnt
		
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	'FAQ分類取得
	if afGetFAQBunrui() = false then
		exit sub
	end if

	'FAQ取得
	if afGetFAQ() = false then
		exit sub
	end if	

	'HTML作成
	call asEditHtml

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetFAQBunrui()
'************************************************************************
'*  関数名　　: afGetFAQBunrui() 
'*  機能概要　: 表示分類取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
	afGetFAQBunrui = false
		
	'FAQ分類
	xSql = "select distinct M_品質管理FAQ分類.分類CD,分類名"
	xSql = xSql & " from BZ_品質管理FAQ詳細 "
	xSql = xSql & " left join M_品質管理FAQ分類 "
	xSql = xSql & "   on BZ_品質管理FAQ詳細.分類CD=M_品質管理FAQ分類.分類CD "
	xSql = xSql & "where BZ_品質管理FAQ詳細.表示ﾌﾗｸﾞ=1 "
	xSql = xSql & "order by M_品質管理FAQ分類.分類CD"

	Select Case cfMkArraySearchData(xSql,apintFAQBunruiCnt,apstrFAQBunrui,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetFAQBunrui(FAQ.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_FAQ")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditErrorHtml("FAQ分類マスタが登録されていません（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetFAQBunrui = true

end function
%>
<%
function afGetFAQ()
'************************************************************************
'*  関数名　　: afGetFAQ() 
'*  機能概要　: 表示FAQ取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	afGetFAQ = false
		
	'FAQ分類
	xSql = "select M_品質管理FAQ分類.分類CD,分類名,管理CD,質問内容,回答内容"
	xSql = xSql & " from BZ_品質管理FAQ詳細"
	xSql = xSql & " left join M_品質管理FAQ分類 "
	xSql = xSql & "   on BZ_品質管理FAQ詳細.分類CD=M_品質管理FAQ分類.分類CD "
	xSql = xSql & "where 表示ﾌﾗｸﾞ=1"
	xSql = xSql & "order by M_品質管理FAQ分類.分類CD,管理CD"

	Select Case cfMkArraySearchData(xSql,apintFAQCnt,apstrFAQ,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetFAQ(FAQ.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_FAQ")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	case SQL_SUCCESS
	end select
	
	afGetFAQ = true

end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: HTML作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xIdx
Dim xOldBunrui
%>
<body leftmargin="30px">
<table height="10px" width="740px">
	<tr>
		<td width="20px"><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">FAQ　～よくあるご質問～</td>
		<td align="right">
			<input type="button" name="btnClose" onclick="window.close()" value="　閉じる　">
		</td>		
	</tr>
</table>
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>
<table class="tblBase">	
	<tr class="tblShinki">
	
	<%for xIdx = 0 to apintFAQBunruiCnt-1%>
		<td class="tblShinki">&nbsp;
			<a href="#<%=apstrFAQBunrui(0,xIdx)%>">
				<%=apstrFAQBunrui(1,xIdx)%>
			</a>
			&nbsp;	
		</td>
		<%if ((xIdx+1) mod 4) = 0 and xIdx<>apintFAQBunruiCnt-1 then%>	
			</tr>
			<tr height="7px"><td colspan="4"></td></tr>
			<tr class="tblShinki">
		<%end if%>
	<%next%>			
	</tr>
</table>

<table height="20px"><tr><td></td></tr></table><%'横ブランク%>
<table height="10px" width="740px">

<%for xIdx = 0 to apintFAQCnt-1%>
	<%if trim(xOldBunrui)<>trim(apstrFAQ(1,xIdx)) then%>		
		<tr>
			<td colspan="3" align="left"><hr width="740px" color="darkgray" style="border-style : dotted;"></td>
		</tr>
		<%if xIdx <> 0 then%>	
		<tr align="right">
			<td colspan="3">
				<a href="#">▲ページトップへ</a>
			</td>
		</tr>
		<%end if%>
		</table>
		<a id="<%=apstrFAQ(0,xIdx)%>"></a>
		<table width="740px">			
		<tr height="30px" valign="top">
			<td align="right" width="20px">
				<img src="../image/indexOrange.gif" WIDTH="18" HEIGHT="18">
			</td>
			<td class="fontSubTitle" colspan="2" width="720px"><%=apstrFAQ(1,xIdx)%></td>
		</tr>
		<%xOldBunrui=apstrFAQ(1,xIdx)%>
	<%end if%>
	<tr height="20px" valign="top">
		<td width="20px"></td>
		<td align="right" width="20px">
			<img src="../image/iconQuestion.gif" WIDTH="25" HEIGHT="25">
		</td>
		<td width="700px" style="padding: 6px 2px 2px 2px"><%=replace(apstrFAQ(3,xIdx),chr(13),"<br>")%></td>	
	</tr>
	<tr height="3px"><td></td><td></td><td></td>	
	</tr>
	<tr height="20px" valign="top">
		<td width="20px"></td>
		<td align="right" width="20px">
			<img src="../image/iconAnswer.gif" WIDTH="25" HEIGHT="25">
		</td>
		<td width="700px" style="padding: 6px 2px 2px 2px"><%=replace(apstrFAQ(4,xIdx),chr(13),"<br>")%></td>	
	</tr>
	<tr height="25px"><td></td><td></td><td></td>	
	</tr>		
<%next%>
<tr>
	<td colspan="3" align="left"><hr width="740px" color="darkgray" style="border-style : dotted;"></td>
</tr>
<tr align="right">
	<td colspan="3">
		<a href="#">▲ページトップへ</a>
	</td>
</tr>
</table>
<table height="700px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
</body>
</html>
<%
end sub
%>

<%
sub asEditErrorHtml(byval vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>