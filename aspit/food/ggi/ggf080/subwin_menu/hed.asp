<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">

<script Language="JavaScript">
<!--

-->
</script>
</head>
<%

	'変数宣言
	Dim	aglngMenuKbn				'ﾒﾆｭｰ区分
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
    Dim agstrMenuBmnDataTbl()		'ﾒﾆｭｰ部門名保存配列
    Dim agintMenuBmnDataCnt		    'ﾒﾆｭｰ部門名保存配列・件数
    Dim aglngGyotaiCd				'業態CD
    Dim agingGyoTenKbn              '0;業態/1;店舗

'Add -S- Rev 13.7.9
	Dim apintKKZKeijoKbn		'経費科目在庫計上区分
'Add -E- Rev 13.7.9
	
	'メイン
	call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'************************************************************************
%>
<%
	'パラメータ情報の取得
	aglngMenuKbn = Request.QueryString("cgstrMenuKbn")
	aglngTenpoCd = Request.QueryString("cgstrTenpoCd")
	aglngGyotaiCd = Request.QueryString("cgstrGyotaiCd")

	'メニュー・半製品区分がメニューの場合
	if aglngMenuKbn = "0" then
		'メニュー部門情報取得
		if afGetMenuBmn() = false then exit sub	
	end if

'Add -S- Rev 13.7.9
	'メニュー・半製品区分が半製品の場合
	If aglngMenuKbn = "1" then
		' 経費科目在庫計上区分の取得
		If afGetKKZKeijoKbn(Session("wk_ComCD"), apintKKZKeijoKbn) = False Then
			Exit sub
		End If
	End If
'Add -E- Rev 13.7.9

	'HTML文作成
	call asMk_Html

%>

<%
end sub
%>

<%
sub asMk_Html()
'************************************************************************
'*  関数名　　: Sub asMk_Html() 
'*  版数　　　: 001
'*  機能概要　: 検索部のHTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'* 　　　　   : Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
%>
	<body bgcolor="papayawhip">

<%'Upd -S- Rev 13.7.9%>
<!--
	<form action="body.asp?cgstrMenuKbn=<%=aglngMenuKbn%>  &amp;cgstrTenpoCd=<%=aglngTenpoCd%>  &amp;cgstrGyotaiCd=<%=aglngGyotaiCd%>  &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>" method="post" name="frmSearch" target="fraBody">
-->
	<form action="body.asp?cgstrMenuKbn=<%=aglngMenuKbn%>  &amp;cgstrTenpoCd=<%=aglngTenpoCd%>  &amp;cgstrGyotaiCd=<%=aglngGyotaiCd%>  &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>" method="post" name="frmSearch" target="fraBody">
<%'Upd -E- Rev 13.7.9%>
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="345px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>">
		<%if aglngMenuKbn = "0" then%>
			<td ALIGN="center"><font color="white">メニュー選択</font></td>
		<%else%>
			<td ALIGN="center"><font color="white">食材選択</font></td>
		<%end if%>
		</tr>
	</table>
			
	<table WIDTH="345px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr>
			<td NOWRAP WIDTH="90px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
		<%if aglngMenuKbn = "0" then%>
			<tr>
				<td NOWRAP WIDTH="90px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ部門</font>
				</td>
				<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
					<select size="1" id="SelMenuBmn" name="SelMenuBmn" style="WIDTH:100%">
					<% call csMakeList(agstrMenuBmnDataTbl,0,1,"NOSELECT",true,agintMenuBmnDataCnt) %>
					</select>
				</td>
			</tr>
		<%end if%>
		<tr>
			<td NOWRAP WIDTH="90px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14">
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="90px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">名称</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 215px">＊
			</td>
		</tr>
<%'Add -S- Rev 13.7.9%>
		<%If aglngMenuKbn = "1" And CInt(apintKKZKeijoKbn) = 0 Then%>
			<td NOWRAP WIDTH="90px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">経費科目食材</font>
			<td align=left bgcolor=<% = SUBWIN_TABLE_FIELD %>>
				<input type="radio" value="0" name="rdoChkTanka" checked >含まない
				<input type="radio" value="1" name="rdoChkTanka" >含む
			</td>
		<%End If%>
<%'Add -E- Rev 13.7.9%>
		<input type="hidden" name="hidGyoTenKbn" value=<%=agingGyoTenKbn%>>
	</table>
	</form>
	</body>
	</html>

<%
end sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGetMenuBmn()
'************************************************************************
'*  関数名　　: function afGetMenuBmn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のﾒﾆｭｰ部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 中本
'*            : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetMenuBmn = false
	
	'店舗ﾒﾆｭｰ部門ﾏｽﾀから、店舗ごとのﾒﾆｭｰ部門データ取得
	apstrSQL = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 "
	apstrSQL =  apstrSQL & " FROM M_店舗ﾒﾆｭｰ部門 "
	apstrSQL =  apstrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
	apstrSQL =  apstrSQL & " AND 店舗CD = " & aglngTenpoCd
	apstrSQL =  apstrSQL & " ORDER BY ﾒﾆｭｰ部門CD"

	select case cfMkArraySearchData(apstrSQL,agintMenuBmnDataCnt,agstrMenuBmnDataTbl,True)
		
	case SQL_SUCCESS
		
		agingGyoTenKbn=1 '店舗部門M使用

	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMenuBmn(subwin_menu\hed.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf080")		
		call asErrorHTML(99)
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
	
		'ﾒﾆｭｰ部門ﾏｽﾀから、業態毎のﾒﾆｭｰ部門取得
		apstrSQL = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称" 
		apstrSQL =  apstrSQL & " FROM M_ﾒﾆｭｰ部門  "
		apstrSQL =  apstrSQL & " WHERE 企業CD=" & Session("wk_ComCD")
		apstrSQL =  apstrSQL & "   AND 業態CD=(select 業態CD from M_店舗" 
		apstrSQL =  apstrSQL & "               where 企業CD=" & Session("wk_ComCD") 
		apstrSQL =  apstrSQL & "                 and 店舗CD=" & aglngTenpoCd & ")"
		apstrSQL =  apstrSQL & " ORDER BY ﾒﾆｭｰ部門CD"

		select case cfMkArraySearchData(apstrSQL,agintMenuBmnDataCnt,agstrMenuBmnDataTbl,True)

		case SQL_SUCCESS
			
			agingGyoTenKbn=0   '業態部門M使用

		case SQL_NG
			'エラー
			call csOutputLogTxt(err.number, "afGetMenuBmn(subwin_menu\hed.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggf080")
			call asErrorHTML(99)
			exit function
			
		case SQL_DATA_NONE
		'検索データ無し
			call asErrorHTML(0)
			exit function
		
		end select

	end select
	
	afGetMenuBmn = True
	
End function
%>

<%
'Add -S- Rev 13.7.9
Function afGetKKZKeijoKbn(ByVal vKigyoCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function afGetKKZKeijoKbn() 
'*  版数　　　: 001
'*  機能概要　: 経費科目在庫計上区分の取得
'*  引数　　　: vKigyoCd                 ： 企業CD
'*  　　　　　: rData                    ： 経費科目在庫計上区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/07/09 Rev 13.7.09 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	afGetKKZKeijoKbn = False
	xSql = "SELECT 経費科目在庫計上区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & vKigyoCd
    select case cfGetSearchData(xSql,rData,True)
    case SQL_DATA_NONE
    '検索データ無し
		rData = ""
    case SQL_NG
    'エラー
		Call csOutputLogTxt(Err.Number, "afGetKKZKeijoKbn(body.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    end select

	afGetKKZKeijoKbn = True

End Function
'Add -E- Rev 13.7.9
%>
