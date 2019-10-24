<%@ Language=VBScript %>
<% Option Explicit %>
<% 
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
	Dim xSQL				'SQL文
	Dim xGroup				'GroupBy句 
	Dim aglngIdx			'ループカウンタ
    Dim agstrShiharaibi		'発注日　
    Dim aglngKigyoCd		'企業CD
	Dim aglngFCKigyoCd		'FC親企業CD
    Dim agintRcdNum			'表示件数
    Dim agstrTblData()
    Dim agintKensakuHoukou  '検索方向
	Dim aglngDataTotal      '検索データトータル件数
	Dim agintHyoujiKensu
	Dim xResultFlg			'検索結果フラグ
	Dim agstrShiharaibiFrom
	Dim	agstrShiharaibiTo
	Dim agstrShiharaibiM
	Dim agstrErrStr			'エラーメッセージ
	dim agstrDenpyoNo
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">

<script Language="JavaScript">
<!--
	history.forward(); 
var Win;
//ｳｲﾝﾄﾞｳの制御 & 項目の送信
function asOpenWin(xVal1,xVal2,xVal3,xVal4,xVal5,xVal6)
{
    Win = window.open("../gkf190/default.asp?hidShiharaibi=" + xVal1 + 
    "&hidShiharaiCd=" + xVal2 + "&hidShiharaiNm=" + xVal3 + "&hidDenpyouNo=" + xVal4 + 
    "&hidPhase=" + xVal5 + "&selKigyo=" + xVal6,"SecondWin","toolbar=no,width=775,height=480,location=no,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	Win.moveTo(0,0);
}

function asOpenTyokuden()
{
	Win = window.open("","SecondWin","toolbar=no,location=no,width=775,height=480,directories=no,status=yes,menubar=no,scrollbars=no,resizable=no");
	frmTyokuden.action = "../gkf190/default.asp";
	frmTyokuden.target = "SecondWin";
	frmTyokuden.submit();
}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}


-->
</script>
</head>

<%
	'メイン
	call Main
	
sub Main()
	'伝票番号
	agstrDenpyoNo = request("hidDenpyouNo")

    '企業コードセット　
    aglngKigyoCd=Session("wk_ComCD")		'企業CD
	aglngFCKigyoCd = request("selKigyo")	'FC親企業CD
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'明細表示
	call MeisaiHTML

End sub
%>

<%
Sub MeisaiHTML()
'************************************************************************
'*  関数名　　: Sub MeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'伝票番号チェック
	if agstrDenpyoNo <> "" then
		call asTyokudenHTML
		exit sub
	end if

    '検索方向セット
    if request("hidKensakuHoukou") = "" then
		agintKensakuHoukou=0
		'表示件数
		agintHyoujiKensu = request("selHyoujiKensu")
		'支払日セット(初回時)
		agstrShiharaibiM = Request("selShiharaibi_Month")
		'初期検索時Session変数をセット
		if Len(agstrShiharaibiM) = 1 then
			agstrShiharaibiM = "0" & agstrShiharaibiM
		end if 
		agstrShiharaibi = Request("selShiharaibi_Year") & "/" & agstrShiharaibiM
 	else
		'表示件数
		agintHyoujiKensu = request("hidHyoujiKensu")
	    '支払日
	    agstrShiharaibi = request("hidShiharaibi")
	    '検索方向
	    agintKensakuHoukou=request("hidKensakuHoukou")
	end if

 	'支払日検索開始日
 	agstrShiharaibiFrom = agstrShiharaibi & "/01"
 	'支払日検索終了日
 	agstrShiharaibiTo = cfGetLastDate(agstrShiharaibi)

    xSQL = " SELECT K_FC支払伝票HF.支払日, K_FC支払伝票HF.仕入先CD, M_企業仕入先.仕入先略称," & _
           " K_FC支払伝票HF.伝票番号, K_FC支払伝票HF.伝票合計金額,K_FC支払伝票HF.FC親企業CD" & _
           " FROM K_FC支払伝票HF" & _
           " INNER JOIN M_企業仕入先 ON K_FC支払伝票HF.FC親企業CD = M_企業仕入先.企業CD AND" & _
           " K_FC支払伝票HF.仕入先CD = M_企業仕入先.仕入先CD"

	if request("hidSelected") <> "" then
		xSQL=xSQL & " Where K_FC支払伝票HF.支払日 BETWEEN '" & agstrShiharaibiFrom & "'"
		xSQL=xSQL & " AND '" & agstrShiharaibiTo & "'"
		xSQL=xSQL & " AND K_FC支払伝票HF.企業CD = " & aglngKigyoCd
		if aglngFCKigyoCd <> "NOSELECT" then
			xSQL=xSQL & " AND K_FC支払伝票HF.FC親企業CD = " & aglngFCKigyoCd
		end if
		xSQL=xSQL & " ORDER BY K_FC支払伝票HF.支払日,K_FC支払伝票HF.仕入先CD,K_FC支払伝票HF.伝票番号"
    else
		xSQL=xSQL & " Where K_FC支払伝票HF.支払日 BETWEEN '" & agstrShiharaibiFrom & "'"
		xSQL=xSQL & " AND '" & agstrShiharaibiTo & "'"
		xSQL=xSQL & " AND K_FC支払伝票HF.企業CD =" & aglngKigyoCd
		if aglngFCKigyoCd <> "NOSELECT" then
			xSQL=xSQL & " AND K_FC支払伝票HF.FC親企業CD = " & aglngFCKigyoCd
		end if
		xSQL=xSQL & " AND K_FC支払伝票HF.仕入先CD in ( " & request("selShiiresaki") & ")"
    end if

    '検索開始レコード位置設定
	agintRcdNum=request("hidRcdNumber")

	'検索データの取得
	xResultFlg = cfMkSearchTbl(xSQL,agintKensakuHoukou,cInt(agintHyoujiKensu),agintRcdNum,aglngDataTotal,agstrTblData,True)
%>
<script language="javascript">
<!--
	parent.fraCommand.document.kensakuimg.disabled=false;
	parent.fraCommand.document.kensakuimg.src="../images/kensakukaishi.gif";
//-->
</script>
<%			
	select case xResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		aglngDataTotal = 0
		call NullHTML
		exit sub
	case SQL_NG
	'エラー
		call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
		exit sub
	case else
	'HTML文作成
		'前週実績
		call EditHTML
	end select	
End sub
%>

<%
Sub EditHTML()
'************************************************************************
'*  関数名　　: Sub EditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
	'HTML作成
	%>
	<body onUnload="asWindowChk();">
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">
	<% 
	'ページ判定処理
	select case xResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		%>
	    <table WIDTH="300px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = Buying_TABLE_BORDERCOLOR %>" bordercolordark="<% = Buying_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = Buying_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		<td NOWRAP bgcolor="<% = Buying_TABLE_TITLE %>" align="center">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngDataTotal %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/agintHyoujiKensu + 1%> / <% = (agintHyoujiKensu + aglngDataTotal - 1)\agintHyoujiKensu %>ページ）
		</font>
		</td>
		</tr>
		</table>
		<%
		call KekkaTbl
		%>
		</td></tr></table>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table width="500px" ALIGN="center" HEIGHT="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
		<td NOWRAP align="center" width="100px"><input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
	    <td>
	    <table WIDTH="300px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = Buying_TABLE_BORDERCOLOR %>" bordercolordark="<% = Buying_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = Buying_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		<td NOWRAP bgcolor="<% = Buying_TABLE_TITLE %>" align="center">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngDataTotal %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/agintHyoujiKensu + 1%> / <% = (agintHyoujiKensu + aglngDataTotal - 1)\agintHyoujiKensu %>ページ）
		</font>
		</td>
		</tr>
		</table>
		</td>
	    <td width="100px"></td>
	    </tr>
		</table>
		<%
		'検索結果データ表示
		call KekkaTbl
		%>
		</td></tr>
		</table></td></tr></table>
		<!--戻るボタン用フォーム-->
		<form action="meisai.asp" method="post" name="beforedata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="hidShiharaibi" value="<% = agstrShiharaibi %>">
		<input type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="hidSelected" value="<%=request("hidSelected")%>">
		<input type="hidden" name="selKigyo" value="<%=aglngFCKigyoCd%>">

		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table width="500px" ALIGN="center" HEIGHT="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
		<td NOWRAP align="center" width="100px"><input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
	    <td>
	    <table WIDTH="300px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = Buying_TABLE_BORDERCOLOR %>" bordercolordark="<% = Buying_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% =Buying_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		<td NOWRAP bgcolor="<% = Buying_TABLE_TITLE %>" align="center">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngDataTotal %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/agintHyoujiKensu + 1%> / <% = (agintHyoujiKensu + aglngDataTotal - 1)\agintHyoujiKensu %>ページ）
		</font>
		</td>
		</tr>
		</table>
		</td>
		<td NOWRAP align="center" width="100px">
		<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
	    </tr>
		</table>
			<%
		'検索結果データ表示
		call KekkaTbl
		%>
		</td></tr>
		</table></td></tr></table>
		<!--戻るボタン用フォーム-->
		<form action="meisai.asp" method="post" name="beforedata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="hidShiharaibi" value="<% = agstrShiharaibi %>">
		<input type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="hidSelected" value="<%=request("hidSelected")%>">
		<input type="hidden" name="selKigyo" value="<%=aglngFCKigyoCd%>">
		</form>
		<!--次ボタン用フォーム-->
		<form action="meisai.asp" method="post" name="nextdata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="hidShiharaibi" value="<% = agstrShiharaibi %>">
		<input type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="hidSelected" value="<%=request("hidSelected")%>">
		<input type="hidden" name="selKigyo" value="<%=aglngFCKigyoCd%>">
		</form>
		</body>
		</html>
		<%
	case BUTTON_NEXT
	'最初のページのときの処理
		%>
		<table width="500px" ALIGN="center" HEIGHT="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
		<td NOWRAP align="center" width="100px"></td>
	    <td>
	    <table WIDTH="300px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = Buying_TABLE_BORDERCOLOR %>" bordercolordark="<% = Buying_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = Buying_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		<td NOWRAP bgcolor="<% = Buying_TABLE_TITLE %>" align="center">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngDataTotal %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/agintHyoujiKensu + 1%> / <% = (agintHyoujiKensu + aglngDataTotal - 1)\agintHyoujiKensu %>ページ）
		</font>
		</td>
		</tr>
		</table>
		</td>
		<td NOWRAP align="center" width="100px">
		<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
	    </tr>
		</table>
		<%
		'検索結果データ表示
		call KekkaTbl
		%>
		</td></tr>
		</table>
		</td></tr></table>
		<!--次ボタン用フォーム-->
		<form action="meisai.asp" method="post" name="nextdata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="hidShiharaibi" value="<% = agstrShiharaibi %>">
		<input type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="hidSelected" value="<%=request("hidSelected")%>">
		<input type="hidden" name="selKigyo" value="<%=aglngFCKigyoCd%>">
		</form>
		</body>
		</html>
		<%
	end select
end sub
%>

<%
Sub KekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
dim apstrYobiNm
	%>
	<table WIDTH="590px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = Buying_TABLE_BORDERCOLOR %>" bordercolordark="<% = Buying_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = Buying_TABLE_BORDERCOLORLIGHT %>">
	<form method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
    <input type="hidden" name="hidHyoujiKensu">
		
		<tr>
			<td noWrap width="120px" height="26px" bgcolor="<% =Buying_TABLE_TITLE %>" ALIGN="center"><font color="white">支払日</font></td>
			<td noWrap width="80px" height="26px" bgcolor="<% = Buying_TABLE_TITLE %>" ALIGN="center"><font color="white">支払先コード</font></td>
			<td noWrap width="230px" height="26px" bgcolor="<% = Buying_TABLE_TITLE %>" ALIGN="center"><font color="white">支払先名</font></td>
			<td noWrap width="80px" height="26px" bgcolor="<% = Buying_TABLE_TITLE %>" ALIGN="center"><font color="white">伝票番号</font></td>
			<td noWrap width="80px" height="26px" bgcolor="<% = Buying_TABLE_TITLE %>" ALIGN="center"><font color="white">支払金額</font></td>
		</tr>
<%
		for aglngIdx = 0 to ubound(agstrTblData,2)

			'曜日名取得
			select case weekday(agstrTblData(0,aglngIdx))
				case 1
					apstrYobiNm = " (日)"	
				case 2
					apstrYobiNm = " (月)"	
				case 3
					apstrYobiNm = " (火)"	
				case 4
					apstrYobiNm = " (水)"	
				case 5
					apstrYobiNm = " (木)"	
				case 6
					apstrYobiNm = " (金)"	
				case 7
					apstrYobiNm = " (土)"	
			end select
%>
			<tr>
				<td noWrap width="120px" height="26px" bgcolor="<% = Buying_TABLE_FIELD %>" ALIGN="center"><%= cfSetSpace(agstrTblData(0,aglngIdx)) %><%=apstrYobiNm%></td>
				<td noWrap width="80px" height="26px" bgcolor="<% = Buying_TABLE_FIELD %>" ALIGN="right"><%= cfSetSpace(agstrTblData(1,aglngIdx)) %></td>
				<td noWrap width="230px" height="26px" bgcolor="<% = Buying_TABLE_FIELD %>" ALIGN="left"><%= cfSetSpace(agstrTblData(2,aglngIdx)) %></td>
				<td noWrap width="80px" height="26px" bgcolor="<% = Buying_TABLE_FIELD %>" ALIGN="right">
				<a href="javascript:asOpenWin(<%="'" & agstrTblData(0,aglngIdx) & "'"%>,<%=agstrTblData(1,aglngIdx)%>,<%="'" & agstrTblData(2,aglngIdx) & "'"%>,<%=agstrTblData(3,aglngIdx)%>,0,<%=agstrTblData(5,aglngIdx)%>);">
				<%= cfSetSpace(agstrTblData(3,aglngIdx)) %></a></td>
				<td noWrap width="80px" height="26px" bgcolor="<% = Buying_TABLE_FIELD %>" ALIGN="right"><%= cfSetSpace(formatnumber(agstrTblData(4,aglngIdx),0,-1,0,-1)) %></td>
			</tr>
<%
		next
%>
	</form>
	</table>
<%
end sub
%>

<%
Sub asTyokudenHTML
		
		'伝票チェック
		xSQL=" SELECT 伝票番号,FC親企業CD FROM K_FC支払伝票HF WHERE 企業CD=" & aglngKigyoCd
'		if aglngFCKigyoCd <> "NOSELECT" then
'			xSQL=xSQL & " AND K_FC支払伝票HF.FC親企業CD = " & aglngFCKigyoCd
'		end if
		xSQL=xSQL & " AND 伝票番号 =" & agstrDenpyoNo
				
		xResultFlg = cfMkArraySearchData(xSQL,aglngDataTotal,agstrTblData,true)
		if xResultFlg=SQL_DATA_NONE then
			agstrErrStr = "伝票番号(" & agstrDenpyoNo & ")は存在しません"
			call ErrorHTML(agstrErrStr)	
			exit sub
		end if
%>		
	<body onload="asOpenTyokuden();">
		<form action name="frmTyokuden" method="post" target>
			<input type="hidden" name="selKigyo" value="<%=agstrTblData(1,aglngIdx)%>">
			<input type="hidden" name="hidShiharaibi" value="<%=request("hidShiharaibi")%>">	
			<input type="hidden" name="hidShiharaiCd" value="<%=request("hidShiharaiCd")%>">	
			<input type="hidden" name="hidShiharaiNm" value="<%=request("hidShiharaiNm")%>">	
			<input type="hidden" name="hidDenpyouNo" value="<%=request("hidDenpyouNo")%>">	
			<input type="hidden" name="hidPhase" value="<%=request("hidPhase")%>">	
		</form>
	</body>
<%
end sub
%>

<%
Sub NullHTML()
'************************************************************************
'*  関数名　　: Sub NullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
	%>
	<body>
	
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red" size="4"><strong>検索データはありませんでした<strong></font>
	</td></tr>
	</table>
	</center>
	
	</body>
	</html>
	<%
end sub
%>

<%
Sub ErrorHTML(apErrMsg)
'************************************************************************
'*  関数名　　: Sub ErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
%>
	<body>

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red" size="4"><strong><%=apErrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>