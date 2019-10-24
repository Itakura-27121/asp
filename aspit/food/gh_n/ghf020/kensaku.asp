<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名	: kensaku.asp
'*  版数		: 005
'*  機能概要	: 検索画面を表示(PC用)
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 新規作成 by 鈴木 
'*				: Rev 11.10.5 複数部門入力対応(仕入先発注) by 田坂
'************************************************************************
	
	'クッキー操作関数呼出
	Call csGetCookie
	Call csSetCookie
	
	'DB接続
	If Not cfConnectDatabase Then
		Call asHTMLError_PC(99)
		Response.End()
	End If
	
	'メイン処理
	Call asMain		
	
	'DB接続解除
	Call cfCloseDatabase

%>

<%
Sub asMain

	If afIsZenBumon() Then
		'複数部門入力対象で、有効な部門の登録がない場合は発注条件設定画面に強制遷移する
		Dim xArrBumon()
		If Not afGetBumon(xArrBumon) Then
			Exit Sub
		End If
	End If
	
	'検索画面用のデータ取得
	If Not afGetKensakuData_Common Then
		Call asHTMLError_PC(agintError)
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>



<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/26 Ver 001 版数を001とする  by 志藤
'************************************************************************
	Dim xIdx
	Dim xBodyOnLoad
	Dim xFormAction
	
	'BODY読込み時処理設定
	xBodyOnLoad = "asSetKensu();"
	If CInt(agDispPhase) = G_CON_PHASE_NOUHIN Then
		xBodyOnLoad = xBodyOnLoad & "csChgSecondListValue(frmKensaku.selHBunrui,0,xKiteiTbl[0],false,false,valHBunrui,txtHBunrui,cntHBunrui);"
	Else
		xBodyOnLoad = xBodyOnLoad & "csChgSecondListValue(frmKensaku.selHBunrui,frmKensaku.selShiiresaki.selectedIndex,xKiteiTbl[frmKensaku.selShiiresaki.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);"
	End If
	If CStr(agstrDefaultDisp) <> "1" Then
		xBodyOnLoad = xBodyOnLoad & "frmKensaku.submit();"
	End If
	
	'FormのAction設定
	Select Case CInt(agDispPhase)
		Case G_CON_PHASE_SHIIRE
			xFormAction = "meisai_shiire.asp"
		Case G_CON_PHASE_NOUHIN
			xFormAction = "meisai_nouhin.asp"
		Case Else
			xFormAction = "meisai_syoku.asp"
	End Select
	
	'親子セレクトボックス設定
	cgstrSecondValueNm	= "valHBunrui"							'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHBunrui"							'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHBunrui"							'発注分類リスト組織上位毎カウント JAVA格納配列名
	Call csMoveArray(agstrShiireDataTbl_Combo,cgintFirst)		'配列セット(仕入先)
	Call csMoveArray(agstrHBunruiTbl_Combo,cgintSecond)			'配列セット(発注分類)
	Call csMakeSecondArray(agstrComboFlg,agstrComboCnt,0,0,1,2)	'Java配列セット
	Call csChgSecondListValue
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>
<script Language="JavaScript">

//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}

//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;
}

xKiteiTbl = new Array;
// 仕入先＆発注分類コンボの規定値設定
<%For xIdx = 0 To UBound(agstrShiireDataTbl_Combo, 2)%>
		xKiteiTbl[<%= xIdx%>] = '<%= agstrShiireDataTbl_Combo(2, xIdx)%>';
<%Next%>
function ChangeJoken(xHBunruiCd,xShiireCd)
{
	//引継ぎ発注分類CDをデフォルトに設定(はずすと検索条件をデフォルト)
	xHBunruiCd = '<% = agstrHBunruiCd %>';
		
	for (i=0; i < document.frmKensaku.selHBunrui.length; i++){
		if (document.frmKensaku.selHBunrui.options[i].value == xHBunruiCd){
			document.frmKensaku.selHBunrui.selectedIndex = i;
		}
	}
	for (i=0; i < document.frmKensaku.selShiiresaki.length; i++){
		if (document.frmKensaku.selShiiresaki.options[i].value == xShiireCd){
			document.frmKensaku.selShiiresaki.selectedIndex = i;
		}
	}
	document.frmKensaku.selDaibunrui.selectedIndex = 0;
	csChgSecondListValue(frmKensaku.selHBunrui,frmKensaku.selShiiresaki.selectedIndex,xKiteiTbl[frmKensaku.selShiiresaki.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);
}

//-->
</script>
<body OnLoad="<%= xBodyOnLoad%>">
<form action="<%= xFormAction%>" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	<!--検索条件ヘッダ-->
	<table WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="15px">
		<td ALIGN="center" width="22%"><font color="white">発注想定日</font></td>
		<td ALIGN="left" width="15%"><font color="white">店舗名</font></td>
		<td ALIGN="left" bgcolor="<% = ORDER_TABLE_FIELD %>"><% = agstrTenpoNm%></td>
	</tr>
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="15px">
		<td ALIGN="center" bgcolor="<% = ORDER_TABLE_FIELD %>"><% = mid(agstrHacchuDay,6,2) & "/" & right(agstrHacchuDay,2) & "(" &  weekdayname(weekday(agstrHacchuDay),true) & ")"%></td>
		<td ALIGN="left"><font color="white">部門名</font></td>
		<td ALIGN="left" bgcolor="<% = ORDER_TABLE_FIELD %>"><% = agstrBumonNm %></td>
	</tr>
	</table>
	<!--検索条件-->
	<table WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<%'表示件数%>
	<tr>
		<td width="22%" align="left" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
		</td>
		<td align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selKensu" name="selKensu" style="height:22px; width:50x" onchange="asSetDispCnt(this.value)">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="42">42</option>
				<option value="50">50</option>
				<option value="100">100</option>
			</select><font color="black">件</font>
		</td>
	</tr>
	<%'科目名%>
	<tr>
		<td nowrap bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" height="10px">
			<font color="white">科目指定</font>
		</td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" height="20px" colspan="2">
			<font color="red"><b><% = agstrKamokuNm %></b></font>
		</td>
	</tr>
	<%'発注分類選択%>
	<tr>
		<td nowrap bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" height="10px">
			<font color="white">発注分類</font>
		</td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" height="10px" colspan="2">
			<select name="selHBunrui" style="width:100%;">
			</select>
		</td>
	</tr>
	<%'仕入先%>
	<tr height="22px">
		<td nowrap bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px">
			<font color="white">仕入先</font>
		</td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			<%If CInt(agDispPhase) = G_CON_PHASE_NOUHIN Then%>
			<input type="hidden" name="selShiiresaki" value="<% = agstrShiireDataTbl_Hyoji(1,0) %>"><% = agstrShiireDataTbl_Hyoji(0,0) %>
			<%Else%>
			<select name="selShiiresaki" style="WIDTH: 100%" onchange="csChgSecondListValue(frmKensaku.selHBunrui,this.selectedIndex,xKiteiTbl[this.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);">
				<%If CInt(agDispPhase) = G_CON_PHASE_SYOKUZAI Then%>
				<option selected value="0">選択なし</option>
				<%End If%>
				<%For xIdx = 0 To UBound(agstrShiireDataTbl_Hyoji,2)%>
				<option value="<%= agstrShiireDataTbl_Hyoji(1,xIdx)%>"><%= agstrShiireDataTbl_Hyoji(0,xIdx)%></option>
				<%Next%>
			</select>
			<%End If%>			
		</td>
	</tr>
	<%'食材大分類%>
	<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" height="10px" nowrap>
			<font color="white">食材大分類</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			<select name="selDaibunrui" style="WIDTH: 100%">
			<option selected value="0">選択なし</option>
			<%If agstrDaibunruiDataTbl_Hyoji(1,0) <> "データ無し" Then%>
			<%For xIdx = 0 To UBound(agstrDaibunruiDataTbl_Hyoji, 2)%>
			<option value="<%= agstrDaibunruiDataTbl_Hyoji(1, xIdx) %>"><%= agstrDaibunruiDataTbl_Hyoji(0, xIdx) %></option>
			<%Next%>
			<%End If%>
			</select>
		</td>
	</tr>
	<%'食材名%>
	<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" height="10px" nowrap>
			<font color="white">食材名</font>
		</td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			&nbsp;＊<input type="text" style="width:80%" name="txtSyokuzaiName">＊
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidDispPhase"     value="<%= agDispPhase %>">
	<input type="hidden" name="hidPhase"         value="0">
	<input type="hidden" name="hidSearchPhase"   value="1">
	<input type="hidden" name="hidPageHoukou"    value="0">
	<input type="hidden" name="hidRecNum"        value="0">
	<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
	<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay %>">
	<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd %>">
	<input type="hidden" name="hidKamokuCd" value="<%= aglngKamokuCd %>">
	<input type="hidden" name="hidKamokuNm" value="<%= agstrKamokuNm %>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= agintTenpoHonbuFlg %>">
	<input type="hidden" name="hidChkTime">
	<input type="hidden" name="hidWkTime">
	<input type="hidden" name="hidHJyokyoWkTime" value="<%= Request("hidHJyokyoWkTime")%>">
	<input type="hidden" name="hidIchiranWkTime" value="<%= Request("hidWkTime") %>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= Request("hidZensyuRiyou") %>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji") %>">
	<input type="hidden" name="hidZumiKensaku">
	<input type="hidden" name="hidJkbn"          value="<%= agintAutokbn%>">
	<input type="hidden" name="hidNouhinDay"     value="<%= agstrNouhinDay %>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji") %>">
	<input type="hidden" name="hidHaisoPtn"      value="<%= apstrHaisoCd %>">
	<input type="hidden" name="hidNouhinKbn"     value="<%= apstrNouhinKbn %>">
	<input type="hidden" name="hidBaseDay"       value="<%= apstrDispBaseDay %>">
	<%If Request("hidIchiranTime") = "" Then%>
	<input type="hidden" name="hidIchiranTime"   value="<%= cfSetDatetime()%>">
	<%Else%>
	<input type="hidden" name="hidIchiranTime"   value="<%= Request("hidIchiranTime")%>">
	<%End If%>

<%	'仕入先別発注の時は部門別入力区分を引き継ぐ
	Select Case CInt(agDispPhase)
		Case G_CON_PHASE_SHIIRE,G_CON_PHASE_NOUHIN%>
			<input type="hidden" name="hidBumonInputKbn" value="<%= Request("hidBumonInputKbn")%>">
<%	End Select%>
	
	<input type="hidden" name="hidCON_TEKIYO"    value="<%= agDispOrder(0)%>">
	<input type="hidden" name="hidCON_SYOKUNM"   value="<%= agDispOrder(1)%>">
	<input type="hidden" name="hidCON_MENUSU"    value="<%= agDispOrder(2)%>">
	<input type="hidden" name="hidCON_AUTOSU"    value="<%= agDispOrder(3)%>">
	<input type="hidden" name="hidCON_TANKATANI" value="<%= agDispOrder(4)%>">
	<input type="hidden" name="hidCON_SU"        value="<%= agDispOrder(5)%>">
	<input type="hidden" name="hidCON_SUMISU"    value="<%= agDispOrder(6)%>">
	<input type="hidden" name="hidCON_HACHUTANI" value="<%= agDispOrder(7)%>">
	<input type="hidden" name="hidCON_IRISU"     value="<%= agDispOrder(8)%>">
	<input type="hidden" name="hidCON_NOUHIN"    value="<%= agDispOrder(9)%>">
	<input type="hidden" name="hidCON_HACHUHO"   value="<%= agDispOrder(10)%>">
	<input type="hidden" name="hidCON_ZAIKO"     value="<%= agDispOrder(11)%>">
	<input type="hidden" name="hidCON_HACHUTEN"  value="<%= agDispOrder(12)%>">
	<input type="hidden" name="hidCON_TEIRYO"    value="<%= agDispOrder(13)%>">
	<input type="hidden" name="hidCON_TEKISEI"   value="<%= agDispOrder(14)%>">
	<input type="hidden" name="hidCON_ANZEN"     value="<%= agDispOrder(15)%>">
	<input type="hidden" name="hidCON_HANEIDATE" value="<%= agDispOrder(16)%>">
	<input type="hidden" name="hidCON_TANKA"     value="<%= agDispOrder(17)%>">
	<input type="hidden" name="hidCON_KINGAKU"   value="<%= agDispOrder(18)%>">
	<input type="hidden" name="hidCON_ZENWEEK"   value="<%= agDispOrder(19)%>">
	<input type="hidden" name="hidCON_ZENDATE"   value="<%= agDispOrder(20)%>">
	<input type="hidden" name="hidCON_ZENSU"     value="<%= agDispOrder(21)%>">
	<input type="hidden" name="hidCON_SHIIRENM"  value="<%= agDispOrder(22)%>">
	<input type="hidden" name="hidCON_DAINM"     value="<%= agDispOrder(23)%>">
	<input type="hidden" name="hidCON_SYOKUCD"   value="<%= agDispOrder(24)%>">
</form>
<!--発注状況一覧に戻る-->
<form action="../ghf100/default.asp" method="POST" name="frmHacchujokyo" target="_top">
	<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay%>">
	<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd%>">
	<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd%>">
	<input type="hidden" name="hidHBunruiCd"     value="<%= agstrHBunruiCd%>">
	<input type="hidden" name="hidTenpoHonbuFlg" value="<%= agintTenpoHonbuFlg%>">
	<input type="hidden" name="hidWkTime"        value="<%= Request("hidWkTime")%>">
	<input type="hidden" name="hidZensyuRiyou"   value="<%= Request("hidZensyuRiyou")%>">
	<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji")%>">
	<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji")%>">
	<input type="hidden" name="hidPhase"         value="5">
	<input type="hidden" name="hidHaisoPtn"      value="<%= apstrHaisoCd%>">
	<input type="hidden" name="hidNouhinKbn"     value="<%= apstrNouhinKbn%>">
	<input type="hidden" name="hidBaseDay"       value="<%= apstrDispBaseDay%>">
	<input type="hidden" name="hidKamoku"        value="<%= aglngKamokuCd%>">
	<input type="hidden" name="hidBumonInputKbn" value="<%= Request("hidBumonInputKbn")%>">
</form>

</body>
</html>
<%
End Sub
%>
