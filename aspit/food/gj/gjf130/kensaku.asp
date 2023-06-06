<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : 2004/01/15 Ver 001 版数を001とする  by toho大森
'*              : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/calender.js"></script>
<title>出荷単価一括変更</title>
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
	Const COL1_WIDTH = "70px"
	Const COL2_WIDTH = "235px"
	Const COL3_WIDTH = "75px"

	'グローバル変数定義
	Dim agstrKigyoData()		'企業用配列（企業CD,企業略称）

	Call Main

Sub Main()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/02/13 Ver 001 版数を001とする  by 山本
'*              : 2006/09/21 Ver 6.9.21 検索機能見直し、押下制御追加、文言修正  by T.Yoshimura
'************************************************************************
	Dim xSql
	Dim xRecCont
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	
	'相手先企業取得
	xSql = "SELECT"
	xSql = xSql & "  M_企業.企業CD"
	xSql = xSql & ", M_企業.企業略称"
	xSql = xSql & " FROM"
	xSql = xSql & "  M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "  M_企業仕入先"
	xSql = xSql & " ON"
	xSql = xSql & "  M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE"
	xSql = xSql & "  M_企業仕入先.仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & " ORDER BY"
	xSql = xSql & "  M_企業.企業CD"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xRecCont,agstrKigyoData,True)
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Sub
		Case SQL_NG
			Call csOutputLogTxt(err.number, "Main(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(99)
			Exit Sub
	End Select
	
	'検索ウィンドウ用JavaScript生成
	Call csOpenKigyoSubWin 
	
	'画面出力
	Call asCreate_HTML
	
End Sub


Sub asCreate_HTML()
'************************************************************************
'*  関数名      : asCreate_HTML()
'*  機能概要    : 画面表示HTML
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/02/14 Ver 001 版数を001とする  by toho大森
'*              : 2011/04/28 Rev 11.04.20 ｶﾚﾝﾀﾞ-機能と虫眼鏡の追加 BY 江﨑
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.6.5   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************
	Dim xIdx	'一時INDEX
	Dim xInitDispCnt
	
	xInitDispCnt = Trim(CStr(Request("DefaultKensu")))
	If xInitDispCnt = "" Then
		xInitDispCnt = "10"
	End If
	
	Call csSetCookie
	Call csGetCookie
%>
<script language="javascript">
<!--
//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.selSyukkabi_Year", _
					"document.frmSearch.selSyukkabi_Month", _
					"document.frmSearch.selSyukkabi_Day","idYoubi" %>
	return true;
}
var subWin;
//サブウィンドウ表示
function csOpenGyoSyokuSubWin2(apintSiireCd,apstrProc,apstrDate){
	var url
	var option
		
	url = '../../subwin/gyosya_syokuzai2/syokuzai_serch.asp?cgintSiireCd=' 
	+ apintSiireCd + '&cgstrProc=' + apstrProc + '&cgstrDate=' + apstrDate;
		
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
				
	subWin = window.open(url,'subWindow',option)
}
//サブウィンドウから食材名表示
function afSyokuzaiNmSet(aplngCode,aplngNM)
{
	parent.fraKensaku.document.frmSearch.hidShokuzaiCd.value = aplngCode;
	parent.fraKensaku.document.frmSearch.hidShokuzaiNm.value = aplngNM;
	parent.fraKensaku.fntShokuzai.innerText	= aplngNM;
	
	return true;
}

// 対象選択
function afChangeTaisyou(apTaisyou)
{
	if (apTaisyou == 0) {
		// 相場品一覧 選択
		frmSearch.hidTaisyou.value=0;
		afSyokuzaiNmClr();
		frmSearch.btnSearchShokuzai.disabled=true;
	} else {
		// 商品指定 選択
		frmSearch.hidTaisyou.value=1;
		frmSearch.btnSearchShokuzai.disabled=false;
	}
}

//サブウィンドウからセットした食材データをクリア
function afSyokuzaiNmClr()
{
	parent.fraKensaku.document.frmSearch.hidShokuzaiCd.value = '';
	parent.fraKensaku.document.frmSearch.hidShokuzaiNm.value = '';
	parent.fraKensaku.fntShokuzai.innerText	= '';
	
	return true;
}


// 表示件数の規定値設定処理
function afSetDefaultKensu()
{
	var apintKensu = frmSearch.selKensu[frmSearch.selKensu.selectedIndex].value;
	csSetCookie("DefaultKensu",apintKensu);
	return apintKensu;
}

// 入力リセットボタン押下処理
function afReset()
{
	if (subWin != undefined) { subWin.close(); }
	frmSearch.reset();
	afChangeTaisyou(0);
	afGetYoubiFrom();
}

// 初期化処理
function afInitialize()
{
	afGetYoubiFrom();
}
-->
</script>
<body onload="afInitialize()">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:120%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:300px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>
<div id="divMeisai" style="z-index:1;">

	<table width="100%" height="100%">
	<tr>
		<td align="center">
			<form action="javascript:void(0);" method="POST" name="frmSearch" target="_self">
				<table width="<% = TABLE_WIDTH %>" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = REFER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = REFER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
						<font color="white">表示件数</font>
					</td>
					<td ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>">
						<select size="1" name="selKensu" style="HEIGHT:22px; WIDTH:50px">
							<%For xIdx = 5 To 25 Step 5%>
							<option value="<%= xIdx%>" <%If xInitDispCnt = CStr(xIdx) Then Response.Write("selected") End If%>><%= xIdx%></option>
							<%Next%>
						</select>件
					</td>
					<td WIDTH="<% = COL3_WIDTH %>" ALIGN="center" BGCOLOR="<% = REFER_TABLE_FIELD %>" >
						<INPUT type="button" value="入力リセット" style = "Width:75px" name="btnReset" onclick="afReset();">
					</td>
				</tr>
				<tr>
					<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFFER_TABLE_TITLE_SEARCH %>" nowrap onclick="csOpenKigyoSubWin('frmSearch.selKigyo');" style="cursor:pointer;">
						<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
						<tr>
							<td align="left">
								<font color="white">企業名</font>
							</td align="right">
							<td align="right">
								<img src="../images/megane.gif" alt="企業検索" width="17px" height="17px">
							</td>
							<td width="10px"></td>
						</tr>
						</table>
					</td>
					<td colspan="2" ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>">
						<select size="1" id="KigyoList" name="selKigyo" style="HEIGHT:22px; WIDTH:100%">
							<%
							For xIdx=0 To UBound(agstrKigyoData,2)
								Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
								Response.Write "<option value=""" & agstrKigyoData(0,xIdx) & """>" & agstrKigyoData(1,xIdx) & "</option>" & vbCRLF
							Next
							%>
						</select>
					</td>
				</tr>
				<tr>
					<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
						<font color="white">納品日</font>
					</td>
					<td colspan="2" HEIGHT="26px" align="left" BGCOLOR="<% = REFER_TABLE_FIELD %>" NOWRAP>
						<%
						'納品日セット
						Call asSetNouhin
						%>
					</td>
				</tr>
				<tr>
					<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
						<font color="white">対象</font>
					</td>
					<td colspan="2" ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>" NOWRAP>
						<input type="radio" name="rdoItem" value="0" onclick="afChangeTaisyou(0)" checked>相場品一覧
						<input type="radio" name="rdoItem" value="1" onclick="afChangeTaisyou(1)">商品指定
						<input type="hidden" name="hidTaisyou" value="0">
					</td>
				</tr>
				<tr>
					<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
						<font color="white">食材名</font>
					</td>
					<td ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>">
						<font id="fntShokuzai" style="WIDTH: 177px"></font>
					</td>
					<td WIDTH="<% = COL3_WIDTH %>" ALIGN="center" BGCOLOR="<% = REFER_TABLE_FIELD %>">
						<input type="button" disabled name="btnSearchShokuzai" value="食材検索" style="width:75px"
						 onclick="csOpenGyoSyokuSubWin2(frmSearch.selKigyo.value,
						 	'parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm)',document.frmSearch.selSyukkabi_Year.value + document.frmSearch.selSyukkabi_Month.value + document.frmSearch.selSyukkabi_Day.value,0);">
					</td>
				</tr>
				</table>	
				<input type="hidden" name="hidKigyoCd" value="<%=Session("wk_ComCD")%>">
				<input type="hidden" name="hidTenpoCd" value="<%=Session("wk_BrcCD")%>">
				<input type="hidden" name="hidShokuzaiCd">
				<input type="hidden" name="hidShokuzaiNm">
			</form>
		</td>
	</tr>
	</table>
</body>
</html>
<%
end sub


Sub asSetNouhin()
'************************************************************************
'*  関数名      : asSetNouhin()
'*  版数        : 001
'*  機能概要    : 検索条件部の納品日データセット
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/01/15 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xIdx				'一時INDEX

Dim apstrYear_First		'年始め
Dim apstrYear_Last		'年終わり
Dim apstrYear_Now       '現在の年
Dim apstrMonth_Now      '現在の月
Dim apstrDay_Now        '現在の日
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
    apstrYear_Now = DatePart("yyyy",now)
    apstrMonth_Now = DatePart("m",now)
    apstrDay_Now = DatePart("d",now)

%>				<!--年セット-->
				<select size="1" id="Hattyubi_Year" name="selSyukkabi_Year" style="HEIGHT: 22px; WIDTH: 55px"
				 onchange="afGetYoubiFrom();">
<%
	For xIdx=apstrYear_First To apstrYear_Last
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If CStr(xIdx) = CStr(apstrYear_Now) Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select><label>年</label>
				<!--月セット-->
				<select size="1" id="Hattyubi_Month" name="selSyukkabi_Month" style="HEIGHT: 22px; WIDTH: 40px"
				 onchange="afGetYoubiFrom();">
<%
	For xIdx=1 To 12
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If CStr(xIdx) = CStr(apstrMonth_Now) Then
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select><label>月</label>
				<!--日セット-->
				<select size="1" id="Hattyubi_Day" name="selSyukkabi_Day" style="HEIGHT: 22px; WIDTH: 40px"
				 onchange="afGetYoubiFrom();">
<%
	For xIdx=1 To 31
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If CStr(xIdx) = CStr(apstrDay_Now) Then
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select><label>日</label>
				<!--<font id="idYoubi"></font>-->
				<font id="idYoubi"></font>&nbsp;
				<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
				 onclick="csSetCalender('Hattyubi_Year','Hattyubi_Month','Hattyubi_Day','納品日',null,afGetYoubiFrom,'<%=Clng(apstrYear_First)%>','<%=Clng(apstrYear_Last)%>');">

<%
end sub


Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : pErr:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/01/15 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xMsg
	If pErr=1 Then
		xMsg = "取引企業の設定情報がありません</br>この機能は使用できません"
	Else
		xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End If
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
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
