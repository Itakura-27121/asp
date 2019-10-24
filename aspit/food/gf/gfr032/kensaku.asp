<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　	: kensaku.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	: ｻﾞｰ機能
'*  更新履歴　　	: 2010/03/24 Ver 001 版数を001とする by oisi
'*                  : 2010/08/25 Rev 10.8.25 金額表示区分追加 by 樋野
'*  　　　　　　　　: 2011/04/25 Rev 11.4.25 金額赤字表示機能・ｶﾚﾝﾀﾞｰを追加 by 神田
'*					: Rev 12.12.21 検索条件項目追加（交通費、ｶｳﾝﾄ金額表示） by 高木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	<%csChkDate "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day"%>	 
	var xDate;
	//システム月以後はエラー
	xDate = document.frmKensaku.Taisho_Year.value + '/' + document.frmKensaku.Taisho_Month.value + '/' + document.frmKensaku.Taisho_Day.value;
	if (document.frmKensaku.hidDay.value<xDate){
		alert("未来日付は指定できません");
		return false;
	}

	//ﾗｼﾞｵﾎﾞﾀﾝ再設定(交通費/ｶｳﾝﾄ金額)
	if (document.frmKensaku.rdoKoutuuhi){
		if (document.frmKensaku.rdoKoutuuhi(0).checked == true){
			document.frmKensaku.hidKoutuuhi.value = 0;
		}else{
			document.frmKensaku.hidKoutuuhi.value = 1;
		}
	}else{
		document.frmKensaku.hidKoutuuhi.value = 1;
	}
	if (document.frmKensaku.rdoCountMoney){
		if (document.frmKensaku.rdoCountMoney(0).checked == true){
			document.frmKensaku.hidCountMoney.value = 0;
		}else{
			document.frmKensaku.hidCountMoney.value = 1;
		}
	}else{
		document.frmKensaku.hidCountMoney.value = 1;
	}

	return true;
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year", _
					"document.frmKensaku.Taisho_Month", _
					"document.frmKensaku.Taisho_Day","Youbi" %>
	return true;
}

// 検索条件ラジオボタン選択値設定
function asSetBetu(apValue)
{
	document.frmKensaku.hidBetu.value = apValue;
}

// 経費表示区分ラジオボタン選択値設定
function asSetKeihiHyoujiKbn(apValue)
{
	document.frmKensaku.hidKeihiHyoujiKbn.value = apValue;
}

// 人件費表示区分ラジオボタン選択値設定
function asSetJinkenhiHoujiKbn(apValue)
{
	document.frmKensaku.hidJinkenhiHyoujiKbn.value = apValue;
}

// 金額表示区分ラジオボタン選択値設定
function asSetKingakuKbn(apValue)
{
	document.frmKensaku.hidKingakuKbn.value = apValue;
}

//交通費ラジオボタン選択値設定
function asSetKoutuuhi(vValue)
{
	document.frmKensaku.hidKoutuuhi.value = vValue;
}

//ｶｳﾝﾄ金額ラジオボタン選択値設定
function asSetCountMoney(vValue)
{
	document.frmKensaku.hidCountMoney.value = vValue;
}

// クッキーに値を保存
function asSetCookie()
{
	csSetCookie("DefaultBetu", document.frmKensaku.hidBetu.value);
	csSetCookie("DefaultKeihiHyoujiKbn", document.frmKensaku.hidKeihiHyoujiKbn.value);
	csSetCookie("DefaultJinkenhiHyoujiKbn", document.frmKensaku.hidJinkenhiHyoujiKbn.value);
	csSetCookie("DefaultKingakuKbn",document.frmKensaku.hidKingakuKbn.value);
	csSetCookie("DefaultKoutuuhi", document.frmKensaku.hidKoutuuhi.value);
	csSetCookie("DefaultCountMoney", document.frmKensaku.hidCountMoney.value);
}

// クッキー値を取得
function asGetCookie()
{
	// 検索条件
	if(csGetCookie("DefaultBetu") == 1) {
		document.frmKensaku.rdoBetu.value = 1;
		document.frmKensaku.hidBetu.value = 1;
		document.frmKensaku.rdoBetu(1).checked = true;
	}
	else {
		document.frmKensaku.rdoBetu.value = 0;
		document.frmKensaku.hidBetu.value = 0;
		document.frmKensaku.rdoBetu(0).checked = true;
	}
	// 経費表示区分
	if(csGetCookie("DefaultKeihiHyoujiKbn") == 1) {
		document.frmKensaku.rdoKeihiHyoujiKbn.value = 1;
		document.frmKensaku.hidKeihiHyoujiKbn.value = 1;
		document.frmKensaku.rdoKeihiHyoujiKbn(1).checked = true;
	}
	else {
		document.frmKensaku.rdoKeihiHyoujiKbn.value = 0;
		document.frmKensaku.hidKeihiHyoujiKbn.value = 0;
		document.frmKensaku.rdoKeihiHyoujiKbn(0).checked = true;
	}
	// 人件費表示区分
	if(csGetCookie("DefaultJinkenhiHyoujiKbn") == 1) {
		document.frmKensaku.rdoJinkenhiHyoujiKbn.value = 1;
		document.frmKensaku.hidJinkenhiHyoujiKbn.value = 1;
		document.frmKensaku.rdoJinkenhiHyoujiKbn(1).checked = true;
	}
	else {
		document.frmKensaku.rdoJinkenhiHyoujiKbn.value = 0;
		document.frmKensaku.hidJinkenhiHyoujiKbn.value = 0;
		document.frmKensaku.rdoJinkenhiHyoujiKbn(0).checked = true;
	}
	// 金額表示区分
	if (document.frmKensaku.rdoKingakuKbn){
		document.frmKensaku.rdoKingakuKbn.value = csGetCookie("DefaultKingakuKbn");
		document.frmKensaku.hidKingakuKbn.value = csGetCookie("DefaultKingakuKbn");
		if(document.frmKensaku.rdoKingakuKbn.value == 1) {
			document.frmKensaku.rdoKingakuKbn(1).checked = true;
		} else {
			document.frmKensaku.rdoKingakuKbn(0).checked = true;
		}
	}
	// 交通費
	if (document.frmKensaku.rdoKoutuuhi){
		document.frmKensaku.rdoKoutuuhi.value = csGetCookie("DefaultKoutuuhi");
		document.frmKensaku.hidKoutuuhi.value = csGetCookie("DefaultKoutuuhi");
		if(document.frmKensaku.rdoKoutuuhi.value == 1) {
			document.frmKensaku.rdoKoutuuhi(1).checked = true;
		} else {
			document.frmKensaku.rdoKoutuuhi(0).checked = true;
		}
	}
	// ｶｳﾝﾄ金額
	if (document.frmKensaku.rdoCountMoney){
		document.frmKensaku.rdoCountMoney.value = csGetCookie("DefaultCountMoney");
		document.frmKensaku.hidCountMoney.value = csGetCookie("DefaultCountMoney");
		if(document.frmKensaku.rdoCountMoney.value == 1) {
			document.frmKensaku.rdoCountMoney(1).checked = true;
		} else {
			document.frmKensaku.rdoCountMoney(0).checked = true;
		}
	}
}

//ﾌﾚｰﾑ高さを設定
function asSetFrameRow(vFlg){

	if (vFlg == 0){
		parent.document.getElementById("fraParent").rows = "210px,*";
	}else{
		parent.document.getElementById("fraParent").rows = "190px,*";
	}
}

//ｶﾚﾝﾀﾞｰｸﾛｰｽﾞ時処理
function asSetCloseCal(){
	asSetFrameRow(0);
}

//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apstrSessionID				'セッションID

Dim apstrDefYear			    '初期表示年度
Dim apstrDefMonth			    '初期表示年月度
Dim apstrDefDay				    '初期表示年月日
Dim apstrKitenbi			    '基点日

Dim apintError					'エラー処理コード
Dim apstrSysDate				'システム日付
Dim i							'カウンタ
Dim apintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim apstrSql					'SQL文

Dim apstrKigyoData()		    '企業検索結果データ
Dim aplngKigyoCnt			    '企業検索データ総数
Dim apstrKigyoResult		    '検索結果フラグ
Dim aglngKHKbnFlg				'金額表示区分フラグ

	Call csGetCookie
	Call csSetCookie

	Call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'*            : 2010/08/25 Rev 10.8.25 金額表示区分追加 by 樋野
'************************************************************************
	
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd   = Session("wk_BrcCD")
	apstrSessionID = session.SessionID
	apstrSysDate   = Left(cfSetDatetime(),10)   'ｼｽﾃﾑ日付
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke = False) Then
		Call asErrorHTML(apintError)
		Exit Sub
	End If
	
	'店舗区分の取得
	if Not(afGetTenpoKbn) then
		call asErrorHTML
		exit sub
	end if
	
	'企業ﾏｽﾀの取得
	if Not(afGetKigyo) then
		call asErrorHTML
		exit sub
	end if

	'金額表示区分の表示フラグを取得
	If (afGetKinKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempData()
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
On Error Resume Next
	
	afGetHiduke = False
	
	'企業データを取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngLogonKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gfr032")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintError = 1
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempData(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempData(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempData(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempData(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xarrTempData(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(apstrSysDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrKitenbi, xTemp)
	
	'初期表示年月日を算出
	apstrDefDay = Format(DateAdd("d", (-1 * xintDefDay), apstrSysDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(apstrDefDay, xstrKessanD, xintGetudoFlg, apstrDefMonth)
	'初期表示年度を算出
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'正常終了
	afGetHiduke = True
End Function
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
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'*            : Rev 12.12.19 ウインズ独自の処理を削除（交通費、ｶｳﾝﾄ金額表示） by 高木
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apintDay

	'年始め、終わりセット
	apintYear_First = DatePart("yyyy",dateadd("yyyy",-2,apstrSysDate))
	apintYear_Last = left(apstrSysDate,4)

	apintYear  = cint(DatePart("yyyy",apstrSysDate))
	apintMonth = cint(DatePart("m",apstrSysDate))
	apintDay = cint(DatePart("d",apstrSysDate))
%>

<!--HTML本文開始-->
<body onload="asGetCookie();frmKensaku.Taisho_Year.focus();" style="margin:0px; padding:0px;">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white; width:300px;">
</div>

<div id="divMeisai">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件-->
	<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0">
	<tr><td align="center" valign="middle">
	
	<table ALIGN="center" WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">対象年月日</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>">
			<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td width="210px" align="left">
					<!--年-->
					<select size="1" name="Taisho_Year" id="idYear" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetYoubi();">
					<%
					for aplngIdx = apintYear_First to  apintYear_Last
						if (aplngIdx = apintYear) then	'システム年か？%>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if			
					next 
					%>
					</select>年
					<!--月-->
					<select size="1" name="Taisho_Month" id="idMonth" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubi();">
					<%
					for aplngIdx = 1 to  12
		
						if (aplngIdx = apintMonth) then	'システム月か？%>
							<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
						end if
					next 
					%>
					</select>月
					<!--日-->
					<select size="1" name="Taisho_Day" id="idDay" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubi();">
					<%
					for aplngIdx = 1 to  31
		
						if (aplngIdx = apintDay) then	'システム日か？%>
							<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
						end if
					next 
					%>
					</select>日
					<font id="Youbi"></font>
				</td>
				<td width="*" align="right">
					<img src="../images/calender.gif" align="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14"
					 onclick="asSetFrameRow(1);
							  csSetCalender('idYear','idMonth','idDay','対象年月日',null,afGetYoubi,'<%=Clng(apintYear_First)%>','<%=Clng(apintYear_Last)%>');
							  csSetCloseCalender(asSetCloseCal);">&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<!-- 企業名R -->
	<tr>
	    <td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
	        <font color="white">企業名(E)</font>
	    </td>
	    <td colspan="4" nowrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>">
	        <select size="1" id="KigyoCdList" name="selKigyoList" style="HEIHT:20px; WIDTH:100%" align="left">
	            <%Call csMakeList(apstrKigyoData, 0, 1, null, False, aplngKigyoCnt)%>
	        </select>
	    </td>
	</tr>
	<!-- 検索条件 -->
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoBetu" onclick="asSetBetu(0);">業態別
			<input type="radio" value="1" name="rdoBetu" onclick="asSetBetu(1);">地区別	
		</td>
	</tr>
	<!-- 経費表示区分 -->
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">経費表示区分</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoKeihiHyoujiKbn" onclick="asSetKeihiHyoujiKbn(0);">予算
			<input type="radio" value="1" name="rdoKeihiHyoujiKbn" onclick="asSetKeihiHyoujiKbn(1);">実績
		</td>
	</tr>
	<!-- 人件費表示区分 -->
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">人件費表示区分</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoJinkenhiHyoujiKbn" onclick="asSetJinkenhiHoujiKbn(0);">勤怠
			<input type="radio" value="1" name="rdoJinkenhiHyoujiKbn" onclick="asSetJinkenhiHoujiKbn(1);">経費
		</td>
	</tr>
	<%If (aglngKHKbnFlg = 1)  Then%>
		<tr>
			<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
				<font color="white">金額表示区分</font>
			</td>
			<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
				<input type="radio" name="rdoKingakuKbn" value="0" onclick="asSetKingakuKbn(0)">本部仕入金額
				<input type="radio" name="rdoKingakuKbn" value="1" onclick="asSetKingakuKbn(1)">店舗仕入金額
			</td>
		</tr>
		<input type="hidden" name="hidKingakuKbn">
	<%Else%>
		<input type="hidden" name="hidKingakuKbn" value="0">
	<%End If%>
	<!-- 交通費 -->
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">交通費表示</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" name="rdoKoutuuhi" value="0" onclick="asSetKoutuuhi(0);" checked>人件費に含む
			<input type="radio" name="rdoKoutuuhi" value="1" onclick="asSetKoutuuhi(1);">表示しない
		</td>
	</tr>
	<!-- ｶｳﾝﾄ金額 -->
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">ｶｳﾝﾄ金額</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" name="rdoCountMoney" value="0" onclick="asSetCountMoney(0);" checked>人件費に含む
			<input type="radio" name="rdoCountMoney" value="1" onclick="asSetCountMoney(1);">表示しない
		</td>
	</tr>
	<%'default値は人件費に含む(value=0)  ※実行時に値は設定し直す%>
	<input type="hidden" name="hidKoutuuhi" value="0">
	<input type="hidden" name="hidCountMoney" value="0">

		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aplngKigyoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = apstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = apintTenpoKbn %>">
		<input type="hidden" name="hidDay" value="<%=apstrSysDate%>"> 
		<input type="hidden" name="hidBetu">
		<input type="hidden" name="hidKeihiHyoujiKbn">
		<input type="hidden" name="hidJinkenhiHyoujiKbn">
	</table>
	
	</td></tr>
	</table>

</form>
</div>

</body>
<script language="javascript">
<!--
	afGetYoubi();
-->
</script>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gfr030/error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************
	Dim agstrSql
	
	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 "
	agstrSql = agstrSql & " FROM M_店舗 "
	agstrSql = agstrSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	agstrSql = agstrSql & " AND	  M_店舗.店舗CD = " & aplngTenpoCd
			 
	select case cfGetSearchData(agstrSql,apintTenpoKbn,True)
	case SQL_NG
	'DBエラー時処理
		apintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gfr030")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		apintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考		: FCｼﾞｰ企業を検索
'*  更新履歴	: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoE(aplngKigyoCd, 0, apintTenpoKbn, aplngKigyoCnt, apstrKigyoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gfr032")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
	End Select
	
	'正常終了
	afGetKigyo = True
End Function
%>

<%
Function afGetKinKbn()
'************************************************************************
'*  関数名　　: Function afGetKinKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分の表示フラグを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/25 Ver 001 新規作成　by 樋野
'************************************************************************
	Dim xSql
	Dim xstrTemp

	afGetKinKbn = False

	aglngKHKbnFlg = 0
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & ",FC区分 "
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & "   AND FC区分 = 1"
	'SQL実行
	Select Case cfGetSearchData(xSql, xstrTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKinKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gfr022")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			aglngKHKbnFlg = 0
		Case SQL_SUCCESS
			aglngKHKbnFlg = 1
	End Select
	
	'正常終了
	afGetKinKbn = True

End Function
%>