<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/10/23 Ver 001 版数を001とする  by 高松
'*				    : 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

Dim agstrSysDate				'ｼｽﾃﾑ日付
'Dim agstrDateN_F				'対象期間FROM
'Dim agstrDateN_T				'対象期間TO

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintIndex					'ｶｳﾝﾀ
DIm agintNendoFlg				'年度フラグ
Dim agintGetudoFlg				'月度フラグ
Dim agstrNendo					'年度
Dim agstrGetudo					'月度

Dim agintKBN					'店舗区分
Dim agstrTenpoTbl()				'店舗保存配列
Dim agstrTenpoCnt				'店舗保存配列・件数

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>

</head>

<%
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrNendo	
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	agintNendoFlg = apstrData(2,0)
	agintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	agstrKessanM = right("00" & clng(apstrData(0,0)),2)
	agstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

'	'年度を検索
'	agstrNendo= cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	agstrNendo = left(agstrGetudo,4)
	
'	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
	
	afGetHiduke = true

End function
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	aglngTenpoCd = Session("wk_BrcCD")

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintKBN,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	apstrSql = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 店舗区分=0"
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql & _
				   " AND 店舗CD=" & aglngTenpoCd
	end if

	apstrSql = apstrSql & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoCnt,agstrTenpoTbl,True)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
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
'*  更新履歴　: 2001/10/23 Ver 001 版数を001とする  by 高松
'************************************************************************
dim apintIdx
%>
	<!--HTML本文開始-->
	<body>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="405px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">対象年度</font></td>
		<td WIDTH="220px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<select size='1' name='selYear' style='HEIGHT: 20px; WIDTH: 55px'>
				<%for apintIdx = cint(agstrNendo) to cint(agstrNendo) + 1%>
				<option value='<% = apintIdx %>'><%=apintIdx%></option>
				<%next%>
			</select>年度</td>
		<td WIDTH="90px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>" nowrap>
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();">
		</td>
	</tr>
	<tr>
		<td WIDTH="60px" bgcolor="<%=SELL_TABLE_TITLE%>" nowrap>
			<font color="white">検索条件</font></td>
		<td WIDTH="*" bgcolor="<%=SELL_TABLE_FIELD%>" colspan="2">
			<input type="radio" value="1" name="rdoJyoken" onclick="afchangeJyoken(1);" checked>売上金額
			<input type="radio" value="2" name="rdoJyoken" onclick="afchangeJyoken(2);">客　数
		</td>
    </tr>
    <%if agintKBN = "1" then%>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗</font></td>
		<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<select size="1" name="selTenpo" style="HEIGHT:20px; WIDTH:220px">
				<%for apintIdx =0 to ubound(agstrTenpoTbl,2)%>
					<option value="<%=agstrTenpoTbl(0,apintIdx)%>"><%=agstrTenpoTbl(1,apintIdx)%></option>
				<%next%>
			</select>
		</td>
	</tr>
	<%end if%>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">年間予算</font></td>
		<td WIDTH="*" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="2">
			<table ALIGN="left" WIDTH="290px" BORDER="0" CELLSPACING="0" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td align="left" WIDTH="90px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2">
					<input type="text" name="txtNenYosan" maxlength=11 style="width:90px;height:20px;text-align:right" AUTOCOMPLETE="OFF" value="<%=0%>"
						onblur="afchkNenYosan();" onfocus="this.focus();"></td>
				<td align="right" WIDTH="15px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2">　</td>
				<td align="left" WIDTH="120px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap rowspan="2"><font color="red">年間予算との差</font></td>
				<td align="left" WIDTH="*" HEIGHT="10px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<font id="idNenYosanhi">(&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;0)</font>
				</td>
			</tr>
			<tr>
				<td align="left" WIDTH="*" HEIGHT="10px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<font id="idNenYosanRitu">(&nbsp;&nbsp;&nbsp;0.0%)</font>
				</td>
			</tr>
			</table>
		</td>
    </tr>
	</table>
		<br>
		<center><u><font id="idYosanTani" color="red">金額はすべて千円単位の扱いとなります。</font></u></center>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidintKBN" value="<% = agintKBN %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidSumZenYosan" value="0">
		<input type="hidden" name="hidSumTouYosan" value="0">
		<input type="hidden" name="hidSumNebikiYosan" value="0">
		<input type="hidden" name="hidNenYosan" value="0">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidProcId" value="<% =SESSION("PROCID") %>">
	</form>
	<%call asEditJAVA%>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
%>
<script Language="JavaScript">
<!--

//検索画面に金額の単位を表示
function afchangeJyoken(apFlg){
var xStr;
	if (apFlg==1){
		xStr = "金額はすべて千円単位の扱いとなります。";
	}else{
		xStr = "";
	}
	idYosanTani.innerText = xStr;
}

//年間予算予算のチェック処理
function afchkNenYosan(){
var xYosan;                          //年間予算
var xYosanhi;                        //予算比
var xIdx;                            //添字
var xWkData;                         //ＷＫ領域
var xLen;                            //Ｌｅｎｇｔｈ
var xStr;                            //文字格納領域
	
	//当年予算のチェック処理
	if (frmKensaku.txtNenYosan.value == ''){frmKensaku.txtNenYosan.value = 0;}
	xYosan = frmKensaku.txtNenYosan.value;
	if (csFuncToHankaku(document.frmKensaku.txtNenYosan)==false){return false;}
	frmKensaku.txtNenYosan.value = cfChgStrToNum(frmKensaku.txtNenYosan.value);
	if (frmKensaku.txtNenYosan.value == 'null'){frmKensaku.txtNenYosan.value = xYosan;alert("正しい値を入力して下さい");frmKensaku.txtNenYosan.focus();return false;}
	if (frmKensaku.txtNenYosan.value>999999999){alert("９桁以上の入力はできません");frmKensaku.txtNenYosan.focus();return false;}
	if (csFuncIsBlank(document.frmKensaku.txtNenYosan,"年間予算")==false){return false;}
	if (csFuncIsNumeric2(document.frmKensaku.txtNenYosan,9,0)==false){return false;}
	if (frmKensaku.txtNenYosan.value<0){alert("０以上を入力して下さい");frmKensaku.txtNenYosan.focus();return false;}
	
	//当年予算合計との差・率
	xWkData = "(";
	xStr = cfChgNumToStr(Number(cfChgStrToNum(frmKensaku.hidSumTouYosan.value)) - Number(frmKensaku.txtNenYosan.value),1);
	xLen = 12- Number(xStr.length);
	for (xIdx = 1; xIdx<=xLen; xIdx++){
		xWkData = xWkData + " ";
	}
	xWkData = xWkData + cfChgNumToStr(Number(cfChgStrToNum(frmKensaku.hidSumTouYosan.value)) - Number(frmKensaku.txtNenYosan.value),1);
	xWkData = xWkData + ")";
	idNenYosanhi.innerText = xWkData;
	if (frmKensaku.txtNenYosan.value == 0){
		xWkData = "(   0.0%)"
	}else{
		xWkData = "("
		xStr = cfFmtPoint(String(Number(Math.round(Number(cfChgStrToNum(frmKensaku.hidSumTouYosan.value)) / Number(frmKensaku.txtNenYosan.value) * 100 * 10)) / 10),1)
		xStr =  String(xStr);
		xLen = 6 - Number(xStr.length);
		for (xIdx = 1; xIdx<=xLen; xIdx++){
			xWkData = xWkData + " ";
		}
		xWkData = xWkData + xStr;
		xWkData = xWkData + "%)";
	}
	idNenYosanRitu.innerText = xWkData;
	
	//当年予算の編集
	cfFormatNumber(frmKensaku.txtNenYosan,9,0,1,false);
}

<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

//-->
</script>
<%
End Sub
%>

