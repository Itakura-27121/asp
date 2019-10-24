<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/11/06 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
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
Dim agstrGyotaiTbl()			'店舗保存配列
Dim agstrGyotaiCnt				'店舗保存配列・件数

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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
'*  更新履歴　: 2001/11/06 Ver 001 版数を001とする  by 中本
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

	'検索条件の業態ﾃﾞｰﾀ取得
	if (afGetGyotai=false) then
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
'*  更新履歴　: 2001/11/06 Ver 001 版数を001とする  by 中本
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
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/06 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetGyotai = false
	
	'業態ﾏｽﾀからﾃﾞｰﾀ取得
	apstrSql = " SELECT 業態CD,業態名称" & _
			   " FROM M_業態" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " ORDER BY 業態CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrGyotaiCnt,agstrGyotaiTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select

	afGetGyotai = true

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
'*  更新履歴　: 2001/11/06 Ver 001 版数を001とする  by 中本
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
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">業態</font></td>
		<td width="*" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<select size="1" name="selGyotai" style="HEIGHT:20px; WIDTH:220px">
				<%for apintIdx =0 to ubound(agstrGyotaiTbl,2)%>
					<option value="<%=agstrGyotaiTbl(0,apintIdx)%>"><%=agstrGyotaiTbl(1,apintIdx)%></option>
				<%next%>
			</select>
		</td>
	</tr>
	</table>
		<br>
		<center><u><font id="idYosanTani" color="red">金額はすべて千円単位の扱いとなります。</font></u></center>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidintKBN" value="<% = agintKBN %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidPhase" value="0">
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
'*  更新履歴　: 2001/11/06 Ver 001 版数を001とする  by 中本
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
'*  更新履歴　: 2001/11/06 Ver 1.0.0 版数を001とする  by 中本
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

//-->
</script>
<%
End Sub
%>

