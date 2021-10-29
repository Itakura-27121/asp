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
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索条件を表示
'*  備考            :
'*  更新履歴        : 2009/02/24 Ver 001 版数を001とする  by 片平
'*                  : 2011/04/12 Rev 11.4.12 CK在庫管理対応 by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<title>食材別出荷入力</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
	
//企業選択確認
function asKigyoChk()
{
	if (document.frmSearch.selKigyo.value=="") {
		alert("選択された営業所で表示できる食材はありません");
		return false;
	}
	return true;
}

-->
</script>
<%'企業検索SubWindowOpen
'Call csOpenKigyoSubWin3()%>
</head>

<%
'グローバル定数定義
Const TABLE_WIDTH = "550px"
Const COL1_WIDTH = "60px"
Const COL2_WIDTH = "255px"
Const COL3_WIDTH = "75px"

'グローバル変数定義
Dim agstrKigyoData()					'企業用配列（企業CD,企業略称）

Dim agintKigyoCd						'企業コード
Dim agintEigyosyoCd						'営業所コード

Dim agstrEigyoDataTbl()					'営業所保存配列
Dim agintEigyoDataCnt					'営業所保存配列・件数
Dim agblnEigyoResultFlg					'営業検索結果フラグ
Dim agstrHaisoGroupDataTbl()			'配送ﾙｰﾄｸﾞﾙｰﾌﾟ保存配列
Dim agintHaisoGroupDataCnt				'配送ﾙｰﾄｸﾞﾙｰﾌﾟ保存配列・件数
Dim agblnHaisoGResultFlg				'配送ﾙｰﾄｸﾞﾙｰﾌﾟ検索結果フラグ
Dim agstrHaisoRouteDataTbl()			'配送ﾙｰﾄ保存配列
Dim agintHaisoRouteDataCnt				'配送ﾙｰﾄ保存配列・件数
Dim agblnHaisoRResultFlg				'配送ﾙｰﾄ検索結果フラグ
Dim agintError							'エラー処理コード
Dim i									'カウンタ
Dim icount								'カウンタ

Dim agstrKigyoDataTbl()					'企業所保存配列
Dim agintKigyoDataCnt					'企業所保存配列・件数
Dim agblnKigyoResultFlg					'企業検索結果フラグ
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agblnTenpoResultFlg					'店舗検索結果フラグ

Dim agstrKirikaeTime					'納品日切替時間
Dim agstrToday							'納品日切替時間

	Call Main

    'データベース接続解除
	call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql
Dim xRecCont
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session変数取得
	agintKigyoCd = Session("wk_ComCD")
	agintEigyosyoCd = Session("wk_BrcCD")
	
	'データベース接続
	If Not(cfConnectDatabase) Then 
		Call csOutputLogTxt(err.number, "Main(kensaku.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ " &  err.Description, "Error","gjf211")
		agintError=99
		Call asErrorHTML
		Exit Sub
	End If
	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．企業取得
	xSql = "SELECT M_企業選択.企業CD,M_企業.企業略称"
	xSql = xSql & " FROM M_企業,M_企業選択"
	xSql = xSql & " WHERE M_企業.企業CD=M_企業選択.企業CD"
	xSql = xSql & " AND M_企業選択.仕入先CD=" & agintKigyoCd
	xSql = xSql & " ORDER BY M_企業.企業CD"
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xRecCont,agstrKigyoData,false)
	Case SQL_DATA_NONE
		call csOutputLogTxt(err.number, "Main(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjf211")
		Call asLoginErrorHTML(1)
		Exit Sub
	Case SQL_NG
		Response.Write "<!--" & xSql & "-->"
		Call asLoginErrorHTML(99)
		Exit Sub
	End Select
	
	'検索ウィンドウJava発行
	call csOpenTenpoSubWin

	'データベース接続
	If Not(cfConnectDatabase) Then 
		Call csOutputLogTxt(err.number, "Main(kensaku.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ " &  err.Description, "Error","gjf211")
		agintError=99
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の営業所配送ルートデータ取得
	If Not (afGetEigyoData()) Then
		Call asErrorHTML
		Exit Sub
	End If
	cgstrSecondValueNm	= "valHaisoG"									'配送ﾙｰﾄｸﾞﾙｰﾌﾟﾘｽﾄﾎﾞｯｸｽALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtHaisoG"									'配送ﾙｰﾄｸﾞﾙｰﾌﾟﾘｽﾄﾎﾞｯｸｽTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntHaisoG"									'配送ﾙｰﾄｸﾞﾙｰﾌﾟﾘｽﾄ企業毎ｶｳﾝﾄJAVA格納配列名
	Call csMoveArray(agstrEigyoDataTbl,cgintFirst)						'配列セット(営業所)
	Call csMoveArray(agstrHaisoGroupDataTbl,cgintSecond)				'配列セット(配送ﾙｰﾄｸﾞﾙｰﾌﾟ)
	Call csMakeSecondArray(agblnHaisoGResultFlg,agintEigyoDataCnt,0,0,1,2)	'Java配列セット
	cgstrThirdValueNm = "valHaisoR"										'配送ﾙｰﾄﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtHaisoR"										'配送ﾙｰﾄﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntHaisoR"										'配送ﾙｰﾄﾘｽﾄ組織上位毎ｶｳﾝﾄ JAVA格納配列名
	Call csResetSel
	Call csMoveArray(agstrHaisoRouteDataTbl,cgintThird)					'配列セット(配送ﾙｰﾄ)
	Call csMakeThirdArray(agblnHaisoRResultFlg,agintEigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
	Call csChgSecondListValue
	Call csChgThirdListValue 

	'検索条件の企業データ取得
	If Not (afGetKigyo()) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の店舗データ取得
	If Not (afGetTenpo()) Then
		Call asErrorHTML
		Exit Sub
	End If

	cgstrSecondValueNm	= "valKigyo"									'企業ﾘｽﾄﾎﾞｯｸｽALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtKigyo"									'企業ﾘｽﾄﾎﾞｯｸｽTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntKigyo"									'企業ﾘｽﾄ企業毎ｶｳﾝﾄJAVA格納配列名
	Call csMoveArray(agstrEigyoDataTbl,cgintFirst)						'配列セット(営業所)
	Call csMoveArray(agstrKigyoDataTbl,cgintSecond)						'配列セット(企業)
	Call csMakeSecondArray(agblnKigyoResultFlg,agintEigyoDataCnt,0,0,1,2)	'Java配列セット
	cgstrThirdValueNm = "valTenpo"										'店舗ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtTenpo"										'店舗ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntTenpo"										'店舗ﾘｽﾄ組織上位毎ｶｳﾝﾄ JAVA格納配列名
	Call csResetSel
	Call csMoveArray(agstrTenpoDataTbl,cgintThird)					'配列セット(店舗)
	Call csMakeThirdArray(agblnTenpoResultFlg,agintEigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット
	Call csChgSecondListValue
	Call csChgThirdListValue
	

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．検索ウィンドウ用JavaScript生成
	Call csOpenKigyoSubWin2    '企業
	
	
	If Not(afGetHacchuDay) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Call asCreate_HTML
	
End Sub


Sub asCreate_HTML()
'************************************************************************
'*  関数名      : asCreate_HTML()
'*  版数        : 001
'*  機能概要    : 画面表示HTML
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'*              : 2011/04/12 Rev 11.4.12 CK在庫管理対応(ｶﾚﾝﾀﾞｰ追加) by 神田
'*  	      	: Rev 18.5.14 No.18_023  No.18_026に統合_食材別出荷入力の新受発注対応(s-848) by 矢俣
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'************************************************************************
Dim xIdx				'一時INDEX
	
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
var subWin_Food
var subWin
//サブウィンドウクローズ
function asWindowClose()
{
	if (subWin_Food!=null){
		subWin_Food.close();
	}

	if (subWin != null){
		subWin.close();
	}
	
}
//サブウィンドウ表示
function csOpenGyoSyokuSubWin2(apintSiireCd,apstrProc){
	var url
	var option

	asWindowClose();
	
	url = '../gjf211/gyosya_syokuzai2/syokuzai_serch.asp?cgintSiireCd=' 
	+ apintSiireCd + '&cgstrProc=' + apstrProc;
		
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
				
	subWin_Food = window.open(url,'subWindow_Food',option)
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

// 表示件数の規定値取得処理
function afGetDefaultKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=10;
	}
	for (var apIdx = 0; apIdx < frmSearch.selKensu.length; apIdx++) {
		if (frmSearch.selKensu[apIdx].value == apintKensu) {
			frmSearch.selKensu[apIdx].selected = true;
		} else {
			frmSearch.selKensu[apIdx].selected = false;
		}
	}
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
	frmSearch.reset();
	afChangeTaisyou(0);
	afGetYoubiFrom();
	afGetDefaultKensu();
}

// 初期化処理
function afInitialize()
{
	afGetYoubiFrom();
	afGetDefaultKensu();
}
-->
</script>
<body onload="afInitialize();frmSearch.Hattyubi_Year.focus();
			csChgSecondListValue(frmSearch.selKigyo,frmSearch.selEigyo.selectedIndex,null,false,false,valKigyo,txtKigyo,cntKigyo);
			csChgThirdListValue(frmSearch.selTenpo,frmSearch.selEigyo.selectedIndex,frmSearch.selKigyo.selectedIndex,1,false,true,true,valTenpo,txtTenpo,cntTenpo,1);
			csChgSecondListValue(frmSearch.selHaisoG,frmSearch.selEigyo.selectedIndex,null,false,true,valHaisoG,txtHaisoG,cntHaisoG);
			csChgThirdListValue(frmSearch.selHaisoR,frmSearch.selEigyo.selectedIndex,frmSearch.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);"
	  onunload="asWindowClose();">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<div id="divMeisai" style="z-index:1;">

	<table width="100%" height="100%">
	<tr>
		<td align="center">
		<form action="javascript:void(0);" method="POST" name="frmSearch" target="_self">
		<table width="<% = TABLE_WIDTH %>" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = REFER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = REFER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td colspan="2" ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>">
				<select size="1" name="selKensu" style="HEIGHT:22px; WIDTH:50px">
<%
	For xIdx = 5 To 25 Step 5
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
	Next
%>				</select>件
			</td>	
		</tr>
		<tr>
			<!--納品日-->
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
				<font color="white">納品日</font>
			</td>
			<td colspan="2" HEIGHT="26px" align="left" BGCOLOR="<% = REFER_TABLE_FIELD %>" NOWRAP>
<%
	'納品日セット
	call asSetNouhin
%>
			</td>
		</tr>	
		

<%
	If agintEigyosyoCd = "0" Then
%>	
		<!--営業所-->
		<tr>
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
				<font color="white">営業所</font>
			</td>
			<td colspan="2" ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>">
				<select name="selEigyo" style="WIDTH:100%" 
				onchange="csChgSecondListValue(frmSearch.selHaisoG,frmSearch.selEigyo.selectedIndex,null,false,true,valHaisoG,txtHaisoG,cntHaisoG);
						csChgThirdListValue(frmSearch.selHaisoR,frmSearch.selEigyo.selectedIndex,frmSearch.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);
						csChgSecondListValue(frmSearch.selKigyo,frmSearch.selEigyo.selectedIndex,null,false,false,valKigyo,txtKigyo,cntKigyo);
						csChgThirdListValue(frmSearch.selTenpo,frmSearch.selEigyo.selectedIndex,frmSearch.selKigyo.selectedIndex,null,false,true,true,valTenpo,txtTenpo,cntTenpo,1);
						afSyokuzaiNmClr();
						asWindowClose();">
				<% call csMakeList(agstrEigyoDataTbl,0,1,null,false,agintEigyoDataCnt) %>
				</select>
			</td>			
		</tr>
<%
	Else
%>	
		<!--営業所(非表示)-->	
		<tr style="display:none">
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
				<font color="white">営業所</font>
			</td>
			<td colspan="2" ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>">
				<select name="selEigyo" style="WIDTH:100%" 
				onchange="csChgSecondListValue(frmSearch.selHaisoG,frmSearch.selEigyo.selectedIndex,null,false,true,valHaisoG,txtHaisoG,cntHaisoG);
						csChgThirdListValue(frmSearch.selHaisoR,frmSearch.selEigyo.selectedIndex,frmSearch.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);
						csChgSecondListValue(frmSearch.selKigyo,frmSearch.selEigyo.selectedIndex,null,false,false,valKigyo,txtKigyo,cntKigyo);
						csChgThirdListValue(frmSearch.selTenpo,frmSearch.selEigyo.selectedIndex,frmSearch.selKigyo.selectedIndex,null,false,true,true,valTenpo,txtTenpo,cntTenpo,1);">
				<% call csMakeList(agstrEigyoDataTbl,0,1,null,false,agintEigyoDataCnt) %>
				</select>
			</td>			
		</tr>	
<%
	End If
%>			
		


		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">配送ルートグループ</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
				<select name="selHaisoG" style="HEIGHT:22px; WIDTH:100%" 
				onchange="csChgThirdListValue(frmSearch.selHaisoR,frmSearch.selEigyo.selectedIndex,frmSearch.selHaisoG.selectedIndex,null,false,true,true,valHaisoR,txtHaisoR,cntHaisoR,1);">
				</select>
			</td>
		</tr>
		<tr HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">配送ルート</font></td>
			<td bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
				<select name="selHaisoR" style="HEIGHT:22px; WIDTH:100%">
				<option value="99999">配送ルート未設定店舗
				</select>
			</td>
		</tr>		
		
		<tr HEIGHT="22px">
			<td bgcolor="<%=REFFER_TABLE_TITLE_SEARCH%>" nowrap style="cursor:pointer;"
			 onclick="csOpenKigyoSubWin('frmSearch.selKigyo',document.frmSearch.selEigyo.value);">
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
				<tr>
					<td align="left">
						<font color="white">企業名</font>
					</td align="right">
					<td align="right">
						<img src="../images/megane.gif" width="17px" height="17px">
					</td>
					<td width="10px"></td>
				</tr>
				</table>
			</td>
			<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
				<select name="selKigyo" id="KigyoList" style="WIDTH:100%" 
					onchange="csChgThirdListValue(frmSearch.selTenpo,frmSearch.selEigyo.selectedIndex,frmSearch.selKigyo.selectedIndex,null,false,true,true,valTenpo,txtTenpo,cntTenpo,1);
                            asWindowClose();afSyokuzaiNmClr();">
				</select>
			</td>
		</tr>		
			
		<!--店舗名(非表示)-->	
		<tr style="display:none" HEIGHT="22px">
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">店舗名</font></td>
			<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap colspan="2">
				<select name="selTenpo" style="WIDTH:100%"></select>
			</td>
		</tr>


	
		<tr>
			<!--食材名-->
			<td WIDTH="<% = COL1_WIDTH %>" ALIGN="left" BGCOLOR="<% = REFER_TABLE_TITLE %>">
				<font color="white">食材名</font>
			</td>
			<td ALIGN="left" BGCOLOR="<% = REFER_TABLE_FIELD %>">
				<font id="fntShokuzai" style="WIDTH: 235px"></font>
			</td>
			<td WIDTH="<% = COL3_WIDTH %>" ALIGN="center" BGCOLOR="<% = REFER_TABLE_FIELD %>">
				<input type="button" name="btnSearchShokuzai" value="食材検索" style="width:75px"
				 onclick="if (asKigyoChk()) {csOpenGyoSyokuSubWin2(frmSearch.selKigyo.value,
				 	'parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm)',0);}">
			</td>
		</tr>
		</table>	
		<INPUT type="hidden" name="hidKigyoCd" value="<%=agintKigyoCd%>">
		<INPUT type="hidden" name="hidEigyosyoCd" value="<%=agintEigyosyoCd%>">
		<INPUT type="hidden" name="hidShokuzaiCd">
		<INPUT type="hidden" name="hidShokuzaiNm">
		<input type="hidden" name="hidTaisyou" value="1"><!--対象商品指定(1=商品指定)-->

	
		</form>
		</td>
	</tr>
	</table>

</div>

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
'*  更新履歴　  : 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xIdx				'一時INDEX

Dim apstrYear_First		'年始め
Dim apstrYear_Last		'年終わり
Dim apstrYear_Now       '現在の年
Dim apstrMonth_Now      '現在の月
Dim apstrDay_Now        '現在の日
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,agstrToday))
	apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,agstrToday))
    apstrYear_Now = DatePart("yyyy",agstrToday)
    apstrMonth_Now = DatePart("m",agstrToday)
    apstrDay_Now = DatePart("d",agstrToday)    
    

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
				<font id="idYoubi"></font>&nbsp;
				<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
				 onclick="csSetCalender('Hattyubi_Year','Hattyubi_Month','Hattyubi_Day','納品日',null,afGetYoubiFrom,'<%=Clng(apstrYear_First)%>','<%=Clng(apstrYear_Last)%>');">
<%
end sub


Sub asLoginErrorHTML(pErr)
'************************************************************************
'*  関数名      : asLoginErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : pErr:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2009/02/24 Ver 001 版数を001とする  by 片平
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

<%
function afGetEigyoData()
'************************************************************************
'*  関数名　　: function afGetEigyoData() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の営業所関連データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql	'SQL文

	afGetEigyoData = false
	
	'営業所マスタからデータ取得
	xSql = ""
	if agintEigyosyoCd = "0" then
		xSql = "SELECT 0, '未設定' UNION "
	end if
	xSql = xSql & "SELECT DISTINCT 営業所CD, 営業所略称 FROM M_仕入先営業所 "
	xSql = xSql & " WHERE 仕入先CD = " & agintKigyoCd
	if agintEigyosyoCd <> "0" then
		xSql = xSql & " AND 営業所CD = " & clng(agintEigyosyoCd)
	end if
	agblnEigyoResultFlg = cfMkArraySearchData(xSql,agintEigyoDataCnt,agstrEigyoDataTbl,false)
	select case agblnEigyoResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetEigyoData(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjf211")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 99
		exit function
	end select

	'配送ルートグループマスタからデータ取得
	xSql = "SELECT 営業所CD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & " FROM (SELECT 営業所CD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称, 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD AS 整列CD"
	xSql = xSql & " FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ "
	xSql = xSql & "WHERE 仕入先CD = " & agintKigyoCd
	If agintEigyosyoCd <> "0" Then
		xSql = xSql & " AND 営業所CD = " & clng(agintEigyosyoCd)
	End IF
	'各営業所ごとに『未設定』項目を追加する
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT WK_営業所.営業所CD, 0 AS 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, '未設定' AS 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称,99999 AS 整列CD "
	xSql = xSql & "FROM ("
	xSql = xSql & " SELECT 営業所CD, 営業所略称 FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & agintKigyoCd
	If agintEigyosyoCd <> "0" Then
		'営業所指定ログインの場合、指定営業所のみ表示
		xSql = xSql & " AND	営業所CD = " & clng(agintEigyosyoCd)
	Else
		'営業所未指定ログインの場合、全ての営業所と、未選択を表示
		xSql = xSql & "  UNION SELECT 0, '未設定' "
	End If
	xSql = xSql & ") WK_営業所"
	xSql = xSql & ") MAIN "
	xSql = xSql & " ORDER BY 営業所CD, 整列CD"

	'xSql = "SELECT 営業所CD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称 FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ "
	'xSql = xSql & "WHERE 仕入先CD=" & agintKigyoCd
	'xSql = xSql & "ORDER BY 1,2"
		 
	agblnHaisoGResultFlg = cfMkArraySearchData(xSql,agintHaisoGroupDataCnt,agstrHaisoGroupDataTbl,false)
	select case agblnHaisoGResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetEigyoData(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjf211")
		agintError = 99
		exit function
	end select
	
	'配送ルートマスタからデータ取得
	xSql = "SELECT 営業所CD,配送ﾙｰﾄｸﾞﾙｰﾌﾟCD,配送ﾙｰﾄCD,配送ﾙｰﾄ名称 FROM"
	xSql = xSql & " (SELECT M_配送ﾙｰﾄ.営業所CD,M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD,M_配送ﾙｰﾄ.配送ﾙｰﾄCD,M_配送ﾙｰﾄ.配送ﾙｰﾄ名称,"
	xSql = xSql & " CASE M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD WHEN 0 THEN 99999 ELSE M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD END AS 整列CD"
	xSql = xSql & " FROM M_配送ﾙｰﾄ INNER JOIN M_配送ﾙｰﾄ設定"
	xSql = xSql & " ON M_配送ﾙｰﾄ.仕入先CD=M_配送ﾙｰﾄ設定.仕入先CD AND M_配送ﾙｰﾄ.営業所CD=M_配送ﾙｰﾄ設定.営業所CD"
	xSql = xSql & " AND M_配送ﾙｰﾄ.配送ﾙｰﾄCD=M_配送ﾙｰﾄ設定.配送ﾙｰﾄCD"
	xSql = xSql & " WHERE M_配送ﾙｰﾄ.仕入先CD=" & agintKigyoCd
	If agintEigyosyoCd <> "0" Then
		xSql = xSql & " AND M_配送ﾙｰﾄ.営業所CD = " & clng(agintEigyosyoCd)
	End If
	'各営業所、配送ﾙｰﾄｸﾞﾙｰﾌﾟごとに『配送ﾙｰﾄ未設定』を追加する
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT WK_配送ﾙｰﾄ.営業所CD,WK_配送ﾙｰﾄ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD,99999 AS 配送ﾙｰﾄCD,'配送ﾙｰﾄ未設定店舗' AS 配送ﾙｰﾄ名称,"
	xSql = xSql & "CASE WK_配送ﾙｰﾄ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD WHEN 0 THEN 99999 ELSE WK_配送ﾙｰﾄ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD END AS 整列CD FROM"
	xSql = xSql & "("

	xSql = xSql & "SELECT 営業所CD,配送ﾙｰﾄｸﾞﾙｰﾌﾟCD,配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称 FROM"
	xSql = xSql & " (SELECT 営業所CD,配送ﾙｰﾄｸﾞﾙｰﾌﾟCD,配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称,配送ﾙｰﾄｸﾞﾙｰﾌﾟCD AS 整列CD"
	xSql = xSql & " FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ"
	xSql = xSql & " WHERE 仕入先CD = " & agintKigyoCd
	If agintEigyosyoCd <> "0" Then
		xSql = xSql & " AND 営業所CD = " & clng(agintEigyosyoCd)
	End IF
	'各営業所ごとに『未設定』項目を追加する
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT WK_営業所.営業所CD, 0 AS 配送ﾙｰﾄｸﾞﾙｰﾌﾟCD, '未設定' AS 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称, 99999 AS 整列CD FROM"
	xSql = xSql & " ("
	xSql = xSql & " SELECT 営業所CD, 営業所略称 FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & agintKigyoCd
	If agintEigyosyoCd <> "0" Then
		'営業所指定ログインの場合、指定営業所のみ表示
		xSql = xSql & " AND	営業所CD = " & clng(agintEigyosyoCd)
	Else
		'営業所未指定ログインの場合、全ての営業所と、未選択を表示
		xSql = xSql & " UNION SELECT 0, '未設定'"
	End If
	xSql = xSql & ") WK_営業所"
	xSql = xSql & ") MAIN "
	xSql = xSql & ") WK_配送ﾙｰﾄ"
	xSql = xSql & ") MAIN"
	xSql = xSql & " ORDER BY 営業所CD, 整列CD, 配送ﾙｰﾄCD"
	
	agblnHaisoRResultFlg = cfMkArraySearchData(xSql,agintHaisoRouteDataCnt,agstrHaisoRouteDataTbl,false)
	select case agblnHaisoRResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetEigyoData(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjf211")
		agintError = 99
		exit function
	end select

	afGetEigyoData = true
	
End function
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
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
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
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql	'SQL文

	afGetKigyo = false
	
	'企業マスタからデータ取得
	'xSql =	"SELECT DISTINCT M_店舗仕入先選択.企業CD, M_企業.企業略称 "
	xSql =	"SELECT DISTINCT "
	xSql = xSql & "IsNull(M_仕入先営業所設定.営業所CD,0) AS 営業所CD, "
	xSql = xSql & "M_店舗仕入先選択.企業CD, M_企業.企業略称 "
	xSql = xSql & "FROM M_店舗仕入先選択 LEFT JOIN M_仕入先営業所設定 ON "
	xSql = xSql & "(M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD "
	xSql = xSql & "AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD) "
	xSql = xSql & "INNER JOIN M_企業仕入先 ON "
	xSql = xSql & "(M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD) "
	xSql = xSql & "INNER JOIN M_企業 ON M_店舗仕入先選択.企業CD = M_企業.企業CD "
	xSql = xSql & "WHERE M_店舗仕入先選択.仕入先CD = " & agintKigyoCd
	'if Session("Wk_BrcCd")="0" then
	'	xSql = xSql & " AND M_仕入先営業所設定.営業所CD is null "
	'else
	'	xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & Session("Wk_BrcCd")
	'end if
	xSql = xSql & " ORDER BY 1,2"

	select case cfMkArraySearchData(xSql,agintKigyoDataCnt,agstrKigyoDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjf211")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	end select
	
	afGetKigyo = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xSql	'SQL文


	afGetTenpo = false
	
	'相手先店舗取得
	xSql = " SELECT"
	xSql = xSql & " IsNull(M_仕入先営業所設定.営業所CD,0),"
	xSql = xSql & " M_店舗.企業CD"
	xSql = xSql & ",M_店舗.店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD" 
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" 
	xSql = xSql & " Left join (Select * from M_仕入先営業所設定 where 仕入先CD=" & Session("WK_ComCd") & ") M_仕入先営業所設定"
	xSql = xSql & "   On M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "  And M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	xSql = xSql & "  And M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD= " & agintKigyoCd
	'if Session("Wk_BrcCd")="0" then
	'	xSql = xSql & " and M_仕入先営業所設定.仕入先CD Is Null"
	'else
	'	xSql = xSql & " and M_仕入先営業所設定.営業所CD = " & Session("Wk_BrcCd")
	'end if
	xSql = xSql & " ORDER BY 1,2,3"
	 
	agblnTenpoResultFlg = cfMkArraySearchData(xSql,agintTenpoDataCnt,agstrTenpoDataTbl,false)
	select case agblnTenpoResultFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjf211")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	afGetTenpo = true
	
End function
%>



<%
function afGetHacchuDay()
'************************************************************************
'*  関数名　　: afGetHacchuDay() 
'*  版数　　　: 001
'*  機能概要　: 入力発注日の取得(本日度)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/24 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xTemp

	afGetHacchuDay = false
	
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHacchuDay(kensaku.asp):【SQL】(" & xSQL & ") " &  err.Description, "Error","gjf211")
		agintError = 99
		exit function
	case SQL_SUCCESS
		agstrKirikaeTime = cstr(xTemp)
	end select
	
	'現在日設定
	agstrToday = cfSetDatetime()
	if cstr(agstrKirikaeTime) >= cstr(mid(agstrToday,12,5)) then
	'システム日付
		agstrToday = left(agstrToday,10)
	else
	'システム日付+1
		agstrToday = left(dateadd("d",1,agstrToday),10)
	end if
	
	afGetHacchuDay = true
	
End function
%>
