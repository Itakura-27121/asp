<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 003
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　		: 2011/04/15 Ver 001 版数を001とする  by 高木
'*                  : 2011/06/18 Ver 002 レスポンス改善＆発注入数追加   by 土井
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/calender.js"></script>
<title>小口仕入先関連付けマスタ</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<script Language="JavaScript">
<!--
<%
	Call csFuncChkSQL 
	Call csFuncChkSyokuzaiCd
%>
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
// 表示件数の規定値取得処理
function afGetDefaultKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=15;
	}
	for (var apIdx = 0; apIdx < frmKensaku.selKensu.length; apIdx++) {
		if (frmKensaku.selKensu[apIdx].value == apintKensu) {
			frmKensaku.selKensu[apIdx].selected = true;
		} else {
			frmKensaku.selKensu[apIdx].selected = false;
		}
	}
}

// 表示件数の規定値設定処理
function afSetDefaultKensu()
{
	var apintKensu = frmKensaku.selKensu[frmKensaku.selKensu.selectedIndex].value;

	csSetCookie("DefaultKensu",apintKensu);
	
	return apintKensu;
}

// 表示条件の区分値設定処理
function afSetHyoujiKubun()
{
	var apintHyouji;
	for (var apIndex = 0; apIndex < frmKensaku.rdoDispExpire.length; apIndex ++) {
		if (frmKensaku.rdoDispExpire[apIndex].checked) {
			apintHyouji = frmKensaku.rdoDispExpire[apIndex].value
		}
	}

	csSetCookie("HyoujiKubun",apintHyouji);
	
	return apintHyouji;
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}	
//対象日チェック
function afTaisyobiChk()
{	
	//システム日付以降はエラー
	if (!afNengetuChk()){
		return false;
	}
	if (document.frmKensaku.Taisyo_Year.value == 0) {
		if (document.frmKensaku.Taisyo_Month.value == 0) {
			if (document.frmKensaku.Taisyo_Day.value == 0) {
				//日付指定無し
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.Taisyo_Day.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.Taisyo_Month.focus();
			return false;
		}
	} else {
		if (document.frmKensaku.Taisyo_Month.value != 0) {
			if (document.frmKensaku.Taisyo_Day.value != 0) {
				//日付妥当性チェック<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>
				//日付妥当性チェックEND
			} else {
				alert("日付の設定が誤っています");
				document.frmKensaku.Taisyo_Day.focus();
				return false;
			}
		} else {
			alert("日付の設定が誤っています");
			document.frmKensaku.Taisyo_Month.focus();
			return false;
		}
	}
	return true;
}
//年月チェック(検索ボタン押下時)
	function afNengetuChk()
	{
		var xDate;
		var xMonth = document.frmKensaku.Taisyo_Month.value;
		var xDay = document.frmKensaku.Taisyo_Day.value;
		
		xDate = document.frmKensaku.Taisyo_Year.value ;
		//月のフォーマット
		if (xMonth.length == 1){
			xDate = xDate + "0" + xMonth;
		}else{
			xDate = xDate + xMonth;
		}
		//日のフォーマット
		if (xDay.length == 1){
			xDate = xDate + "0" + xDay;
		}else{
			xDate = xDate + xDay;
		}
		//システム月以後はエラー
		if (frmKensaku.hidDate.value<xDate){
			alert("未来データの入力できません");
			return false;
		}
		
		return true;
	}	
//入力チェック処理
function afChkSearch()
{
  //食材コードチェック
	if(document.frmKensaku.txtShokuzaiCD_F.value != ""){
		//--- 英数字チェック
		if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuzaiCD_F,"食材コード(From)",true)==false){return false;}
		//--- 桁数チェック
		<% csChkLength "frmKensaku.txtShokuzaiCD_F", 13 %>
	}
	if(document.frmKensaku.txtShokuzaiCD_T.value != ""){
		//--- 英数字チェック
		if (csFuncChkSyokuzaiCd(document.frmKensaku.txtShokuzaiCD_T,"食材コード(To)",true)==false){return false;}
		//--- 桁数チェック
		<% csChkLength "frmKensaku.txtShokuzaiCD_T", 13 %>
	}
	if(document.frmKensaku.txtShokuzaiCD_F.value != "" & document.frmKensaku.txtShokuzaiCD_T.value != ""){
		//--- 大小チェック
		<% csNumcompare "frmKensaku.txtShokuzaiCD_F","frmKensaku.txtShokuzaiCD_T" %>
	}
  //食材名称チェック
	if(document.frmKensaku.txtShokuzaiNM.value != ""){
		//食材名Byteチェック
		<% csChkLength "frmKensaku.txtShokuzaiNM", 50 %>
		//食材名Sqlチェック
		<% csChkSQL "frmKensaku.txtShokuzaiNM" %>
	}
	return true;
}	
//-->
</script>

<%
	Call csSetCookie
	Call csGetCookie
	
'変数宣言
Dim aglngGyosyaCd						'所属業者CD
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID
Dim agstrSessionID						'セッションID
Dim agstrSysDate						'作成日時
Dim agstrDaibunruiDataTbl()				'大分類名保存配列
Dim agintDaibunruiDataCnt				'大分類名保存配列・件数
Dim agblnResultFlg_D					'大分類検索結果フラグ
Dim agstrKoguchiShiiresakiDataTbl()		'小口仕入先保存配列
Dim agintKoguchiShiiresakiDataCnt		'小口仕入先保存配列・件数
Dim agblnResultFlg_KS					'小口仕入先検索結果フラグ
Dim agstrSyokuzaiUpdateDay				'食材更新登録日

Dim agstrSetteiKoguchiShiiresakiDataTbl() '設定小口仕入先保存配列
Dim agintSetteiKoguchiShiiresakiDataCnt	  '設定小口仕入先保存配列・件数

Dim agintError							'エラー処理コード
Dim agstrSql
Dim agintKidouFlg						'起動元フラグ


	call asMain()

	'データベース接続解除
	Call cfCloseDatabase


Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

	'■セッションチェック
	if not cfSessionChk then exit sub
	'■DB接続
	call cfConnectDatabase	
	
	agintKidouFlg = 0			
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID
	agstrSysDate    = cfSetDatetime()
				
	'■大分類データ取得
	if Not (afGetDaibunrui()) then
		call asErrorHTML
		exit sub
	end if
	
	'■小口仕入先データ取得
	if Not (afGetKoguchiShiiresaki()) then
		call asErrorHTML
		exit sub
	end if

	'■食材更新登録日データ取得
	if Not (afGetSyokuzaiUpdateDay()) then
		call asErrorHTML
		exit sub
	end if

	'HTML作成
	call asMakeHTML
	
End Sub


Function afGetSyokuzaiUpdateDay()
'************************************************************************
'*  関数名      : Function afGetSyokuzaiUpdateDay()
'*  版数        : 001
'*  機能概要    : マスタから食材更新登録日の取得（マスタ内の最終日付）
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : 取得データ無しの場合、システム日付セット
'*  更新履歴    : 2011/04/13 Ver 001 版数を001とする  by 高木
'************************************************************************

	afGetSyokuzaiUpdateDay = false
	
	'店舗マスタからデータ取得
	agstrSql = ""
	agstrSql = agstrSql & " SELECT MAX(更新日付) AS 最終更新日"
	agstrSql = agstrSql & " FROM M_小口仕入先商品関連付け"
	agstrSql = agstrSql & " WHERE 企業CD = " & aglngKigyoCd
	
	select case cfGetSearchData(agstrSql,agstrSyokuzaiUpdateDay,false)
	
		case SQL_NG			'--- エラー
			agintError = 99
			exit function
	
		case SQL_DATA_NONE	'--- 検索データ無し
			
			'■ｼｽﾃﾑ日付取得(yyyy/mm/dd)
			agstrSyokuzaiUpdateDay=left(cfSetDatetime(),10)

	end select
	
	'■取得データがNullの場合、システム日付セット
	if IsNull(agstrSyokuzaiUpdateDay) then
		agstrSyokuzaiUpdateDay=left(cfSetDatetime(),10)
	end if		
		
	afGetSyokuzaiUpdateDay = true
	
End Function
%>

<%
Function afGetDaibunrui()
'************************************************************************
'*  関数名      : Function afGetDaibunrui()
'*  版数        : 001
'*  機能概要    : 検索条件の大分類データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************

	afGetDaibunrui = false
	
	agstrSql = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 企業CD,大分類CD"
	
	agblnResultFlg_D = cfMkArraySearchData(agstrSql,agintDaibunruiDataCnt,agstrDaibunruiDataTbl,false)
	select case agblnResultFlg_D
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		case SQL_SUCCESS		
	end select

	afGetDaibunrui = true
End Function


Function afGetKoguchiShiiresaki()
'************************************************************************
'*  関数名      : Function afGetKoguchiShiiresaki()
'*  版数        : 001
'*  機能概要    : 検索条件の小口仕入先データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************

	afGetKoguchiShiiresaki = false
	
	agstrSql = "SELECT 小口仕入先CD,小口仕入先名称 FROM M_小口仕入先 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 企業CD,小口仕入先CD"
	
	agblnResultFlg_KS = cfMkArraySearchData(agstrSql,agintKoguchiShiiresakiDataCnt,agstrKoguchiShiiresakiDataTbl,false)
	select case agblnResultFlg_KS
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		case SQL_SUCCESS		
	end select

	afGetKoguchiShiiresaki = true
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2011/04/15 Ver 001 版数を001とする  by 高木
'************************************************************************
Dim xIdx

%>
	<!--HTML本文開始-->
	<body onUnload="asWindowChk();" onload="afGetDefaultKensu();afGetYoubi();">

	<%'*****カレンダーページ*******************************************%>
	<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
	</div>
	<div id="divCalender" height="100%" align="center" style="display:none;width:350px;z-index:3;position:absolute; top:0px; background-color:white;">
	</div>

	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--絞り込み条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>
	<!--絞り込み条件-->
	<table WIDTH="438px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<tr height="20px">
		<td WIDTH="100%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">■絞り込み条件■</font>
		</td>
	</tr>
	</table>
	<table WIDTH="431px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<!--■表示件数-->
	<tr height="20px">
		<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
			<%
				For xIdx = 5 To 25 Step 5
					Response.Write vbTab & vbTab & vbTab & vbTab & "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
				Next
			%>			
			</select>
			件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center colspan=1>
			<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" 
			onclick="reset(); afGetDefaultKensu(); afGetYoubi(); parent.fraCommand.asWindowChk();">
		</td>
	</tr>

	<!--■大分類名-->
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" height="22px" nowrap>
			<font color="white">大分類名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="22px" nowrap colspan=2>
			<select name="selDaibunrui" style="WIDTH: 200px">
				<%call csMakeList(agstrDaibunruiDataTbl,0,1,null,TRUE,agintDaibunruiDataCnt)%>
			</select>

		</td>
	</tr>
	
	<!--■小口仕入先名-->
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" height="22px" nowrap>
			<font color="white">小口仕入先名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="22px"  colspan=2>
			<div id="idKoguchiShiiresaki">
				<select name="selKoguchiShiiresaki" style="WIDTH: 200px" >
				<%call csMakeList(agstrKoguchiShiiresakiDataTbl,0,1,null,true,agintKoguchiShiiresakiDataCnt)%>
				</select>
			</div>
		</td>
	</tr>
	
	<!--■食材更新登録日-->
	<%
	call asSet_SyokuzaiUpdateday()
	%>
	
	<!--■食材コード-->
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" height="10px" nowrap>
			<font color="white">食材コード</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			<INPUT type="text" name="txtShokuzaiCD_F" style="ime-mode:disabled;HEIGHT: 20px; WIDTH: 140px;text-align:right" maxlength=13>
			～
			<INPUT type="text" name="txtShokuzaiCD_T" style="ime-mode:disabled;HEIGHT: 20px; WIDTH: 140px;text-align:right" maxlength=13>
		</td>
	</tr>
	<!--■食材名-->
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" height="10px" nowrap>
			<font color="white">食材名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan=2>
			＊
			<INPUT type="text" name="txtShokuzaiNM" style="HEIGHT: 20px; WIDTH: 270px;" maxlength=50>
			＊
		</td>
	</tr>

	<!--■表示条件-->
	<tr height="20px">
		<td WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">表示条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
			<input type="radio" value="0" id="rdoDispExpire0" name="rdoDispExpire" checked><label for="rdoDispExpire0">全て</label>
			<input type="radio" value="1" id="rdoDispExpire1" name="rdoDispExpire"><label for="rdoDispExpire1">設定済み食材</label>
			<input type="radio" value="2" id="rdoDispExpire2" name="rdoDispExpire"><label for="rdoDispExpire2">未設定食材</label>
		</td>
	</tr>
	</table>	
	<!--設定条件-->
	<table WIDTH="438px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<tr height="20px">
		<td WIDTH="100%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">■設定条件■</font>
		</td>
	</tr>
	</table>
	<table WIDTH="438px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<!--■設定小口仕入先名-->
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" height="22px" nowrap>
			<font color="white">小口仕入先名</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="22px"  colspan=2>
			<div id="idSetteiKoguchiShiiresaki">
				<select name="selSetteiKoguchiShiiresaki" style="WIDTH: 200px">
				<%call csMakeList(agstrKoguchiShiiresakiDataTbl,0,1,null,false,agintKoguchiShiiresakiDataCnt)%>
				</select>
			</div>
		</td>
	</tr>
	
	</table>
	</td>
	</tr>
	</table>	
	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
	<INPUT type="hidden" name="selKigyoList" value=<% = aglngKigyoCd %>>
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>
	<INPUT type="hidden" name="hidPhase" value=0>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<INPUT type="hidden" name="hidUpFlg" value=0>
	<INPUT type="hidden" name="hidBtnMode" value="">
	<INPUT type="hidden" name="hidKoguchiDataFlg" value="<%=agblnResultFlg_KS%>">	<!--小口仕入先設定の有無-->
	<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">			<!--セッションID-->
	<INPUT type="hidden" name="hidSysDate" value="<%=agstrSysDate%>">				<!--作成日時-->
	<INPUT type="hidden" name="hidBtnAllFlg">
	<INPUT type="hidden" name="hidFirstFlg" value="0">
	<INPUT type="hidden" name="hidKidou" value="<%=agintKidouFlg%>">
	<input type="hidden" name="hidDate" value="<%=cstr(YEAR(NOW)) & CSTR(MONTH(NOW)) & CSTR(DAY(NOW))%>">
	</form>

	<form action="kensaku.asp" method="post" name="frmKensaku1" target="fraKensaku">
	</form>
	</body>
	</html>
<%
End Sub


Sub asSet_SyokuzaiUpdateDay()
'************************************************************************
'*  関数名　　    : Sub asSet_SyokuzaiUpdateDay() 
'*  版数　　　    : 001
'*  機能概要　    : 日付データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2011/04/07 Ver 001 版数を001とする  by 高木
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_Last = DatePart("yyyy",agstrSyokuzaiUpdateDay)						'年
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,agstrSyokuzaiUpdateDay))	'年 - 2年
%>	
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="90px" height="10px" nowrap>
			<font color="white">最終更新日</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="250px" height="10px" nowrap>
	    <%'年Fromセット%>
		<select size='1' name='Taisyo_Year' id="idSelYear" style='HEIGHT: 15px; WIDTH: 55px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",agstrSyokuzaiUpdateDay) then		'システム年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
		</select>
		年
			
	    <%'月セット%>
		<select size='1' name='Taisyo_Month' id="idSelMonth" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
			<%
			for aplngIdx = 1 to 12
				if aplngIdx = DatePart("m",agstrSyokuzaiUpdateDay) then	%>
					<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
		</select>
		月
			
	    <%'日セット%>
		<select size='1' name='Taisyo_Day' id="idSelDate" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
			<option value='0'>　</option>
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",agstrSyokuzaiUpdateDay) then	%>
					<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="Youbi"></font>&nbsp;

		<!---■ｶﾚﾝﾀﾞｰ表示-->
		<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" 
			 onclick="csSetCalender('idSelYear','idSelMonth','idSelDate','最終更新日','<%=left(agstrSyokuzaiUpdateDay,10) %>',afGetYoubi,'<%=Clng(Left(agstrSyokuzaiUpdateDay,4))-2%>','<%=Clng(Left(agstrSyokuzaiUpdateDay,4))%>');" >
		</td>

		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<input type="button" value="指定なし" style="WIDTH: 90px" name="resClear" 
				onclick="document.frmKensaku.Taisyo_Year.value=0;
						 document.frmKensaku.Taisyo_Month.value=0;
						 document.frmKensaku.Taisyo_Day.value=0;afGetYoubi();">
		</td>
	</tr>
	
<%
end sub


Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2011/04/15 Ver 001 版数を001とする  by 高木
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
