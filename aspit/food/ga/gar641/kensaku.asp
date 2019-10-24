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
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　: FCジー機能対応
'*  更新履歴　　　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">

<script Language="JavaScript">
<!--

var subWin;

//ブラウザの戻るボタンを無効化
history.forward();

// ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null) {
		return true;
	}
	if (subWin.closed) {
		return true;
	} else {
		subWin.close();
	}
}


// 企業選択変更時処理
function asOnChangeSelKigyo()
{
	// ウィンドウを閉じる
	asWindowChk();
	
	// 店舗検索ボタンの使用可・不可設定
	if (frmKensaku.selKigyoList.options[frmKensaku.selKigyoList.selectedIndex].value == "NOSELECT") {
		// 『選択無し』が選択された場合
		frmKensaku.btnSearchTenpo.disabled = true;
	} else {
		// 企業が選択されている場合
		frmKensaku.btnSearchTenpo.disabled = false;
	}
	
	// 店舗セレクトボックスを『選択無し』のみ選択状態にする
	var i
	for (i = 0; i < frmKensaku.selTenpo.length - 1; i++) {
		if (frmKensaku.selTenpo.options[i].value == "NOSELECT") {
			frmKensaku.selTenpo.options[i].selected = true;
		} else {
			frmKensaku.selTenpo.options[i].selected = false;
		}
	}
}
	
//プレビューボタン押下時チェック
function afNengetuChk()
{
	var xStartDate = new Date(frmKensaku.selHizuke_StartY.value,frmKensaku.selHizuke_StartM.value,frmKensaku.selHizuke_StartD.value)
	var xEndDate = new Date(frmKensaku.selHizuke_EndY.value,frmKensaku.selHizuke_EndM.value,frmKensaku.selHizuke_EndD.value)
	var xhidDate = frmKensaku.hidDate.value
	var xToday = new Date(parseFloat(xhidDate.substr(0,4)),parseFloat(xhidDate.substr(5,2)),parseFloat(xhidDate.substr(8,2)) )

	//日付妥当性チェック
	<% csChkDate "frmKensaku.selHizuke_StartY","frmKensaku.selHizuke_StartM","frmKensaku.selHizuke_StartD" %>
	<% csChkDate "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>

	//開始日 <= 終了日
	<% csDatecompare "frmKensaku.selHizuke_StartY", "frmKensaku.selHizuke_StartM", "frmKensaku.selHizuke_StartD", _
				     "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>
	//終了日 <= 本日	
	xEndDate = frmKensaku.selHizuke_EndY.value +"/" 
			   + ("0" + frmKensaku.selHizuke_EndM.value).substr(0,2) + "/" 
			   + ("0" + frmKensaku.selHizuke_EndD.value).substr(0,2);
	if (xEndDate > xhidDate) {
		alert("未来データの入力はできません");
		return false;
	}		
	return true;		
}

//開始日 曜日セット
function afGetYoubi_Start()
{
	<% csGetDayname "document.frmKensaku.selHizuke_StartY", _
					"document.frmKensaku.selHizuke_StartM", _
					"document.frmKensaku.selHizuke_StartD","idYoubi_Start" %>
}
//終了日 曜日セット
function afGetYoubi_End()
{
	<% csGetDayname "document.frmKensaku.selHizuke_EndY", _
					"document.frmKensaku.selHizuke_EndM", _
					"document.frmKensaku.selHizuke_EndD","idYoubi_End" %>
}

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoNewPg = csGetCookie("RdoNewPg");
	var xrdoUriage = csGetCookie("RdoUriage");
	var xrdoZei = csGetCookie("RdoZei");
	
	// 改頁条件
	if (xrdoNewPg==""){xrdoNewPg=1}
	frmKensaku.rdoNewPage[xrdoNewPg].checked = true
	frmKensaku.hidNewPage.value = xrdoNewPg
	// 総売上/純売上
	if (xrdoUriage==""){xrdoUriage=1}
	frmKensaku.rdoUriage[xrdoUriage].checked = true
	frmKensaku.hidUriage.value = xrdoUriage
	// 税抜/税込
	if (xrdoZei==""){xrdoZei=0}
	frmKensaku.rdoZei[xrdoZei].checked = true
	frmKensaku.hidZei.value = xrdoZei
}


// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	asWindowChk();
	var jKigyouCd = frmKensaku.selKigyoList.options[frmKensaku.selKigyoList.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vOwnerKigyoCd, vKitenbi, 0, 1, jKigyouCd, undefined, 12)
}


//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoNewPg",frmKensaku.hidNewPage.value);
	csSetCookie("RdoUriage",frmKensaku.hidUriage.value);
	csSetCookie("RdoZei",frmKensaku.hidZei.value);
}
-->
</script>


</head>

<%
'店舗選択ウィンドウ
Call csOpenTenpoSubWinS_multiChk()

call csGetCookie
call csSetCookie

'◆ 変数宣言 ◆
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
Dim aglngTenpoCd			'所属店舗コード
Dim agstrSessionID			'セッションID
Dim agstrSysDate			'システム日付

Dim apstrKigyoData()		'企業検索結果データ
Dim aplngKigyoCnt			'企業検索データ総数
Dim apstrAllKigyoCd			'全抽出企業データ
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrAllKigyoTenpoCd	'全抽出店舗データ

Dim apstrTenpoData()		'店舗検索結果データ
Dim aplngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ
Dim apstrKitenbi

Dim xstrMonth				'月度
Dim xstrStartDate			'月度開始日
Dim xstrEndDate				'月度終了日
Dim	xintStartY				'月度開始日（年）
Dim	xintStartM				'月度開始日（月）
Dim	xintStartD				'月度開始日（日）

Dim agstrAllKigyoCd			'全対象企業CD
Dim agstrAllTenpoCd			'全対象企業CD

Dim apintError				'エラーコード


	call asMain()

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
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************

	'ログイン情報から変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	aglngTenpoCd     = Session("wk_BrcCD")
	agstrSessionID   = session.SessionID
	
	'システム日付を取得
	agstrSysDate=cfSetDatetime
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke = false) then
		call cfCloseDatabase
		exit sub
	end if
	
	'FCｻﾞｰ企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if

	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if

	'HTML作成
	call asEditHTML
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
Dim xIdx

	call csChgSecondListValue	

	
%>

<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
				  asjGetCookie();afGetYoubi_Start();afGetYoubi_End();">
	
	<form action="../gar640/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<table align="center" height="100%" width="100%">
	<tr><td>
	<table ALIGN="center" WIDTH="430px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
<!--対象期間 開始日デフォルト;月初(決算日より)-->
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象期間</font>
		</td>
		<td noWrap HEIGHT="22px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">	
			<select size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>
		<% for xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)	%>
			<% if ( xIdx = xintStartY) then	%>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 年 
		<select size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = xintStartM ) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 月 	
			<select size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
		<% for xIdx = 1 to 31 %>
			<% if (xIdx = xintStartD ) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 日
			<font id='idYoubi_Start'></font>&nbsp;～</br> 
<!--対象期間 終了日デフォルト;システム日付-->
			<select size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>
		<% for xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)	%>
			<% if (xIdx = datepart("yyyy",agstrSysDate)) then	%>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 年 
			<select size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = datepart("m",agstrSysDate)) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 月
			<select size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
		<% for xIdx = 1 to 31 %>
			<% if (xIdx = datepart("d",agstrSysDate)) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 日
			<font id='idYoubi_End'></font>
		</td>
		<td align="center" bgcolor="<%=SELL_TABLE_FIELD%>">
			<input align="center" type="button" width="120px" value="入力リセット" name="btnReset" 
			onclick="reset();asjGetCookie();
					 csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
					 afGetYoubi_Start();afGetYoubi_End();return false;">
		</td>
	</tr>
<!--企業-->
	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
				 onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);asOnChangeSelKigyo();">
<%          call csMakeList(apstrKigyoData,0,1,null,false,aplngKigyoCnt)
%>			</select>
		</td>
	</tr>

<!--店舗-->
	<tr>
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select name="selTenpo" style="width:100%" multiple size="3">
				<option selected value="NOSELECT">選択無し</option>
			</select>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="asOnClickSearchTenpo(<%=apFcOwnerKigyoCd%>,'<%=apstrKitenbi%>')">
		</td>
	</tr>
<!--改頁条件-->
	<tr height="22px">
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">改頁条件</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoNewPage" value="0" onclick="hidNewPage.value=this.value">店舗単位
			<input type="radio" name="rdoNewPage" value="1" onclick="hidNewPage.value=this.value" checked>なし
			<input type="hidden" name="hidNewPage" value="0" >
		</td>
	</tr>
<!--売上金額-->
	<tr height="22px">
		<td WIDTH="25%" bgcolor="<%= SELL_TABLE_TITLE %>">
			<font color="white">売上金額</font>
		</td>
		<td WIDTH="60%" bgcolor="<%= SELL_TABLE_FIELD %>" >
			<input type="radio" name="rdoUriage" value="0" onclick="hidUriage.value=this.value">総売上
			<input type="radio" name="rdoUriage" value="1" onclick="hidUriage.value=this.value" checked>純売上
			<input type="hidden" name="hidUriage" value="0" >
		</td>
		<td  bgcolor="<%= SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoZei" value="0" onclick="hidZei.value=this.value">税抜
			<input type="radio" name="rdoZei" value="1" onclick="hidZei.value=this.value" checked>税込
			<input type="hidden" name="hidZei" value="0" >
		</td>
	</tr>
	</table>
	</td>
	</tr>
	</table>

	<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = apFcOwnerKigyoCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
	<input type="hidden" name="hidDate" value="<%=agstrSysDate%>">
	<input type="hidden" name="hidTenpoKbn" value="1">		
	<input type="hidden" name="hidScreenId" value="1">
	<input type="hidden" name="hidAllKigyoCd" value="<%=apstrAllKigyoCd%>">
	<input type="hidden" name="hidAllTenpoCd" value="<%=apstrAllKigyoTenpoCd%>">

	</form>
	</body>

	</html>
<%

End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 成功 ⇒ True、失敗 ⇒ False
'*  備考　　　:
'*  更新履歴  : 2010/02/14 Rev 10.2.14 新規作成  by 樋野
'************************************************************************
	Dim xIdx
	Dim xSql 
	Dim xstrTemp()
	Dim xintTemp
	Dim xstrTempDay
	
	afGetHiduke = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & apFcOwnerKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar641")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(3)
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)	'月度取得
	call csGetGetudoDate(xstrMonth,xstrTemp(0,0),xstrTemp(1,0),apstrKitenbi,xstrEndDate)

	'対象期間 開始日デフォルト値	
	xintStartY = cint(DatePart("yyyy",apstrKitenbi))
	xintStartM = cint(DatePart("m",apstrKitenbi))
	xintStartD = cint(DatePart("d",apstrKitenbi))

	'正常終了
	afGetHiduke = true

end function
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCｻﾞｰ企業を検索
'*  更新履歴　  : 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
Dim xSql 
Dim xIdx
	
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	Select Case cfGetKigyoR(apFcOwnerKigyoCd, apstrKitenbi, 0, aplngKigyoCnt, apstrKigyoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gar641")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
	End Select
	
	afGetKigyoM = true	'戻値セット

end function

function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*				: 2010/02/14 Rev 10.2.14 閉店対応 by 樋野
'************************************************************************
Dim xSql	
Dim xIdx
	
	afGetTenpoM = false		'戻り値初期化

    select case cfGetTenpoR(apFcOwnerKigyoCd, apstrKitenbi, 0, aplngTenpoCnt, apstrTenpoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gar641")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 2
			Exit Function
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(SQL_SUCCESS,aplngKigyoCnt,0,0,1,2)	'Java配列セット

	afGetTenpoM = true		'戻り値セット
	
end function
%>

<%
Sub asDisplayMsg(xErr)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar640/error.asp?errorCd=<% = xErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>