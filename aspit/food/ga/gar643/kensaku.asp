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
'*  備考　　　　　: SVR機能対応
'*  更新履歴　　　: 2010/02/14 Rev 10.2.14 新規作成  by 樋野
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


// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vSvrKigyoCd, vKitenbi)
{
	asWindowChk();
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vSvrKigyoCd, vKitenbi, 0, 3, '', undefined, 12)
}

	
//ブラウザの戻るボタンを無効化
history.forward();
	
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

Dim aglngSvrKigyoCd			'SVR企業CD(ﾛｸﾞｲﾝ企業)
Dim agstrSvrUserId			'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
Dim aglngTenpoCd			'所属店舗コード
Dim agstrSessionID			'セッションID
Dim agstrSysDate			'システム日付

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrAllKigyoTenpoCd	'全抽出店舗データ

Dim apstrTenpoData()		'店舗検索結果データ
Dim apstrTenpoDataTbl()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ

Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
Dim xstrMonth				'月度
Dim xstrStartDate			'月度開始日
Dim xstrEndDate				'月度終了日
Dim	xintStartY				'月度開始日（年）
Dim	xintStartM				'月度開始日（月）
Dim	xintStartD				'月度開始日（日）
Dim apstrKitenbi

Dim agstrAllTenpoCd			'全対象店舗CD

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
'*  更新履歴　: 2010/02/14 Rev 10.2.14 新規作成  by 樋野
'************************************************************************

	'ログイン情報から変数に格納
	aglngSvrKigyoCd = Session("wk_ComCD")
	aglngTenpoCd    = Session("wk_BrcCD")
	agstrSvrUserId  = Session("LogonId")
'	apstrSessionID  = session.SessionID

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
'*  更新履歴　: 2010/02/14 Rev 10.2.14 新規作成  by 樋野
'************************************************************************
Dim xIdx


	
%>

<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,0,null,true,true,valTenpo,txtTenpo,cntTenpo);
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
					 csChgSecondListValue(frmKensaku.selTenpo,0,null,true,true,valTenpo,txtTenpo,cntTenpo);
					 afGetYoubi_Start();afGetYoubi_End();return false;">
		</td>
	</tr>
<!--企業-->
<!--	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
				 onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo);">
<%          call csMakeList(apstrKigyoData,0,1,null,true,aglngKigyoCnt)
%>			</select>
		</td>
	</tr>  -->

<!--店舗-->
	<tr>
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select name="selTenpo" style="WIDTH:100%" multiple size="3">
				<option selected value="NOSELECT">選択無し</option>
					<%For xIdx = 0 To (aglngTenpoCnt - 1)%>
						<option value="<%= apstrTenpoDataTbl(0, xIdx)%>"><%= apstrTenpoDataTbl(1, xIdx)%></option>
					<%Next%>				
			</select>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="asOnClickSearchTenpo(<%=aglngSvrKigyoCd%>,'<%=apstrKitenbi%>')">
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
	<input type="hidden" name="hidKigyoCd" value="<% = aglngSvrKigyoCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
	<input type="hidden" name="hidDate" value="<%=agstrSysDate%>">
	<input type="hidden" name="hidTenpoKbn" value="1">		
	<input type="hidden" name="hidScreenId" value="1">
	<input type="hidden" name="hidAllTenpoCd" value="<%=agstrAllTenpoCd%>">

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
'決算日・月度ﾌﾗｸﾞ取得
	Dim xstrSysDay		'システム日付
	Dim xSql		
	Dim xintCnt			'SQL取得件数
	Dim xstrDataArr()	'SQL取得データ配列
	Dim xstrKessanD		'決算日
	Dim xstrKessanM		'決算月
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
    Dim xTemp
    
   	afGetHiduke = False
	
	xstrSysDay     = cfSetDatetime()
	

	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngSvrKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar643")
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)	'月度取得
	call csGetGetudoDate(xstrMonth,xstrTemp(0,0),xstrTemp(1,0),xstrStartDate,xstrEndDate)

	'対象期間 開始日デフォルト値	
	xintStartY = cint(DatePart("yyyy",xstrStartDate))
	xintStartM = cint(DatePart("m",xstrStartDate))
	xintStartD = cint(DatePart("d",xstrStartDate))
	
	afGetHiduke = true

end function
%>

<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2010/02/14 Rev 10.2.14 新規作成 by 樋野
'************************************************************************
	Dim xSql	
	Dim xIdx
	
	afGetTenpoM = false		'戻り値初期化

    select case cfGetTenpoSVR(aglngSvrKigyoCd, agstrSvrUserId, xstrStartDate, 0, aglngTenpoCnt, apstrTenpoDataTbl, true)
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error","gar643")
			apintError = SQL_NG
			exit function		
	case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			exit function
	end select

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
'*  更新履歴　: 2010/02/14 Rev 10.2.14 新規作成 by 樋野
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