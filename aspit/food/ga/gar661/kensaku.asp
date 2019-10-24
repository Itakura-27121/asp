<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　: FCジー機能対応
'*  更新履歴　　　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*          　　　: 2009/06/05 Rev 9.6.5   店舗検索ポップアップを追加
'*          　　　:                        日別データ出力に対応 By 鈴木
'*          　　　: 2009/07/13 Rev 9.7.13  企業選択なしの時、全店舗表示に修正 By 鈴木
'*				  : Rev 12.12.13 入力ﾘｾｯﾄ押下時の店舗名ﾘｽﾄが表示されないﾊﾞｸﾞ修正
'*				  :				 ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正		by 高木
'*				  : Rev 18.6.19  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'*				  : Rev 18.6.26  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 文言修正 by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">

<script Language="JavaScript">
<!--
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
	
	//日別データ時、店舗複数選択不可
	var i
	var selTenpoNum = 0;
	var xStartDate = frmKensaku.selHizuke_StartY.value + "/" 
					+ ("0" + frmKensaku.selHizuke_StartM.value).slice(-2) + "/" 
					+ ("0" + frmKensaku.selHizuke_StartD.value).slice(-2);
	var xEndDate = frmKensaku.selHizuke_EndY.value +"/" 
					+ ("0" + frmKensaku.selHizuke_EndM.value).slice(-2) + "/" 
					+ ("0" + frmKensaku.selHizuke_EndD.value).slice(-2);
	if ((frmKensaku.hidOutKbn.value == 1) && (xStartDate != xEndDate)) {
		for (i = 0; i < frmKensaku.selTenpo.options.length; i++) {
			if (frmKensaku.selTenpo.options[i].selected == true) {
				if (frmKensaku.selTenpo.options[i].value == "NOSELECT") {
					alert("日別データ出力の場合、複数の店舗データを出力する事は出来ません");
					return false;
				}
				selTenpoNum++;
			}
		}
	}
	if (selTenpoNum > 1) {
		alert("日別データ出力の場合、複数の店舗データを出力する事は出来ません");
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
	var xrdoFormat = csGetCookie("RdoFormat");
	var xrdoOutKbn = csGetCookie("RdoOutKbn");
	var xrdoJinkenhiritsuKeisan = csGetCookie("RdoJinkenhiritsuKeisan");
	
	// 出力ﾌｫｰﾏｯﾄ
	if (xrdoFormat==""){xrdoFormat=0}
	frmKensaku.rdoFormat[xrdoFormat].checked = true
	frmKensaku.hidFormat.value = xrdoFormat
	// 出力区分
	if (xrdoOutKbn==""){xrdoOutKbn=1}
	frmKensaku.rdoOutKbn[xrdoOutKbn].checked = true;
	frmKensaku.hidOutKbn.value = xrdoOutKbn;
	// 人件費率計算
	if (xrdoJinkenhiritsuKeisan==""){xrdoJinkenhiritsuKeisan=0}
	frmKensaku.rdoJinkenhiritsuKeisan[xrdoJinkenhiritsuKeisan].checked = true;
	frmKensaku.hidJinkenhiritsuKeisan.value = xrdoJinkenhiritsuKeisan;
}

//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoFormat",frmKensaku.hidFormat.value);
	csSetCookie("RdoOutKbn",frmKensaku.hidOutKbn.value);
	csSetCookie("RdoJinkenhiritsuKeisan",frmKensaku.hidJinkenhiritsuKeisan.value);
}

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//企業選択変更時処理
function asOnChangeSelKigyo()
{
	// ウィンドウを閉じる
	asWindowChk();
	
	// 店舗検索ボタンの使用可・不可設定
	if (frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value == "NOSELECT") {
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

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	asWindowChk();
	var jKigyouCd = frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vOwnerKigyoCd, vKitenbi, 0, 1, jKigyouCd, undefined, 12)
}

-->
</script>


</head>

<%
	Call csGetCookie
	Call csSetCookie

	'◆ 変数宣言 ◆
	Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
	Dim aplngTenpoCd			'所属店舗コード
	Dim apstrSessionID			'セッションID
	Dim apstrSysDate			'システム日付
	Dim apstrKitenbi			'基点日

	Dim apstrKigyoData()		'企業検索結果データ
	Dim aplngKigyoCnt			'企業検索データ総数
	Dim apstrKigyoResult		'検索結果フラグ

	Dim apstrTenpoData()		'店舗検索結果データ
	Dim aplngTenpoCnt			'店舗検索データ総数
	Dim apstrTenpoResult		'検索結果フラグ

	Dim apstrAllKigyoTenpoCd	'全対象企業CD+店舗CD


	'複数店舗検索ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	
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
'*  更新履歴　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'************************************************************************

	'ログイン情報から変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	aplngTenpoCd   = Session("wk_BrcCD")
	apstrSessionID = session.SessionID
	
	'システム日付を取得
	apstrSysDate=cfSetDatetime
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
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
'*  関数名　　: Sub asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*			  : Rev 12.12.13 入力ﾘｾｯﾄ押下時の店舗名ﾘｽﾄが表示されないﾊﾞｸﾞ修正
'*			  :				 ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正		by 高木					by 高木
'*			  : Rev 18.6.19  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'*			  : Rev 18.6.26  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 文言修正 by tamura
'************************************************************************
Dim xIdx
Dim xSql 
Dim xstrTemp()
Dim xintTemp
Dim xstrDefDate
dim xTemp
Dim	xintDefY       'デフォルト値（年）
Dim	xintDefM       'デフォルト値（月）
Dim	xintDefD       'デフォルト値（日）

	' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aplngKigyoCnt,0,0,1,2)	'Java配列セット
	call csChgSecondListValue

	'M_企業修正より初期日付情報を取得
	xSql = "Select isnull(店舗売上初期日付,0) "
	xSql = xSql & " From M_企業修正 "
	xSql = xSql & " Where 企業CD=" & apFcOwnerKigyoCd & "" 
	
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar660")
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		xTemp = 0
	
	case SQL_SUCCESS
		if xstrTemp(0,0) = "" then
			xTemp = 0
		else
			xTemp = xstrTemp(0,0)
		end if
	end select
	
	'初期表示日付を算出
	xstrDefDate = Format(DateAdd("d",-1*cint(xTemp),apstrSysDate),"yyyy/mm/dd")

	'対象期間 デフォルト値	
	xintDefY = cint(DatePart("yyyy",xstrDefDate))
	xintDefM = cint(DatePart("m",xstrDefDate))
	xintDefD= cint(DatePart("d",xstrDefDate))
%>

<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
				  asjGetCookie();afGetYoubi_Start();afGetYoubi_End();asWindowChk();asOnChangeSelKigyo();">
	
	<form action="../gar660/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<table ALIGN="center" WIDTH="430px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
<!--対象期間 開始日デフォルト;月初(決算日より)-->
		<td WIDTH="20%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象日付</font>
		</td>
		<td noWrap HEIGHT="22px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">	
			<select size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>
		<% for xIdx = datepart("yyyy",apstrSysDate)-2 to  datepart("yyyy",apstrSysDate)	%>
			<% if ( xIdx = xintDefY) then	%>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>
		<% next %>
			</select> 年 
		<select size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = xintDefM ) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 月 	
			<select size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
		<% for xIdx = 1 to 31 %>
			<% if (xIdx = xintDefD ) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 日
			<font id='idYoubi_Start'></font>&nbsp;～</br> 
<!--対象期間 終了日デフォルト;システム日付-->
			<select size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>
		<% for xIdx = datepart("yyyy",apstrSysDate)-2 to  datepart("yyyy",apstrSysDate)	%>
			<% if (xIdx = xintDefY) then	%>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 年 
			<select size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = xintDefM) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 月
			<select size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
		<% for xIdx = 1 to 31 %>
			<% if (xIdx = xintDefD) then %>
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
			onclick="asWindowChk();reset();asjGetCookie();
					 csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
					 afGetYoubi_Start();afGetYoubi_End();return false;">
		</td>
	</tr>
<!--企業-->
	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select size="1" id="KigyoCdList" name="selKigyo" style="WIDTH:100%" align="left"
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
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<TABLE align="center" width="100%" border="0" cellspacing="0" cellpadding="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">			
			<TR>
				<TD width="80%">
					<SELECT name="selTenpo" style="WIDTH:100%" multiple size="3">
						<OPTION selected value="NOSELECT">選択無し</option>
					</SELECT>
				</TD>
				<TD width="20%" align="center">
					<INPUT type="button" value="店舗検索" style="WIDTH: 100px" name="btnSearchTenpo"
						   onclick="asOnClickSearchTenpo(<%=apFcOwnerKigyoCd%>,'<%=apstrKitenbi%>')">
				</TD>
			</TABLE>
			</TR>
		</td>
	</tr>
<!--出力ﾌｫｰﾏｯﾄ-->
	<tr height="22px">
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力ﾌｫｰﾏｯﾄ</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoFormat" id="rdoFormat_0" value="0" onclick="hidFormat.value=this.value" checked>
				<label for="rdoFormat_0">全て</label>
			<input type="radio" name="rdoFormat" id="rdoFormat_1" value="1" onclick="hidFormat.value=this.value">
				<label for="rdoFormat_1">No.1</label>
			<input type="radio" name="rdoFormat" id="rdoFormat_2" value="2" onclick="hidFormat.value=this.value">
				<label for="rdoFormat_2">No.2</label>
			<input type="hidden" name="hidFormat" value="0" >
		</td>
	</tr>
<!--出力区分-->
	<tr height="22px">
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力区分</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoOutKbn" id="rdoOutKbn_0" value="0" onclick="hidOutKbn.value=this.value" checked>
				<label for="rdoOutKbn_0">集計データ</label>
			<input type="radio" name="rdoOutKbn" id="rdoOutKbn_1" value="1" onclick="hidOutKbn.value=this.value">
				<label for="rdoOutKbn_1">日別データ</label>
			<input type="hidden" name="hidOutKbn" value="0" >
		</td>
	</tr>
<!--人件費率計算-->
	<tr height="22px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">人件費率計算</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoJinkenhiritsuKeisan" id="rdoJinkenhiritsuKeisan_0" value="0" onclick="hidJinkenhiritsuKeisan.value=this.value" checked>
				<label for="rdoJinkenhiritsuKeisan_0">売上(税抜)</label>
			<input type="radio" name="rdoJinkenhiritsuKeisan" id="rdoJinkenhiritsuKeisan_1" value="1" onclick="hidJinkenhiritsuKeisan.value=this.value">
				<label for="rdoJinkenhiritsuKeisan_1">売上(税込)</label>
			<input type="hidden" name="hidJinkenhiritsuKeisan" value="0" >
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidShiireKingaku" value="1" >　<%'店舗金額使用%>
	<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = apFcOwnerKigyoCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionID %>">
	<input type="hidden" name="hidDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidTenpoKbn" value="1">		
	<input type="hidden" name="hidScreenId" value="1">
	<input type="hidden" name="hidAllKigyoTenpoCd" value="<%=apstrAllKigyoTenpoCd%>">

	</form>
	</body>

	</html>
<%

End Sub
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
'*  更新履歴　　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*          　　: 2009/07/13 Ver 002 『選択なし』追加  by 鈴木
'************************************************************************
Dim xSql 
Dim xIdx
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	'************************* upd-start Ver002 By 鈴木 『選択なし』追加
	'xSql = "SELECT M_企業.企業CD, M_企業.企業略称 FROM M_企業"
	'xSql = xSql & " INNER JOIN "
	'xSql = xSql & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	'xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD "
	'xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	'xSql = xSql & " ORDER BY M_企業.企業CD" 
	xSql = ""
	xSql = xSql & "SELECT 0 AS 企業CD"
	xSql = xSql & "     , '選択なし' AS 企業略称"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_企業.企業CD AS 企業CD"
	xSql = xSql & "     , M_企業.企業略称 AS 企業略称"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd
	xSql = xSql & "       ) FC_店舗"
	xSql = xSql & "    ON M_企業.企業CD = FC_店舗.企業CD "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	'************************* upd-end   Ver002 By 鈴木 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aplngKigyoCnt,apstrKigyoData,false)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			call asDisplayMsg(3)
			exit function
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar641")
			call asDisplayMsg(99)
			exit function
	end select
	
	afGetKigyoM = true	'戻値セット

end function

function afGetTenpoM()
'************************************************************************
'*  関数名　　: afGetTenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*          　: 2009/06/05 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
Dim xSql	
Dim xIdx
	
	afGetTenpoM = false		'戻り値初期化
	
	'************************* add-start Ver002 By 鈴木 閉店店舗対応
	Dim xTemp
	Dim xTempData()
	Dim apstrTempDay
	Dim apstrMonth
	Dim agstrDateF
	Dim agstrDateT
	'本日月度の最終日取得(決算日より求める)
	xSql = ""
	xSql = xSql & "SELECT 決算日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & apFcOwnerKigyoCd
	Select Case cfMkArraySearchData(xSql, xTemp, xTempData, False)
		Case SQL_NG
			'エラー
			call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar660")
			agintError = 99
			Exit Function
	End Select
	apstrTempDay = cfSetDatetime
	Call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
	Call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),agstrDateF,agstrDateT) '月度開始日取得
	apstrKitenbi = agstrDateF
	'************************* add-end   Ver002 By 鈴木	
	
	'************************* upd-start Ver003 By 鈴木 企業選択なしに対応する店舗を追加
	xSql = ""
	xSql = xSql & "SELECT 0 AS 企業CD"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd 
	xSql = xSql & "   AND 店舗区分 = 0 "
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd 
	xSql = xSql & "   AND 店舗区分 = 0 "
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	xSql = xSql & " ORDER BY 1,2 "
	'xSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗 "
    ''************************* add-start Ver002 By 鈴木 閉店店舗対応
	'xSql = xSql & "  LEFT JOIN"
	'xSql = xSql & "       M_店舗詳細"
	'xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	'xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	'xSql = xSql & "  LEFT JOIN"
	'xSql = xSql & "       M_企業修正"
	'xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	''************************* add-end   Ver002 By 鈴木
	'xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd 
	'xSql = xSql & "   AND 店舗区分=0 "
	''************************* add-start Ver002 By 鈴木 閉店店舗対応
	'xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	'xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	'xSql = xSql & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	''************************* add-end   Ver002 By 鈴木
	'xSql = xSql & " ORDER BY 1,2 "
	'************************* upd-end   Ver003 By 鈴木 	
    

	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aplngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar641")
		call asDisplayMsg(99)
		exit function
	end select
	
	'全抽出企業CD+店舗CD格納
	'************************* upd-start Ver003 By 鈴木 企業選択なしに対応する店舗を追加
	'for xIdx = 0 to aplngTenpoCnt-1
	'	if xIdx = 0 then
	'		apstrAllKigyoTenpoCd = right("0000000" & cstr(apstrTenpoData(0,xIdx)),8) & right("000" & cstr(apstrTenpoData(1,xIdx)),4)
	'	else
	'		apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ", " & right("0000000" & cstr(apstrTenpoData(0,xIdx)),8) & right("000" & cstr(apstrTenpoData(1,xIdx)),4)
	'	end if 
	'next
	apstrAllKigyoTenpoCd = ""
	For xIdx = 0 To aplngTenpoCnt-1
		If CStr(apstrTenpoData(0,xIdx)) <> "0" Then
			If apstrAllKigyoTenpoCd <> "" Then
				apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ", "
			End If
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & Right("0000000" & CStr(apstrTenpoData(0,xIdx)),8) & Right("000" & CStr(apstrTenpoData(1,xIdx)),4)
		End If
	Next
	'************************* upd-end   Ver003 By 鈴木 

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
'*  更新履歴　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar660/error.asp?errorCd=<% = xErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>