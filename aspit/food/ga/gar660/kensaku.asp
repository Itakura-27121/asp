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
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*          　　　: 2009/06/05 Rev 9.6.5 店舗検索ポップアップを追加
'*          　　　:                      日別データ出力に対応
'*          　　　:                      閉店店舗対応 By 鈴木
'*				  : Rev 12.12.13 SVRﾛｸﾞｲﾝ時、店舗検索画面にて常に検索ﾃﾞｰﾀなしとなるﾊﾞｸﾞ修正
'*				  :				 ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正					by 高木
'*				  : Rev 18.6.19  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'*				  : Rev 18.6.26  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 文言修正 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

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
		alert("未来日付の入力はできません");
		return false;
	}
	
	//日別データ時、店舗複数選択不可
	if (frmKensaku.selTenpoFlg.value == "1") {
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
	var xrdoShiireKingaku = csGetCookie("RdoShiireKingaku");
	var xrdoOutKbn = csGetCookie("RdoOutKbn");
	var xrdoJinkenhiritsuKeisan = csGetCookie("RdoJinkenhiritsuKeisan");
	
	// 出力ﾌｫｰﾏｯﾄ
	if (xrdoFormat==""){xrdoFormat=1}
	frmKensaku.rdoFormat[xrdoFormat].checked = true;
	frmKensaku.hidFormat.value = xrdoFormat;
	// 仕入金額
	if (xrdoShiireKingaku==""){xrdoShiireKingaku=0}
	if (frmKensaku.rdoShiireKingaku!=null){
		frmKensaku.rdoShiireKingaku[xrdoShiireKingaku].checked = true;
		frmKensaku.hidShiireKingaku.value = xrdoShiireKingaku;
	}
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
	csSetCookie("RdoShiireKingaku",frmKensaku.hidShiireKingaku.value);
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

-->
</script>

</head>

<%
	'クッキー関数呼び出し
	Call csGetCookie
	Call csSetCookie
	'変数宣言
	Dim aglngKigyoCd				'所属企業コード
	Dim aglngTenpoCd				'所属店舗コード
	Dim agstrSessionID				'セッションID
	Dim agstrPrcID                  'プロシージャID（GAR640;通常 or GAR643;SVR）
	Dim apstrKitenbi				'基点日

	Dim agvalTblData()				'検索結果データ
	Dim agvalTblCnt					'検索結果件数

	Dim agintError					'エラー処理コード
	Dim agstrSysDate				'システム日付
	Dim agintTenpoKbn				'店舗区分（0:店舗 1:本部 2:配送部門）
	Dim apintTenpoTanka             '店舗単価フラグ（0;店舗単価不使用　1;店舗単価使用）

	Dim agstrAllTenpoCd
	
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
'*  更新履歴　　　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'************************************************************************
	
	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	agstrPrcID     = Session("PROCID")   '（GAR660;通常 or GAR663;SVR）
	
	'システム日付取得
	agstrSysDate=cfSetDatetime

	'店舗区分取得（0:店舗 1:本部 2:配送部門）
	if (agstrPrcID = "GAR660") then
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'本部またはSVRにてログイン時
	if  (agintTenpoKbn = "1") or (agstrPrcID = "GAR663")then
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
		
	end if

	'HTML作成
	call asEditHTML
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*			　: Rev 12.12.13 SVRﾛｸﾞｲﾝ時、店舗検索画面にて常に検索ﾃﾞｰﾀなしとなるﾊﾞｸﾞ修正
'*			  :				 ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正					by 高木
'*			  : Rev 18.6.19  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'*			  : Rev 18.6.26  No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 文言修正 by tamura
'************************************************************************
Dim xIdx
Dim xSql 
Dim xstrTemp()
Dim xintTemp
dim xTemp
Dim xstrDefDate
Dim	xintDefY       'デフォルト値（年）
Dim	xintDefM       'デフォルト値（月）
Dim	xintDefD       'デフォルト値（日）
	

	'M_企業修正より初期日付情報を取得
	xSql = "Select "
	if agintTenpoKbn = "1" then             '本部
		xSql = xSql & " isnull(売上初期日付,0) "
	else									'店舗
		xSql = xSql & " isnull(店舗売上初期日付,0) " 
	end if	
	xSql = xSql & " From M_企業修正 "
	xSql = xSql & " Where 企業CD=" & aglngKigyoCd & "" 
	
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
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
	xstrDefDate = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")

	'対象期間 デフォルト値	
	xintDefY = cint(DatePart("yyyy",xstrDefDate))
	xintDefM = cint(DatePart("m",xstrDefDate))
	xintDefD= cint(DatePart("d",xstrDefDate))
%>

<!--HTML本文開始-->
<BODY onload="asjGetCookie();afGetYoubi_Start();afGetYoubi_End();asWindowChk();">

<FORM action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<TABLE align="center" height="100%" width="100%">
	<TR><TD>
	<TABLE ALIGN="center" WIDTH="530px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<!--対象期間-->
	<TR>
		<TD WIDTH="18%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象日付</font>
		</TD>
		<TD noWrap HEIGHT="22px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">	
			<!--対象期間 開始日デフォルト;月度開始日(決算日より)-->
			<SELECT size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>
			<%For xIdx = datepart("yyyy",agstrSysDate)-2 To  datepart("yyyy",agstrSysDate)	%>
				<%If ( xIdx = xintDefY) Then%>
				<OPTION value='<%=xIdx%>' selected><%=xIdx%></OPTION>
				<%Else%>
				<OPTION value='<%=xIdx%>'><%=xIdx%></OPTION>
				<%End If%>		
			<%Next%>
			</SELECT> 年 
			<SELECT size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
			<%For xIdx = 1 To 12%>
				<%If (xIdx = xintDefM ) Then%>
				<OPTION value='<%=xIdx%>' selected><%=xIdx%></OPTION>
				<%Else%>
				<OPTION value='<%=xIdx%>'><%=xIdx%></OPTION>
				<%End If%>		
			<%Next%>
			</SELECT> 月 	
			<SELECT size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
			<%For xIdx = 1 To 31 %>
				<%If (xIdx = xintDefD ) Then%>
				<OPTION value='<%=xIdx%>' selected><%=xIdx%></OPTION>
				<%Else%>
				<OPTION value='<%=xIdx%>'><%=xIdx%></OPTION>
				<%End if%>
			<%Next%>
			</SELECT> 日
			<FONT id='idYoubi_Start'></FONT>&nbsp;～</BR> 
			<!--対象期間 終了日デフォルト;システム日付-->
			<SELECT size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>
			<%For xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)	%>
				<%If (xIdx = xintDefY) then	%>
				<OPTION value='<%=xIdx%>' selected><%=xIdx%></OPTION>
				<%Else%>
				<OPTION value='<%=xIdx%>'><%=xIdx%></OPTION>
				<%End If%>		
			<%Next %>
			</SELECT> 年 
			<SELECT size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
			<%For xIdx = 1 To 12%>
				<%If (xIdx = xintDefM) then %>
				<OPTION value='<%=xIdx%>' selected><%=xIdx%></OPTION>
				<%Else%>
				<OPTION value='<%=xIdx%>'><%=xIdx%></OPTION>
				<%End If%>		
			<%Next %>
			</SELECT> 月
			<SELECT size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
			<%For xIdx = 1 to 31 %>
				<%If (xIdx = xintDefD) then %>
				<OPTION value='<%=xIdx%>' selected><%=xIdx%></OPTION>
				<%Else%>
				<OPTION value='<%=xIdx%>'><%=xIdx%></OPTION>
				<%End If%>		
			<%Next %>
			</SELECT> 日
			<FONT id='idYoubi_End'></FONT>
		</TD>
		<TD  WIDTH="20%" align="center" bgcolor="<%=SELL_TABLE_FIELD%>">
			<INPUT align="center" type="button" width="120px" value="入力リセット" name="btnReset" onclick="asWindowChk();reset();asjGetCookie();afGetYoubi_Start();afGetYoubi_End();">
		</TD>
	</TR>
<!--店舗-->
	<%'本部ログイン時 or SVR時のみ店舗セレクトボックス表示%>
	<%If (agintTenpoKbn = "1") Or (agstrPrcID = "GAR663") Then%>
	<TR>
		<TD bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</TD>
		<TD nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<SELECT name="selTenpo" style="WIDTH:100%" multiple size="3">
				<OPTION selected value="NOSELECT">選択無し</OPTION>
				<%For xIdx=0 To agvalTblCnt-1 %>
				<OPTION value="<%= agvalTblData(0,xIdx) %>"><% = agvalTblData(1,xIdx) %></OPTION>
				<%Next%>
			</SELECT>
		</TD>
		<TD nowrap bgcolor="<% = SELL_TABLE_FIELD %>" align="center">
			<%If (agstrPrcID = "GAR663") Then%>
			<INPUT type="button" value="店舗検索" style="WIDTH: 100px" name="btnSearchTenpo" 
				   onclick="asWindowChk();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',0,3,'',undefined,12)">
			<%Else%>
			<INPUT type="button" value="店舗検索" style="WIDTH: 100px" name="btnSearchTenpo" 
				   onclick="asWindowChk();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apstrKitenbi%>',0,0,0,undefined,4)">
			<%End If%>
		</TD>
	</TR>
	<INPUT type="hidden" name="selTenpoFlg" value="1">
	<%Else%>	
	<INPUT type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
	<INPUT type="hidden" name="selTenpoFlg" value="0">
	<%End if%>
<!--出力ﾌｫｰﾏｯﾄ-->
	<TR height="22px">
		<TD bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力ﾌｫｰﾏｯﾄ</font>
		</TD>
		<TD nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoFormat" id="rdoFormat_0" value="0" onclick="hidFormat.value=this.value" checked>
				<label for="rdoFormat_0">全て</label>
			<input type="radio" name="rdoFormat" id="rdoFormat_1" value="1" onclick="hidFormat.value=this.value">
				<label for="rdoFormat_1">No.1</label>
			<input type="radio" name="rdoFormat" id="rdoFormat_2" value="2" onclick="hidFormat.value=this.value">
				<label for="rdoFormat_2">No.2</label>
			<input type="hidden" name="hidFormat" value="0" >
		</TD>
	</TR>
<!--本部単価/店舗単価-->
	<%If (agintTenpoKbn = "1") Or (agstrPrcID = "GAR663") Then%>
		<%If apintTenpoTanka=1 Then%>
		<%'本部ログインまたはSVRで、かつ店舗単価を使用している店舗が存在%>
	<TR height="22px">
		<TD bgcolor="<%= SELL_TABLE_TITLE %>">
			<font color="white">仕入金額</font>
		</TD>
		<TD nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoShiireKingaku" id="rdoShiireKingaku_0" value="0" onclick="hidShiireKingaku.value=this.value" checked>
				<label for="rdoShiireKingaku_0">本部金額</label>
			<input type="radio" name="rdoShiireKingaku" id="rdoShiireKingaku_1" value="1" onclick="hidShiireKingaku.value=this.value">
				<label for="rdoShiireKingaku_1">店舗金額</label>
			<input type="hidden" name="hidShiireKingaku" value="0" >
		</TD>
	</TR>
		<%Else%> 
		<%'店舗単価を使用している店舗なし→本部単価使用%>
	<input type="hidden" name="hidShiireKingaku" value="0" >
		<%End If%>
	<%Else%>
	<%'店舗ログイン時→店舗単価使用%>
	<input type="hidden" name="hidShiireKingaku" value="1" >
	<%End If%>
<!--出力区分-->
	<tr height="22px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>">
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
	</td>
	</tr>
	</table>
	<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
	<input type="hidden" name="hidTenpoTanka" value="<% = apintTenpoTanka %>">
	<input type="hidden" name="hidDate" value="<%=agstrSysDate%>">
	<input type="hidden" name="hidAllTenpoCd" value="<%=agstrAllTenpoCd%>">
</form>

</body>
</html>
<%	
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: ログイン情報の店舗区分取得（0:店舗 1:本部 2:配送部門）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
Dim xSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 FROM M_店舗" _
			 & " WHERE M_店舗.企業CD = " & aglngKigyoCd _
			 & " AND   M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(xSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpoKbn = true
	
End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*          　: 2009/06/05 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
	Dim xSql	'SQL文
	Dim xIdx

	afGetTenpo = false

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
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	Select Case cfMkArraySearchData(xSql, xTemp, xTempData, True)
		Case SQL_NG
			'エラー
			call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
			agintError = 99
			Exit Function
	End Select
	apstrTempDay = cfSetDatetime
	Call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
	Call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),agstrDateF,agstrDateT) '月度開始日取得
	apstrKitenbi = agstrDateF
	'************************* add-end   Ver002 By 鈴木	
	
	'店舗マスタからデータ取得	
	Select Case agstrPrcID
	Case "GAR660"           '通常
		xSql = ""
		xSql = xSql & "SELECT M_店舗.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
		xSql = xSql & "     , M_店舗.FC区分"
		xSql = xSql & "  FROM M_店舗"
		'************************* add-start Ver002 By 鈴木 閉店店舗対応
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗詳細"
		xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業修正"
		xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		'************************* add-end   Ver002 By 鈴木
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		'************************* add-start Ver002 By 鈴木 閉店店舗対応
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
		xSql = xSql & "   AND M_店舗.店舗区分 = 0"
		'************************* add-end   Ver002 By 鈴木
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       M_店舗.店舗CD"
		
	Case "GAR663"           'SVR
		xSql = ""
		xSql = xSql & "SELECT right('0000000' + convert(varchar,M_店舗.企業CD),8) +  right('000' + convert(varchar,M_店舗.店舗CD),4)"
		xSql = xSql & "     , CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
		xSql = xSql & "            THEN M_店舗.店舗名称 "
		xSql = xSql & "            ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')'"
		xSql = xSql & "        END "
		xSql = xSql & "     , CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
		xSql = xSql & "            THEN 0 "
		xSql = xSql & "            ELSE M_店舗.企業CD "
		xSql = xSql & "        END AS ORD企業CD"
		xSql = xSql & "     , M_店舗.FC区分" 
		xSql = xSql & "  FROM M_店舗 "
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_SVR担当店舗 "
		xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_企業 "
		xSql = xSql & "    ON M_企業.企業CD = M_SVR担当店舗.企業CD"
		'************************* add-start Ver002 By 鈴木 閉店店舗対応
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗詳細"
		xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業修正"
		xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		'************************* add-end   Ver002 By 鈴木
		xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "'"
		'************************* add-start Ver002 By 鈴木 閉店店舗対応
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
		xSql = xSql & "   AND M_店舗.店舗区分 = 0"
		'************************* add-end   Ver002 By 鈴木
		xSql = xSql & " ORDER BY  "
		xSql = xSql & "       ORD企業CD"
		xSql = xSql & "     , M_店舗.店舗CD"
	End Select
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	
	apintTenpoTanka = 0
	for xIdx = 0 to agvalTblCnt-1
		'全抽出店舗格納
		if xIdx = 0 then
			agstrAllTenpoCd = agvalTblData(0,xIdx)
		else
			agstrAllTenpoCd =  agstrAllTenpoCd & ", " & agvalTblData(0,xIdx)
		end if
		
		'FC区分=1の店舗があるかﾁｪｯｸ
		if agvalTblData(2,xIdx) = "1" then
			apintTenpoTanka = 1
		end if
	next
	
	afGetTenpo = true
	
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
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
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