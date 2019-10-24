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
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴	　　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
Const P_CON_MAX_TENPO_NUM = 200

'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
Dim agstrDefYear				'システム日付-xTemp日(年)
Dim agstrDefMonth				'システム日付-xTemp日(月)
Dim agstrDefDay					'システム日付-xTemp日(日)

call csSetCookie
call csGetCookie

	'■ 変数宣言
	Dim aplngOwnerKigyoCd	'FCオーナー企業コード(ﾛｸﾞｲﾝ企業)
	Dim apstrDefYMD			'初期年月日
	'企業データ
	Dim apstrGetudo
	Dim apstrKitenbi
	'企業選択用データ
	Dim apstrKigyoData()	'企業データ配列
	Dim aplngKigyoCnt		'企業データ件数
	Dim apstrAllKigyoCd		'全抽出企業データ
	'店舗選択用データ
	Dim apstrTenpoData()	'店舗データ配列
	Dim aplngTenpoCnt		'店舗データ件数
	Dim apstrAllKigyoTenpoCd'全抽出店舗データ
	
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ

	Dim apblnFlgLinked		'他PGからの遷移フラグ

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	var apFlg;
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;}
	if (subWin.closed){
		return true;}
	else{
		subWin.close();}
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

//クッキー保存
function asjSetCookie(){
		
	//表示順
	if (frmKensaku.rdoSort[0].checked == true){
		csSetCookie('Sort',frmKensaku.rdoSort[0].value);
	}
	if (frmKensaku.rdoSort[1].checked == true){
		csSetCookie('Sort',frmKensaku.rdoSort[1].value);
	}
	if (frmKensaku.rdoSort[2].checked == true){
		csSetCookie('Sort',frmKensaku.rdoSort[2].value);
	}

	//総売・純売
	if (frmKensaku.rdoUriage[0].checked == true){
		csSetCookie('Uriage',frmKensaku.rdoUriage[0].value);
	}
	if (frmKensaku.rdoUriage[1].checked == true){
		csSetCookie('Uriage',frmKensaku.rdoUriage[1].value);
	}
	
	//検索
	if (frmKensaku.rdoSearch[0].checked == true){
		csSetCookie('Search',frmKensaku.rdoSearch[0].value);
	}
	if (frmKensaku.rdoSearch[1].checked == true){
		csSetCookie('Search',frmKensaku.rdoSearch[1].value);
	}
}

//クッキー保存値取得
function asjGetCookie(){

	var xSort = csGetCookie("Sort");
	if (xSort == ""){xSort = 1;}
	if (xSort == "0"){xSort = 1;}
	frmKensaku.rdoSort[parseInt(xSort-1)].checked = true;

<%if trim(Request("hidUriage")) = "" then%>	
	var xUriage = csGetCookie("Uriage");
	if (xUriage == ""){xUriage = 1;}
	frmKensaku.rdoUriage[parseInt(xUriage-1)].checked = true;
<% end if %>

	var xSearch = csGetCookie("Search");
	if (xSearch == ""){xSearch = 1;}
	frmKensaku.rdoSearch[parseInt(xSearch-1)].checked = true;
	frmKensaku.hidJoken.value = parseInt(xSearch)-1;

}

// 企業/店舗の自動選択
function asjKigyoAutoSel(){
	var i;
	var xDefKigyoCd = frmKensaku.hidDefKigyoCd.value;
	var xDefTenpoCd = frmKensaku.hidDefTenpoCd.value;
	// 初期企業を選択
	for (i=0; i<frmKensaku.selKigyo.length; i++) {
		if (frmKensaku.selKigyo[i].value == xDefKigyoCd) {
			frmKensaku.selKigyo[i].selected = true;
			break;
		}
	}
	
	// 店舗セレクトボックスを更新
	csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
	for (i=0; i<frmKensaku.selTenpo.length; i++) {
		if (frmKensaku.selTenpo[i].value == xDefTenpoCd) {
			frmKensaku.selTenpo[i].selected = true;
		}else{
			frmKensaku.selTenpo[i].selected = false;
		}
	}
}

//検索条件チェック
function asCheckSearch(){
	var i;
	var tenpoCnt;
	var flgNoSelect;
	
	tenpoCnt = 0;
	flgNoSelect = false;
	//選択店舗数を数える
	if (frmKensaku.selTenpo != undefined) {
		for (i=0; i<frmKensaku.selTenpo.length; i++) {
			if (frmKensaku.selTenpo.options[i].selected == true) {
				//選択されている店舗
				if (frmKensaku.selTenpo.options[i].value == 'NOSELECT') {
					//選択無しが選択されている場合
					flgNoSelect = true;
					i = frmKensaku.selTenpo.length
					tenpoCnt = frmKensaku.selTenpo.length
				} else {
					tenpoCnt = tenpoCnt + 1;
				}
			}
		}
		//選択可能店舗数をオーバーしていないかチェック
		if (tenpoCnt > <% = P_CON_MAX_TENPO_NUM%>) {
			alert('選択可能な店舗数をオーバーしています。');
			return false;
		}
	}
	
	return true;
}

//-->
</script>

</head>

<%
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'親子セレクトボックス
	Call csChgSecondListValue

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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
		
	'引継ぎ値を取得
	apblnFlgLinked = Trim(CStr(Request("hidPhase"))) = "1"
	aplngOwnerKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の企業データ取得
	If (afGetKigyo = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
Dim apstrSql				'SQL文字列
Dim apintKensu				'件数
Dim apstrData()				'決算ﾃﾞｰﾀ
Dim xTemp
Dim xCol
Dim xDateFrom
Dim xDateTo
Dim xTo
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngOwnerKigyoCd 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(Err.Number,"afGetHiduke(kensaku.asp):" & Err.Description, "【SQL】" & apstrSql, " gar211")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ

	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo, agstrKessanD, agintGetudoFlg, apstrKitenbi, xTo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	if Request("hidNendo")<>"" then
		agstrNendo = Request("hidNendo")
		call csChangeNendo(agstrNendo,cint(agstrKessanM),cint(agstrKessanD),agintNendoFlg,agintGetudoFlg,xDateFrom,xDateTo)
		call csGetGetudo(xDateFrom,agstrKessanD,agintGetudoFlg,agstrDefMonth)
		agstrDefYear = agstrNendo
		afGetHiduke = true
		exit function
	end if
	
	
	'初期表示日付を算出
	xCol = 5
	
	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrData(xCol,0)
	end if
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	afGetHiduke = true

End function
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　    : FCｻﾞｰ企業を検索
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoR(aplngOwnerKigyoCd, apstrKitenbi, 0, aplngKigyoCnt, apstrKigyoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gar211")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
			Exit Function
			
	End Select
	
	'全取得企業CDのCSVを生成
	apstrAllKigyoCd = ""
	For xIdx = 0 To aplngKigyoCnt-1
		If CLng(Trim(CStr(apstrKigyoData(0,xIdx)))) > 0 Then
			If apstrAllKigyoCd <> "" Then
				apstrAllKigyoCd = apstrAllKigyoCd & ","
			End If
			apstrAllKigyoCd = apstrAllKigyoCd & CStr(apstrKigyoData(0,xIdx))
		End If
	Next
	
	'正常終了
	afGetKigyo = True
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 成功 ⇒ True、失敗 ⇒ False
'*  備考　　　:
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
	Dim xSql
	Dim xIdx

	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoR(aplngOwnerKigyoCd, apstrKitenbi, 0, aplngTenpoCnt, apstrTenpoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gar211")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 2
			Exit Function
			
	End Select
	
	'全取得企業CD+店舗CDのCSVを生成
	apstrAllKigyoTenpoCd = ""
	For xIdx = 0 To aplngTenpoCnt-1
		If CLng(Trim(CStr(apstrTenpoData(0,xIdx)))) > 0 Then
			If apstrAllKigyoTenpoCd <> "" Then
				apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ","
			End If
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & Right("0000000" & CStr(apstrTenpoData(0,xIdx)),8) & Right("000" & CStr(apstrTenpoData(1,xIdx)),4)
		End If
	Next
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(apstrKigyoData, cgintFirst)				'配列セット(企業)
	Call csMoveArray(apstrTenpoData, cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS,aplngKigyoCnt,0,0,1,2)	'Java配列セット

	'正常終了
	afGetTenpo = True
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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
Dim xstrChgTenpo
Dim aplngIdx  
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim xOnload

Dim xlngDfKigyo		'初期選択企業CD
Dim xlngDfTenpo		'初期選択店舗CD

	If apblnFlgLinked Then
		'店舗別予算実績表からリンク時
		xlngDfKigyo   = CLng(Left(Trim(CStr(Request("hidTenpoCd"))), 8))
		xlngDfTenpo   = CStr(Request("hidTenpoCd"))
	else
		'通常起動時
		xlngDfKigyo   = 0
	End If

	apintYear_First = DatePart("yyyy",agstrGetudo) - URIAGE_YEARRANGE
	apintYear_Last = DatePart("yyyy",agstrGetudo)
	
	if Request("hidTenpoCd")<>"" then
		xOnload="frmCommand.submit();"
	end if	
	
	'店舗セレクトボックスの生成処理
	xstrChgTenpo = "csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);"

%>
<!--HTML本文開始-->

<body onload = "<%=xstrChgTenpo%>asjGetCookie();<%If apblnFlgLinked Then Response.Write("asjKigyoAutoSel();parent.asjAutoLoad();ajInText(0);") Else Response.Write("ajInText(frmKensaku.hidJoken.value);") End If%>"onunload="asWindowChk();">

	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
		<td WIDTH="20%" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="3" nowrap>
			<font color="white">検索条件</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoSort" checked>月順
			<input type="radio" value="2" name="rdoSort">客数順
			<input type="radio" value="3" name="rdoSort">金額順</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="25%">
			<input type="button" value="入力リセット" style="WIDTH:100%" id="reset1" name="btnReset" onclick="reset();asjGetCookie();ajInText(frmKensaku.hidJoken.value);<%=xstrChgTenpo%>"></td></tr>	
	<tr height="25px">
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="3">
	<% if Request("hidTenpoCd") = empty then %>
			<input type="radio" value="1" name="rdoUriage" onclick="hidUriageF.value=0" checked >純売上
			<input type="radio" value="2" name="rdoUriage" onclick="hidUriageF.value=1" >総売上
	<% else %>
		<% if Request("hidUriage") = 0 then %>
			<input type="radio" value="1" name="rdoUriage" onclick="hidUriageF.value=0" checked >純売上
			<input type="radio" value="2" name="rdoUriage" onclick="hidUriageF.value=1" >総売上
		<% else %>
			<input type="radio" value="1" name="rdoUriage" onclick="hidUriageF.value=0" >純売上
			<input type="radio" value="2" name="rdoUriage" onclick="hidUriageF.value=1" checked >総売上
		<% end if %>
	<% end if %>		
			<input type="hidden" name="hidUriageF" value="0">
			</td></tr>
	
	<tr height="25px">
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="3">
			<input type="radio" value="1" name="rdoSearch" checked
				onclick="hidJoken.value=0;ajInText(0);">年度
			<input type="radio" value="2" name="rdoSearch" 
				onclick="hidJoken.value=1;ajInText(1);">月度
			<input type="hidden" name="hidJoken"></td></tr>
	<tr height="25px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white" id="idHed"></font></td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idNengatu">
		</td>
	</tr>
	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select size="1" id="KigyoCdList" name="selKigyo" style="width:100%" align="left"
				    onchange="<%=xstrChgTenpo%>;asOnChangeSelKigyo();">
				<%Call csMakeList(apstrKigyoData,0,1,Null,False,aplngKigyoCnt)%>
			</select>
		</td>
	</tr>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<%	if apblnFlgLinked then		'予算実績表(店舗別)からﾘﾝｸ時 %>
				<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
					<option value="NOSELECT">選択無し</option>			
				</select>
			<%  else										'ﾒﾆｭｰから起動時 %>
				<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
					<option value="NOSELECT" selected>選択無し</option>			
				</select>
			<%  end if %>
			</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="asOnClickSearchTenpo(<%=aplngOwnerKigyoCd%>,'<%=apstrKitenbi%>')">
		</td>
	</tr>
		
		<!--店舗でﾛｸﾞｲﾝ時-->
		<input type="hidden" name="hidTenpoData" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetsudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<!--予算実績表(店舗別)からのﾘﾝｸ用-->
		<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
		<input type="hidden" name="hidNendo" value="<% = Request("hidNendo") %>">
		<input type="hidden" name="hidUriage" value="<% = Request("hidUriage") %>">
		<input type="hidden" name="hidDay" value="<% = Request("hidDay") %>">
		<input type="hidden" name="hidPROCID"   value="<%= Right(Session("PROCID"),1) %>">
	<input type="hidden" name="hidKigyoCd"    value="<% = aplngOwnerKigyoCd %>">
	<input type="hidden" name="hidAllKigyoCd" value="<% = apstrAllKigyoCd%>">
	<input type="hidden" name="hidAllKigyoTenpoCd" value="<% = apstrAllKigyoTenpoCd%>">
	<input type="hidden" name="hidDefKigyoCd"      value="<% = xlngDfKigyo%>">
	<input type="hidden" name="hidDefTenpoCd"      value="<% = xlngDfTenpo%>">
		
	</form>
	<form action="../gar210/command_input.asp" method="POST" name="frmCommand" onsubmit="return false" target="fraCommand">
		<input type="hidden" name="hidOnload" value="afPreview(1);">
	</form>
	</table>

	
<script Language="JavaScript">
<!--
function ajInText(pjIdx){
var xjHTML;

	xjHTML = "<select size='1' name='Taisho_Year' style='HEIGHT: 20px; WIDTH: 55px'>";
	if (pjIdx==0){
		idHed.innerText="対象年"
		<% for aplngIdx = apintYear_First to apintYear_Last
			if clng(agstrDefYear) = aplngIdx then %>
			xjHTML = xjHTML + "<option value='<% = aplngIdx %>' selected><%=aplngIdx%></option>";
			<%	else	%>
			xjHTML = xjHTML + "<option value='<% = aplngIdx %>'><%=aplngIdx%></option>";
			<%	end if %>
		<%	next %>	
		xjHTML = xjHTML + "</select>&nbsp;年度";
	}else{
		idHed.innerText="対象年月"
		<%	for aplngIdx = apintYear_First to apintYear_Last
			if clng(left(agstrDefMonth,4)) = aplngIdx then %>
			xjHTML = xjHTML + "<option value='<% = aplngIdx %>' selected><%=aplngIdx%></option>";
			<%	else%>
			xjHTML = xjHTML + "<option value='<% = aplngIdx %>'><%=aplngIdx%></option>";
			<%	end if %>
		<%	next %>	
			
		xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
		xjHTML = xjHTML + "<select name='Taisyo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' >";
		<%	for aplngIdx = 1 to 12 
			if cint(right(agstrDefMonth,2)) = aplngIdx then %>
			xjHTML = xjHTML + "<option value='<% = right("00" & aplngIdx,2) %>' selected><%=aplngIdx%></option>";
			<%	else	%>
			xjHTML = xjHTML + "<option value='<% = right("00" & aplngIdx,2) %>'><%=aplngIdx%></option>";
			<% end if %>
		<%	next %>			
		xjHTML = xjHTML + "</select>&nbsp;月度 ～12ヶ月";
	}
	idNengatu.innerHTML=xjHTML;
}	
//-->
</script>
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
'*  更新履歴　: 2010/03/12 Rev 10.3.12 新規作成  by 宮本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar210/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script Language="JavaScript">
<!--

//店舗チェック
function afTenpoChk()
{

	var apSelCnt = 0;
	//選択無しが選択されていないか？
	if (frmKensaku.selTenpo[0].selected == true) {
		alert("検索を選択した場合は、1店舗のみ指定してください")
		return false;
	}  
	
	if (frmKensaku.selTenpo.selectedIndex==-1){
		alert("店舗を選択してください")
		return false;
	}

	var i;
	var tenpoCnt;
	var flgNoSelect;
	
	tenpoCnt = 0;
	flgNoSelect = false;
	//複数店舗指定されていないか、選択店舗数を数える
	if (frmKensaku.selTenpo != undefined) {
		for (i=0; i<frmKensaku.selTenpo.length; i++) {
			if (frmKensaku.selTenpo.options[i].selected == true) {
				//選択店舗数カウントアップ
				tenpoCnt = tenpoCnt + 1;
				if (tenpoCnt > "1") {
					alert("検索を選択した場合は、1店舗のみ指定してください")
					return false;
				}				
			}
		}
	}
	
	return true;
}
//店舗チェック
function afTenpoSelectChk()
{
	if (frmKensaku.selTenpo.selectedIndex==-1){
		alert("店舗を選択してください")
		return false;}
	return true	
}
//-->
</script>
