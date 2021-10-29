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
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        : FCジー機能
'*  更新履歴    : 2010/03/22 Rev10.3.22 新規作成 by 宮本
'*              : Rev 21.10.28 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	

var popHelp;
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
	if (popHelp==null){
		return true;
	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();
	}

}

function afGetCookie() {
	var xIdx;
	var apintKensu = csGetCookie("DefaultKensu");// 表示件数
	var apintShutsuryokuJun = csGetCookie("DefaultType");//検索条件 
	var apintCodeOutput = csGetCookie("DefaultOut");// ｺｰﾄﾞ出力
	var apintFormat = csGetCookie("DefaultSize");// ﾌｫｰﾏｯﾄ
	var apstrFormat;
	
	// 表示件数
	if(apintKensu == ""){apintKensu = 10;}
	if (document.frmKensaku.selKensu[apintKensu] != undefined) {
		document.frmKensaku.selKensu[apintKensu].selected = true;
	}
	
	// ｺｰﾄﾞ出力
	if(apintCodeOutput == ""){apintCodeOutput = 0;}
	for(xIdx = 0; xIdx < document.frmKensaku.rdoCodePrn.length; xIdx++) {
		if(document.frmKensaku.rdoCodePrn[xIdx].value == apintCodeOutput) {
			document.frmKensaku.rdoCodePrn[xIdx].checked = true;
			document.frmKensaku.hidCodeOutput.value = apintCodeOutput;
		}
	}
	// ﾌｫｰﾏｯﾄ
	if(apintFormat == ""){apintFormat = 1;}
	if(apintFormat == 1){
		apstrFormat = 'A4';
	}else{
		apstrFormat = 'B4';
	}
	for(xIdx = 0; xIdx < document.frmKensaku.rdoSize.length; xIdx++) {
		if(document.frmKensaku.rdoSize[xIdx].value == apstrFormat) {
			document.frmKensaku.rdoSize[xIdx].checked = true;
			document.frmKensaku.hidFormat.value = apintFormat;
		}
	}
}

function ajPop()
{
var url
var option

	asWindowChk();
	
	url = '../gmr270/pop.asp?'

	option = 'width=600,height=400,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)
}
//発注分類のリストボックスをクリア
function asSelClear()
{
	frmKensaku.selHacchu[0].selected = true;
	for(var i = 1;i<= frmKensaku.selHacchu.length-1;i++){
		frmKensaku.selHacchu[i].selected = false;
	}		
}

// 入力リセットボタン押下処理
function afReset()
{
	frmKensaku.reset();
	frmKensaku.hidReset.value=1;	
	asSetKensu();
}

//店舗検索
function asOnClickSearchTenpo(vKigyoCd, vKitenbi)
{
	asWindowChk();
	var jKigyouCd = frmKensaku.selKigyoList.options[frmKensaku.selKigyoList.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWin_select('frmKensaku.selTenpoList', vKigyoCd, vKitenbi, '', <%=Right(Session("PROCID"),1)%>,jKigyouCd,undefined,12)
}

//-->

</script>
</head>

<%
	call csGetCookie
	call csSetCookie

Dim apFcOwnerKigyoCd					'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID

Dim agstrHacchuTbl()					'発注分類保存配列
Dim agintHacchuCnt						'発注分類保存配列・件数
Dim agstrTenpoTbl()						'店舗保存配列
Dim agintTenpoCnt						'店舗保存配列・件数
Dim agstrTitleTbl()						'ﾀｲﾄﾙ保存配列
Dim agintTitleCnt						'ﾀｲﾄﾙ保存配列・件数
Dim agintError							'エラー処理コード
Dim apintI								'カウンタ
Dim agstrSql
Dim agintTenpoKbn						'店舗区分
Dim agblnResultFlg						'発注分類検索結果フラグ
Dim agstrGyotaiHacchuTbl()				'業態発注分類保存配列
Dim agintGyotaiHacchuCnt				'業態発注分類保存配列・件数
Dim agstrGyotaiTbl()					'業態保存配列
Dim agintGyotaiCnt						'業態保存配列・件数
Dim agstrKigyoTbl()						'企業保存配列
Dim agintKigyoCnt						'企業保存配列・件数

Dim agstrGyotaiFlg
Dim agstrTenpoFlg
Dim agstrHaccyuFlg
Dim agstrGHaccyuFlg
Dim agstrTitleFlg
Dim xUpIdx

Dim agstrDateG_F					   '決算月

Dim astrReqSelKigyoTenpoCSV			   '企業+店舗CSV(閉店店舗対応)

	'■ 変数宣言
	Dim apstrDefYMD			'初期年月日
	Dim apblnFlgReload		'再読込みフラグ
	Dim aplngReloadKigyoCd	'再読込み企業CD
	'企業データ
	Dim apstrGetudo
	Dim apstrKitenbi
	'企業選択用データ
	Dim apstrKigyoData()	'企業データ配列
	Dim aplngKigyoCnt		'企業データ件数
	Dim apstrAllKigyoCd		'全抽出企業データ
	'店舗選択用データ
'	Dim apstrTenpoData()	'店舗データ配列
	Dim aplngTenpoCnt		'店舗データ件数
	Dim apstrAllKigyoTenpoCd'全抽出店舗データ
	
	'店舗選択用配列/件数
	Dim aparrTenpoDataTbl()
    Dim apintTenpoDataCnt
    Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列

	'業態選択用配列/件数
	Dim aparrGyotaiDataTbl()
    Dim apintGyotaiDataCnt
    Dim apstrGyotaiData		'全業態ｺｰﾄﾞ格納文字列

	call asMain()
	call csOpenTenpoSubWin()
	'データベース接続解除
	call cfCloseDatabase
	'店舗検索呼出
	Call csOpenTenpoSubWin_select

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
Dim apintHaccyuFlg

	'セッションチェック
	if not cfSessionChk then exit sub
	'DB接続
	call cfConnectDatabase
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")
	
	'決算月度取得
	if Not (afGetHiduke()) then
		call asErrorHTML
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if not(afGetKigyo()) then
		call asErrorHTML
		exit sub
	end if

	'再読込みフラグ
	apblnFlgReload = False
	If Trim(CStr(Request("selKigyoList"))) <> "" Then
		aplngReloadKigyoCd = CLng(Trim(CStr(Request("selKigyoList"))))
		apblnFlgReload = True
	End If
	
	'店舗マスタより店舗区分取得
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の業態データ取得
	if Not (afGetGyotai()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件のﾀｲﾄﾙﾃﾞｰﾀ取得
	if Not (afGetTitle()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の発注データ取得
	if not (afGetHacchu()) then
		if agintError = 99 then
			call asErrorHTML
			exit sub
		end if
		apintHaccyuFlg = 1
	end if
	
	'検索条件の業態発注データ取得
	if not (afGetGyotaiHacchu()) then
		if agintError = 99 or apintHaccyuFlg = 1 then
			call asErrorHTML
			exit sub
		end if
	end if
	agintError = 0
			
		
		cgstrSecondValueNm	= "valHacchu"										'発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtHacchu"										'発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntHacchu"										'発注分類リスト店舗毎カウント JAVA格納配列名
		Call csMoveArray(aparrTenpoDataTbl,cgintFirst)				'配列セット(店舗)
		call csMoveArray(agstrHacchuTbl,cgintSecond)								'配列セット(発注分類)
		call csMakeSecondArray(agstrHaccyuFlg,apintTenpoDataCnt,0,0,1,2)		'Java配列セット
		call csResetSel

		cgstrSecondValueNm	= "valGyotaiHacchu"									'業態発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtGyotaiHacchu"									'業態発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGyotaiHacchu"									'業態発注分類リスト業態毎カウント JAVA格納配列名
		Call csMoveArray(aparrGyotaiDataTbl,cgintFirst)				'配列セット(店舗)
		call csMoveArray(agstrGyotaiHacchuTbl,cgintSecond)						'配列セット(業態発注)
		call csMakeSecondArray(agstrGHaccyuFlg,apintGyotaiDataCnt,0,0,2,3)		'Java配列セット
		call csResetSel
		
		call csChgSecondListValue()

	
		xUpIdx=2
	
	'JAVA文作成
	call asEditJAVA
	
	'HTML作成
	call asMakeHTML
	
End Sub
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
Dim xOnload
	
	Dim xintKensu		'初期値 - 表示件数
	Dim xintKensaku		'初期値 - 検索条件
	Dim xintCodeOutput	'初期値 - ｺｰﾄﾞ出力
	Dim xintFormat  	'初期値 - ﾌｫｰﾏｯﾄ
	Dim xTitleOutput	'初期値 - ﾀｲﾄﾙ出力
	Dim xFlg			
		
	'初期値取得
	If apblnFlgReload = False Or Request("hidReset") = 1 Then
		'初期表示の場合
		xintKensu		  = 10
		xintKensaku       = 3
		xintCodeOutput    = 1
		xintFormat		  = 1
	Else
		'再読込みの場合
		xintKensu		  = CInt(Trim(CStr(Request("selKensu"))))
		xintKensaku       = CInt(Trim(CStr(Request("hidKensaku"))))
		xintCodeOutput    = CInt(Trim(CStr(Request("hidCodeOutput"))))
		xintFormat		  = CInt(Trim(CStr(Request("hidFormat"))))
		if xintKensaku = 2 then
			xFlg = xUpIdx+1
		else
			xFlg = xUpIdx+2
		end if
	End If
%>

<!--HTML本文開始-->
<body onUnload="asWindowChk();" onload="afInnerHTML();<%If apblnFlgReload = False Then Response.Write("asSetKensu();afGetCookie();") else Response.Write("afChangeJyoken(frmKensaku.hidKensaku.value);") End If%><%=xOnload%>">

	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td>
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table WIDTH="440px" BORDER="1" CELLSPACING="1" CELLPADDING="0"  bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<!--表示件数-->
	<tr height="23px">
		<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="270px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
				<option value="5" <%If xintKensu = 5 Then Response.Write("selected") End If%>>5</option>
				<option value="10" <%If xintKensu = 10 Then Response.Write("selected") End If%>>10</option>
				<option value="15" <%If xintKensu = 15 Then Response.Write("selected") End If%>>15</option>
				<option value="20" <%If xintKensu = 20 Then Response.Write("selected") End If%>>20</option>
				<option value="25" <%If xintKensu = 25 Then Response.Write("selected") End If%>>25</option>
			</select>
			件</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align=center>
			<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" onclick="afInnerHTML();afReset();frmKensaku.action='kensaku.asp';frmKensaku.target='fraKensaku';frmKensaku.submit();">
		</td></tr>
	
	<!--企業名-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">企業名(R)</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan="2">
			<select name="selKigyoList" style="WIDTH:100%" onchange="frmKensaku.action='kensaku.asp';frmKensaku.target='fraKensaku';frmKensaku.submit();">
				<%call csMakeList(agstrKigyoTbl,0,1,aplngReloadKigyoCd,false,agintKigyoCnt)%>
			</select></td></tr>
	
	<!--検索条件-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">検索条件</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(<%=xUpIdx+1%>);afChangeGyotai();hidKensaku.value=3" <%If xintKensaku = 3 Then Response.Write("checked") End If%>>業態
			<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(<%=xUpIdx+2%>);hidKensaku.value=4" <%If xintKensaku = 4 Then Response.Write("checked") End If%>>店舗</td></tr>
			<input type="hidden" name="hidKensaku" value="<%= xintKensaku%>" >
	<!--店舗名-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white" id="idTenpoNm">業態名</font>	</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select name="selTenpoList" style="WIDTH:100%" onchange="afChangeTenpo();" onfocus="afFocusTenpo();">
			<%call csMakeList(aparrGyotaiDataTbl,0,1,null,false,apintGyotaiDataCnt)%>
			</select></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" id="idSearchTenpo"></td></tr>

	<!--発注分類-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">発注分類</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<select name="selHacchu" style="WIDTH: 268px" size=1>
				<OPTION selected value=0>選択なし</OPTION>
			<%call csMakeList(agstrGyotaiHacchuTbl,2,3,null,false,agintGyotaiHacchuCnt)%>
			</select>
		</td></tr>
	
	<%'コード出力区分(hidKubun) - 1:なし、2:業者食材、3:企業食材%>
	<%'コード出力区分 → 追加 %>
	<!--コード出力-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">ｺｰﾄﾞ出力</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan=2>
			<input type="radio" name="rdoCodePrn" onclick="frmKensaku.hidCodePrn.value=1;hidCodeOutput.value=1" <%If xintCodeOutput = 1 Then Response.Write("checked") End If%>>なし
			<input type="radio" name="rdoCodePrn" onclick="frmKensaku.hidCodePrn.value=2;hidCodeOutput.value=2" <%If xintCodeOutput = 2 Then Response.Write("checked") End If%>>業者食材
			<input type="radio" name="rdoCodePrn" onclick="frmKensaku.hidCodePrn.value=3;hidCodeOutput.value=3" <%If xintCodeOutput = 3 Then Response.Write("checked") End If%>>企業食材</td></tr>
			<input type="hidden" name="hidCodeOutput" value="<%= xintCodeOutput%>" >
	<%'ﾌｫｰﾏｯﾄ(hidFormat) - 1:A4縦、2:B4横%>
	<!--ﾌｫｰﾏｯﾄ-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾌｫｰﾏｯﾄ</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan="2">
			<input type="radio" name="rdoSize" checked value="A4" onclick="frmKensaku.hidSize.value=1;hidFormat.value=1" <%If xintFormat = 1 Then Response.Write("checked") End If%>>A4縦
			<input type="radio" name="rdoSize" value="B4" onclick="frmKensaku.hidSize.value=2;hidFormat.value=2" <%If xintFormat = 2 Then Response.Write("checked") End If%>>B4横</td></tr>
			<input type="hidden" name="hidFormat" value="<%= xintFormat%>" >
	<!--ﾀｲﾄﾙ出力-->
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾀｲﾄﾙ出力</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan="2">
			<select name="selTitleList" style="WIDTH:268px" >
			<option value="0" selected>標準ﾀｲﾄﾙ</option>
			<%call csMakeList(agstrTitleTbl,1,2,null,false,agintTitleCnt)%>
			</select></td></tr></table>	

		<INPUT type="hidden" name="hidKigyoCd" value=<% = apFcOwnerKigyoCd %>>
		<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>
		<INPUT type="hidden" name="hidSessionId"  value=<% = session.SessionID %>>
		<INPUT type="hidden" name="hidKensakuHoukou" value=0>
		<INPUT type="hidden" name="hidRcdNumber" value=0>
		<INPUT type="hidden" name="hidHakkoKbn"  value=0>
		<INPUT type="hidden" name="hidUpFlg"	 value=0>								
		<INPUT type="hidden" name="hidTenpoKbn"  value="<%=agintTenpoKbn%>">
		<INPUT type="hidden" name="hidTenpoNm"   value="<%=agstrTenpoNm %>">
		<INPUT type="hidden" name="hidMeisai">	
		<INPUT type="hidden" name="hidMeisaiCnt" value=0>	
		<INPUT type="hidden" name="hidJyokenKbn">
		<INPUT type="hidden" name="hidJyoken">
		<INPUT type="hidden" name="hidKigyoList">
		<INPUT type="hidden" name="hidTenpoList">
		<INPUT type="hidden" name="hidKigyoNm"	value="<%=agstrKigyoTbl(1,0)%>">
	<input type="hidden" name="hidKigyoTenpoCd" value="<% = apstrTenpoData%>">
	<input type="hidden" name="hidKigyoGyotaiCd" value="<% = apstrGyotaiData%>">
		<%'コード出力区分(検索用・プレビュー用) → 追加 %>
		<INPUT type="hidden" name="hidCodePrn" value="1">
		<INPUT type="hidden" name="hidCodePrn2">
		<INPUT type="hidden" name="hidSize">	
		<INPUT type="hidden" name="hidPhase" value=<% = Request("hidPhase") %>>
		<% If apblnFlgReload = False Then %>
			<INPUT type="hidden" name="hidaplngReloadKigyoCd" value=<% = aplngReloadKigyoCd %>>
		<% Else %>
			<INPUT type="hidden" name="hidaplngReloadKigyoCd" value=<% = Request("hidaplngReloadKigyoCd") %>>
		<% End If %>
		<INPUT type="hidden" name="hidReset" value=0>
		<table width="440px" align="center"><tr height="20px"><td width="430px" align="right">
		<a href="javascript:ajPop();"><font color="red">注意事項･項目説明はここをクリック</font></a>
		</td></tr></table>
	</form>
	</td></tr></table>	
</body>
</html>
<%
End Sub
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
	Select Case cfGetKigyoR(aglngKigyoCd, agstrDateG_F, 20, agintKigyoCnt, agstrKigyoTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gmr271")
			agintError = 99
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 4
			Exit Function
			
	End Select
	
	'再読込み企業CD初期化
	aplngReloadKigyoCd = CStr(agstrKigyoTbl(0,0))

	'全取得企業CDのCSVを生成
	apstrAllKigyoCd = ""
	For xIdx = 0 To agintKigyoCnt-1
		If CLng(Trim(CStr(agstrKigyoTbl(0,xIdx)))) > 0 Then
			If apstrAllKigyoCd <> "" Then
				apstrAllKigyoCd = apstrAllKigyoCd & ","
			End If
			apstrAllKigyoCd = apstrAllKigyoCd & CStr(agstrKigyoTbl(0,xIdx))
		End If
	Next
	
	'正常終了
	afGetKigyo = True
End Function
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr271")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
	afGetTenpo= false
	
dim 	xIdx
	Dim xTempCnt
				 
	'店舗配列取得
	agstrTenpoFlg = cfGetTenpoR(aglngKigyoCd, agstrDateG_F, "", agintTenpoCnt, agstrTenpoTbl, false)
	select case agstrTenpoFlg
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gmr271")
			agintError = 99
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
			Exit Function
			
	End Select
	
	'全取得企業CD+店舗CDのCSVを生成
	apstrAllKigyoTenpoCd = ""
	For xIdx = 0 To agintTenpoCnt-1
		If Trim(CStr(agstrTenpoTbl(0,xIdx))) > 0 Then
			If apstrAllKigyoTenpoCd <> "" Then
				apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ","
			End If
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & Right("0000000" & CStr(agstrTenpoTbl(0,xIdx)),8) & Right("000" & CStr(agstrTenpoTbl(1,xIdx)),4)
		End If
	Next
	
	'選択企業CDに該当する企業CD+店舗CDのCSVを生成
	apstrTenpoData = ""
	Erase aparrTenpoDataTbl
	'選択無しを作成
	Redim Preserve aparrTenpoDataTbl(1, 0)
	aparrTenpoDataTbl(0, 0) = "0"
	aparrTenpoDataTbl(1, 0) = "選択なし"
	apintTenpoDataCnt = 1
	'以降の行を作成
	For xIdx = 0 To agintTenpoCnt - 1
		If CLng(Trim(CStr(agstrTenpoTbl(0,xIdx)))) = clng(aplngReloadKigyoCd) Then
			Redim Preserve aparrTenpoDataTbl(1, apintTenpoDataCnt)
			aparrTenpoDataTbl(0, apintTenpoDataCnt) = Trim(CStr(agstrTenpoTbl(1,xIdx)))
			aparrTenpoDataTbl(1, apintTenpoDataCnt) = Trim(CStr(agstrTenpoTbl(2,xIdx)))
			apintTenpoDataCnt = apintTenpoDataCnt + 1
			If apstrTenpoData <> "" Then
				apstrTenpoData = apstrTenpoData & ","
			End If
			apstrTenpoData = apstrTenpoData & "'" & Trim(CStr(agstrTenpoTbl(1,xIdx))) & "'"
		End If
	Next

	'対象店舗が存在しない場合、エラー回避のため仮の値を入れておく
	If apstrTenpoData = "" Then
		apstrTenpoData = "'0'"
	End If

	'正常終了
	afGetTenpo= true
	
End function
%>

<%
function afGetTitle()
'************************************************************************
'*  関数名　　: function afGetTitle() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のﾀｲﾄﾙﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
Dim xSql

	afGetTitle= false
	
	'M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙからデータ取得
	xSql = "SELECT 企業CD,ﾀｲﾄﾙCD,ﾀｲﾄﾙ略称 FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ " 
	xSql = xSql & " WHERE 企業CD = " & aplngReloadKigyoCd
	xSql = xSql & " GROUP BY "
	xSql = xSql & " 企業CD,ﾀｲﾄﾙCD,ﾀｲﾄﾙ略称 " 
	xSql = xSql & " ORDER BY ﾀｲﾄﾙCD"

	agstrTitleFlg=cfMkArraySearchData(xSql,agintTitleCnt,agstrTitleTbl,false)
	select case agstrTitleFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetTitle(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr271")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		afGetTitle= true
	'	exit function
	case SQL_SUCCESS

	end select
	
	afGetTitle= true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	dim xIdx
	
	afGetGyotai= false
	
	'業態マスタからデータ取得
			agstrSql = "SELECT 0 AS 企業CD,0 AS 業態CD,'選択なし','0' " _
					 & "FROM M_企業 " _
		  			 & "INNER JOIN" _
					 & "  M_店舗 " _
					 & "  ON M_企業.企業CD = M_店舗.企業CD" _
					 & " WHERE M_企業.企業CD =" & aplngReloadKigyoCd _
					 & "  AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)" _
					 & "  + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrTenpoData & ")" _
					 & "UNION SELECT M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 " _
					 & "  ,Right('0000000' + Convert(Varchar, M_業態.企業CD) ,8)" _
					 & "  + Right('000' + Convert(Varchar, M_業態.業態CD), 4)" _
					 & "FROM M_業態 " _
		  			 & "INNER JOIN" _
					 & "  M_店舗 " _
					 & "  ON M_業態.企業CD = M_店舗.企業CD" _
					 & "  AND M_業態.業態CD = M_店舗.業態CD " _
					 & " WHERE M_業態.企業CD =" & aplngReloadKigyoCd _
					 & "  AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)" _
					 & "  + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrTenpoData & ")" _
					 & "ORDER BY 企業CD,業態CD "
	
	agstrGyotaiFlg = cfMkArraySearchData(agstrSql,agintGyotaiCnt,agstrGyotaiTbl,false)
	select case agstrGyotaiFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetGyotai(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr271")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
	'	exit function
	case SQL_SUCCESS

	end select
	
	'選択企業CDに該当する企業CD+業態CDのCSVを生成
	apstrGyotaiData = ""
	Erase aparrGyotaiDataTbl
	'選択無しを作成
	Redim Preserve aparrGyotaiDataTbl(1, 0)
	aparrGyotaiDataTbl(0, 0) = "0"
	aparrGyotaiDataTbl(1, 0) = "選択なし"
	apintGyotaiDataCnt = 1
	'行を作成
	For xIdx = 1 To agintGyotaiCnt - 1
		If Trim(CStr(Request("selKigyoList"))) = "" or aplngReloadKigyoCd = CStr(agstrKigyoTbl(0,0)) Then
			'初期処理の場合
			Redim Preserve aparrGyotaiDataTbl(1, apintGyotaiDataCnt)
			aparrGyotaiDataTbl(0, apintGyotaiDataCnt) = Trim(CStr(agstrGyotaiTbl(3,xIdx)))
			aparrGyotaiDataTbl(1, apintGyotaiDataCnt) = Trim(CStr(agstrGyotaiTbl(2,xIdx)))
			apintGyotaiDataCnt = apintGyotaiDataCnt + 1
			If apstrGyotaiData <> "" Then
				apstrGyotaiData = apstrGyotaiData & ","
			End If
			apstrGyotaiData = apstrGyotaiData & "'" & Right("0000000" & Trim(CStr(agstrGyotaiTbl(0,xIdx))),8) & Right("000" & Trim(CStr(agstrGyotaiTbl(1,xIdx))),4) & "'"
		Else
			If CLng(Trim(CStr(agstrGyotaiTbl(0,xIdx)))) = aplngReloadKigyoCd Then
				'対象店舗のみ取得
				Redim Preserve aparrGyotaiDataTbl(1, apintGyotaiDataCnt)
				aparrGyotaiDataTbl(0, apintGyotaiDataCnt) = Trim(CStr(agstrGyotaiTbl(3,xIdx)))
				aparrGyotaiDataTbl(1, apintGyotaiDataCnt) = Trim(CStr(agstrGyotaiTbl(2,xIdx)))
				apintGyotaiDataCnt = apintGyotaiDataCnt + 1
				If apstrGyotaiData <> "" Then
					apstrGyotaiData = apstrGyotaiData & ","
				End If
		'		apstrGyotaiData = apstrGyotaiData & "'" & Trim(CStr(agstrGyotaiTbl(1,xIdx))) & "'"
				apstrGyotaiData = apstrGyotaiData & "'" & Right("0000000" & Trim(CStr(agstrGyotaiTbl(0,xIdx))),8) & Right("000" & Trim(CStr(agstrGyotaiTbl(1,xIdx))),4) & "'"
			End If
		End If
	Next
	
	'対象業態が存在しない場合、エラー回避のため仮の値を入れておく
	If apstrGyotaiData = "" Then
		apstrGyotaiData = "'0'"
	End If

	afGetGyotai= true
	
End function
%>

<%
function afGetHacchu()
'************************************************************************
'*  関数名　　: function afGetHacchu() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	afGetHacchu = false
	
	'配送部門マスタからデータ取得
	agstrSql = "SELECT DISTINCT 0 AS 企業CD,right('0000' + CONVERT(varchar,(発注分類CD)),4) AS 発注分類CD,発注分類名称 FROM M_発注分類 " _
			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
			 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
		     & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
			 & "WHERE M_店舗.企業CD =" & aplngReloadKigyoCd _
			 & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8) " _
			 & "                      + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrTenpoData & ") " _
			 & " GROUP BY M_発注分類.企業CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 " _
			 & "UNION SELECT DISTINCT Convert(Numeric,  Right('0000000' + Convert(Varchar, M_発注分類.企業CD) ,8)" _
			 & "  + Right('000' + Convert(Varchar, M_発注分類.店舗CD), 4) ) AS 企業CD" _
			 & " ,right('0000' + CONVERT(varchar,(発注分類CD)),4) AS 発注分類CD,発注分類名称 FROM M_発注分類 " _
			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
			 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
		     & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
			 & "WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8) " _
			 & "                      + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrTenpoData & ") " _
			 & " ORDER BY 企業CD,発注分類CD "

	agstrHaccyuFlg = cfMkArraySearchData(agstrSql,agintHacchuCnt,agstrHacchuTbl,false)
	select case agstrHaccyuFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHacchu(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr271")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
	'	exit function
	case SQL_SUCCESS

	end select
	
	afGetHacchu = true
	
End function
%>

<%
function afGetGyotaiHacchu()
'************************************************************************
'*  関数名　　: function afGetGyotaiHacchu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態発注データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************

	afGetGyotaiHacchu = false
	
	agstrSql = "SELECT DISTINCT 0 AS 企業CD,0 AS 業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4) AS 発注分類CD,発注分類名称 FROM M_業態発注分類 " _
			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
			 & "WHERE M_業態発注分類.企業CD =" & aplngReloadKigyoCd _
			 & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_業態発注分類.企業CD) ,8) " _
			 & "  + Right('000' + Convert(Varchar, M_業態発注分類.業態CD), 4) ) IN (" & apstrGyotaiData & ") " _
			 & "GROUP BY M_業態発注分類.企業CD,発注分類CD,発注分類名称 " _
	         & "UNION SELECT DISTINCT Convert(Numeric,  Right('0000000' + Convert(Varchar, M_業態発注分類.企業CD) ,8)" _
			 & "  + Right('000' + Convert(Varchar, M_業態発注分類.業態CD), 4) ) AS 企業CD" _
	         & " ,M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4) AS 発注分類CD,発注分類名称 FROM M_業態発注分類 " _
			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
			 & "WHERE M_業態発注分類.企業CD =" & aplngReloadKigyoCd _
			 & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_業態発注分類.企業CD) ,8) " _
			 & "  + Right('000' + Convert(Varchar, M_業態発注分類.業態CD), 4) ) IN (" & apstrGyotaiData & ") " _
			 & "ORDER BY 企業CD,業態CD,発注分類CD "

	agstrGHaccyuFlg = cfMkArraySearchData(agstrSql,agintGyotaiHacchuCnt,agstrGyotaiHacchuTbl,false)
	select case agstrGHaccyuFlg
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetGyotaiHacchu(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmr271")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 3
	'	exit function
	case SQL_SUCCESS

	end select
	
	afGetGyotaiHacchu = true
	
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
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gmr270/error.asp?errorCd=<% = agintError %>&apsql=<%=agstrSql%>";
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
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           '
Dim apintI
%>
<script Language="JavaScript">
<!--

var xIdx;										//添字
var xWkData;									//ＷＫ領域
var xStr;										//文字格納領域
var xGyotaiCnt = <%=apintGyotaiDataCnt%>;		//業態件数
var xTenpoCnt = <%=apintTenpoDataCnt%>;			//店舗件数
var xaryGyotaiData = new Array(xGyotaiCnt);		//業態テーブル
var xaryTenpoData = new Array(xTenpoCnt);		//店舗テーブル
var xKigyoCd									//企業CD

	//業態テーブル確保
	for (xIdx = 0; xIdx<=xGyotaiCnt; xIdx++){
		xaryGyotaiData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to apintGyotaiDataCnt - 1 step 1
			apstrData = aparrGyotaiDataTbl(apIdx,apIdy)
			%>
				xaryGyotaiData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>
	
	//店舗テーブル確保
	for (xIdx = 0; xIdx<=xTenpoCnt ; xIdx++){
		xaryTenpoData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to apintTenpoDataCnt - 1 step 1
			apstrData = aparrTenpoDataTbl(apIdx,apIdy)
			%>
				xaryTenpoData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>

//初期処理
function afInnerHTML()
{
//	afChangeJyoken(1);
}

function afSetselHacchu(){
	var apintCnt;
	var apstrHacchuCd;

	if (frmKensaku.selTenpoList.value==0 && frmKensaku.selHacchu.value=="NOSELECT"){
		if (confirm("発注分類および店舗(業態)が選択されていませんがよろしいですか")==false){
			return;}
	}

	if (frmKensaku.selTitleList.value==""){
		alert("ﾀｲﾄﾙ出力を選択してください");
		return;
	}
	
	frmKensaku.hidKigyoList.value = frmKensaku.selKigyoList.value;
	frmKensaku.hidTenpoList.value = frmKensaku.selTenpoList.value;
//	frmKensaku.hidTenpoNm.value=frmKensaku.selTenpoList[frmKensaku.selTenpoList.selectedIndex].text;
	frmKensaku.hidJyoken.value = frmKensaku.hidJyokenKbn.value;
	
		
	apintCnt = 0;
			
	if (frmKensaku.selHacchu[0].selected){
		
		frmKensaku.hidMeisai.value = 0;
			
		if (frmKensaku.selHacchu.length == 1) {
			apintCnt = 1;
		}else{
			apintCnt = frmKensaku.selHacchu.length - 1;
		}
					
	}else{
		apstrHacchuCd = ""
		for(var i = 1;i<= frmKensaku.selHacchu.length-1;i++){
			if (frmKensaku.selHacchu[i].selected){
				apstrHacchuCd = apstrHacchuCd + frmKensaku.selHacchu[i].value;
				apintCnt = apintCnt + 1;
						
			}
		}		

		frmKensaku.hidMeisai.value = apstrHacchuCd;
	}

		
	if (apintCnt>100){
		alert("発注分類は100件以内で選択してください");
		return false;
		
	}else if (apintCnt==0){
		alert("発注分類を選択してください");
		return false;
		
	}else{
		frmKensaku.hidMeisaiCnt.value = apintCnt;
		return true;
		
	}
	return true;
}
	
//検索条件変更
function afChangeJyoken(apintFlg)
{
	switch(Number(apintFlg)){
	case 1:
		csChgSecondListValue(frmKensaku.selTenpoList,frmKensaku.selKigyoList.selectedIndex,null,true,true,valGyotai,txtGyotai,cntGyotai,null,true);
		frmKensaku.hidJyokenKbn.value = "1";
		idTenpoNm.innerHTML="業態";
		idSearchTenpo.innerHTML="　";
		afChangeTenpo();
		break;
	case 2:
		csChgSecondListValue(frmKensaku.selTenpoList,frmKensaku.selKigyoList.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo,null,true);
		frmKensaku.hidJyokenKbn.value = "2";
		idTenpoNm.innerHTML="店舗";
		xKigyoCd = frmKensaku.selKigyoList.value 
//		sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 21px; WIDTH: 90px' onclick=csOpenTenpoOnlySubWinS('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrDateG_F%>','undefined','')>"
		sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 21px; WIDTH: 90px' onclick=asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrDateG_F%>')>"

		idSearchTenpo.innerHTML = sStr;
		afChangeTenpo();
		break;
	case 3:
		frmKensaku.hidJyokenKbn.value = "1";
		frmKensaku.selTenpoList.length = 0;
		frmKensaku.selTenpoList.length = Number(xGyotaiCnt);
		if (Number(xGyotaiCnt) > 0){
			for (xIdx=0;xIdx<=Number(xGyotaiCnt) - 1;xIdx++){
				frmKensaku.selTenpoList[xIdx].value = xaryGyotaiData[0][xIdx];
				frmKensaku.selTenpoList[xIdx].text = xaryGyotaiData[1][xIdx];
			}
		}
		idSearchTenpo.innerHTML="　";
		idTenpoNm.innerHTML="業態";
		afChangeTenpo();
		break;
	case 4:
		frmKensaku.hidJyokenKbn.value = "2";
		frmKensaku.selTenpoList.length = 0;
		frmKensaku.selTenpoList.length = Number(xTenpoCnt);
		if (Number(xTenpoCnt) > 0){
			for (xIdx=0;xIdx<=Number(xTenpoCnt) - 1;xIdx++){
				if (xIdx == 0){
					frmKensaku.selTenpoList[xIdx].text = "選択なし";
				}else{
					frmKensaku.selTenpoList[xIdx].text = xaryTenpoData[1][xIdx];
				}
				frmKensaku.selTenpoList[xIdx].value = xaryTenpoData[0][xIdx];
			}
		}
		xKigyoCd = frmKensaku.selKigyoList.value 
//		sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 21px; WIDTH: 90px' onclick=csOpenTenpoOnlySubWinS('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrDateG_F%>','undefined','')>"
		sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 21px; WIDTH: 90px' onclick=asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrDateG_F%>')>"

		idSearchTenpo.innerHTML = sStr;
		idTenpoNm.innerHTML="店舗";
		afChangeTenpo();
		break;
	case 5:
		frmKensaku.hidJyokenKbn.value = "1";
		break;
	}
}
//検索条件"業態"に変更時
function afChangeGyotai(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//店舗・業態変更
function afChangeTenpo()
{
	if (frmKensaku.hidJyokenKbn.value == "1"){
		csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu);
	}else{
		csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valHacchu,txtHacchu,cntHacchu);
	}
					
}

//店舗・業態にフォーカス移動
function afFocusTenpo()
{
	afChangeTenpo();
}

//表示件数セット
function asSetDispCnt()
{
	csSetCookie("DefaultKensu",frmKensaku.selKensu.value);
	csSetCookie("DefaultType",frmKensaku.hidJyokenKbn.value);
	csSetCookie("DefaultOut",frmKensaku.hidCodePrn.value);
	csSetCookie("DefaultSize",frmKensaku.hidSize.value);
	csSetCookie("DefaultTitle",frmKensaku.selTitleList.value);
}

//デフォルト設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
	jchkNo = csGetCookie("DefaultType");
	if (jchkNo==""){jchkNo=1}
	frmKensaku.rdoJyoken[jchkNo-1].checked=true;	
	if (jchkNo==2){
		afChangeJyoken(<%=xUpIdx+2%>)}
	else{
		afChangeJyoken(<%=xUpIdx+1%>)}
		
	frmKensaku.hidJyokenKbn.value=jchkNo;
	jchkNo = csGetCookie("DefaultOut");
	if (jchkNo==""){jchkNo=1}
	frmKensaku.rdoCodePrn[jchkNo-1].checked=true;	
	frmKensaku.hidCodePrn.value=jchkNo;
	jchkNo = csGetCookie("DefaultSize");
	if (jchkNo==""){jchkNo=1}
	frmKensaku.rdoSize[jchkNo-1].checked=true;	
	frmKensaku.hidSize.value=jchkNo;
	jchkNo = csGetCookie("DefaultTitle");
	if (jchkNo==""){jchkNo=0}
	frmKensaku.selTitleList.value=jchkNo;
	
	//企業：選択なし
	frmKensaku.selKigyoList.value=frmKensaku.hidaplngReloadKigyoCd.value;	
	
	//検索条件"業態"が選択されている場合、
	//店舗検索ウィンドウが開いていれば閉じる
	if (frmKensaku.rdoJyoken.value=1){
		afChangeGyotai();
	}
	
}
//-->
</script>
<%
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: true or false
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	
	Dim xlngKigyoCd
	
	'企業起動の場合 -- ログイン企業CD
	xlngKigyoCd = apFcOwnerKigyoCd
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & xlngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2) '決算月
	xstrKessanD = right("00" & clng(apstrData(1,0)),2) '決算日
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	'年度を検索
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)

	agstrDateG_F = xstrDateG_F
	afGetHiduke = true 

End function
%>