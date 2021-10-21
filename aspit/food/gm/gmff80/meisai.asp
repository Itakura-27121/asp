<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 登録画面を表示
'*  備考        :
'*  更新履歴    : 2009/02/12 Ver 001 版数を001とする  by Suzuki
'*              : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="const.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//データチェック
function afChkData(type)
{
	//配送ルートCD -- ブランクチェック
	<% csIsBlank "document.frmRouteInfo.hidRouteCd","ｺｰﾄﾞ" %>
	//配送ルートCD -- 全角から半角へ変更
	<% csToHankaku "document.frmRouteInfo.hidRouteCd" %>
	//配送ルートCD -- コードチェック
	<% csIsCode "document.frmRouteInfo.hidRouteCd" %>
	//配送ルートCD -- 文字数チェック(4)
	<% csChkLength "document.frmRouteInfo.hidRouteCd","4" %>
	//以下は削除時以外のみチェック
	if (type != 2) {
		//配送ルート名称 -- ブランクチェック
		<% csIsBlank "document.frmRouteInfo.hidRouteNm","配送ﾙｰﾄ名称" %>
		//配送ルート名称 -- SQLチェック
		<% csChkSQL "document.frmRouteInfo.hidRouteNm" %>
		//配送ルート名称 -- 文字数チェック(20)
		<% csChkLength "document.frmRouteInfo.hidRouteNm","20" %>
		//店舗 -- 必須チェック
		if (frmStoreInfo.hidRouteWKCnt.value == 0) {
			alert("店舗を選択してください。");
			return false;
		}
	}
	//確認メッセージ
	switch (type) {
		case 0: return confirm("登録を実行します。よろしいですか？")
		case 1: return confirm("更新を実行します。よろしいですか？")
		case 2: return confirm("削除を実行します。よろしいですか？")
	}
	return true;
}

//店舗の時間設定をCSVで取得
function afGetStoreTimeCSV()
{
	var strTemp
	var strStoreTimeCSV
	var storeNum;
	storeNum = frmStoreInfo.hidRouteWKCnt.value;
	strStoreTimeCSV = "";
	for (i = 0;i <= (storeNum - 1); i++ ) {
		strTemp = String(document.getElementsByName('StoreTime_' + i).item(0).value);
		strStoreTimeCSV = strStoreTimeCSV + strTemp + " ,";
	}
	if (strStoreTimeCSV != "") {
		//末尾のカンマを消去
		strStoreTimeCSV = strStoreTimeCSV.slice(0, -1);
	}
	return strStoreTimeCSV;
}

//配送ﾙｰﾄを設定する配送ﾙｰﾄｸﾞﾙｰﾌﾟCDをCSVで取得
function afGetRouteGpSetCSV()
{
	var objTemp
	var routeGpNum
	var strRouteGpSetCSV
	routeGpNum = frmRouteGpInfo.hidRouteGpCnt.value;
	strRouteGpSetCSV = "";
	for (i = 0;i <= (routeGpNum - 1); i++ ) {
		objTemp = document.getElementsByName('chkRouteGp').item(i);
		if (objTemp.checked) {
			strRouteGpSetCSV = strRouteGpSetCSV + objTemp.value + " ,";
		}
	}
	if (strRouteGpSetCSV != "") {
		//末尾のカンマを消去
		strRouteGpSetCSV = strRouteGpSetCSV.slice(0, -1);
	}
	return strRouteGpSetCSV;
}

//店舗検索ボタン押下時処理
function afClickStoreSearch()
{
	//配送ﾙｰﾄ情報の保持
	frmSearch.hidRouteCd.value = frmRouteInfo.hidRouteCd.value;
	frmSearch.hidRouteNm.value = frmRouteInfo.hidRouteNm.value;
	//検索情報の保持
	frmSearch.hidSrcKigyoCd.value   = frmStoreSearchParam.selKigyoList.options[frmStoreSearchParam.selKigyoList.selectedIndex].value;
	frmSearch.hidSrcGyoutaiCd.value = frmStoreSearchParam.selGyoutaiList.options[frmStoreSearchParam.selGyoutaiList.selectedIndex].value;
	frmSearch.hidSrcAreaCd.value    = frmStoreSearchParam.selAreaList.options[frmStoreSearchParam.selAreaList.selectedIndex].value;
	frmSearch.hidSrcRouteGpCd.value = frmStoreSearchParam.selRouteGpList.options[frmStoreSearchParam.selRouteGpList.selectedIndex].value;
	//店舗検索フォームサブミット
	frmSearch.submitBtn.click();
}

//店舗選択・操作ボタン押下時処理
function afClickStoreSelect(selType, kigyoCd, storeCd, Idx1, Idx2)
{
	//配送ﾙｰﾄ情報の保持
	frmSelect.hidRouteCd.value = frmRouteInfo.hidRouteCd.value;
	frmSelect.hidRouteNm.value = frmRouteInfo.hidRouteNm.value;
	//店舗情報の保持
	frmSelect.hidStoreSelType.value = selType;
	frmSelect.hidStoreSelkigyoCd.value = kigyoCd;
	frmSelect.hidStoreSelStoreCd.value = storeCd;
	frmSelect.hidStoreSelTimeCSV.value = afGetStoreTimeCSV();
	frmSelect.hidSelectIdx.value = Idx1;
	frmSelect.hidSelectIdx2.value = Idx2;
	//店舗選択フォームサブミット
	frmSelect.submitBtn.click();
}

//登録ボタン押下時処理
function afClickRegistBtn()
{
	//配送ﾙｰﾄ情報の保持
	frmInsert.hidRouteCd.value = frmRouteInfo.hidRouteCd.value;
	frmInsert.hidRouteNm.value = frmRouteInfo.hidRouteNm.value;
	//店舗情報の保持
	frmInsert.hidStoreSelTimeCSV.value = afGetStoreTimeCSV();
	//配送ﾙｰﾄｸﾞﾙｰﾌﾟ設定を保持
	frmInsert.hidRouteGpSetCSV.value = afGetRouteGpSetCSV();
	//登録フォームサブミット
	frmInsert.submitBtn.click();
}

//更新ボタン押下時処理
function afClickUpdateBtn()
{
	//配送ﾙｰﾄ情報の保持
	frmUpdate.hidRouteCd.value = frmRouteInfo.hidRouteCd.value;
	frmUpdate.hidRouteNm.value = frmRouteInfo.hidRouteNm.value;
	//店舗情報の保持
	frmUpdate.hidStoreSelTimeCSV.value = afGetStoreTimeCSV();
	//配送ﾙｰﾄｸﾞﾙｰﾌﾟ設定を保持
	frmUpdate.hidRouteGpSetCSV.value = afGetRouteGpSetCSV();
	//登録フォームサブミット
	frmUpdate.submitBtn.click();
}

//削除ボタン押下時処理
function afClickDeleteBtn()
{
	//配送ﾙｰﾄ情報の保持
	frmDelete.hidRouteCd.value = frmRouteInfo.hidRouteCd.value;
	frmDelete.hidRouteNm.value = frmRouteInfo.hidRouteNm.value;
	//登録フォームサブミット
	frmDelete.submitBtn.click();
}

//-->
</SCRIPT>

<%	
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim	aglngShiireCd		'仕入先CD
	Dim aglngEigyouCd		'営業所コード
	Dim agstrWkDate			'システム日付
	Dim aglngRecCnt			'更新件数
	Dim aglngCnt            'ループｶｳﾝﾄで使用
	Dim blnFirstDisplay		'初回表示フラグ
	Dim blnEditaleRouteCd	'配送ﾙｰﾄCD編集可フラグ
	'ルート情報
	Dim aglngRouteCd		'配送ルートコード
	Dim agstrRouteNm		'配送ルート名称
	Dim agstrRouteNmConst	'配送ルート名称(固定)
	'検索情報
	Dim agstrSrcKigyoCd		'企業コード
	Dim agstrSrcGyoutaiCd	'業態コード
	Dim agstrSrcGyoutaiCdSel'業態コード(セレクトボックス初期表示用)
	Dim agstrSrcAreaCd		'地区コード
	Dim agstrSrcAreaCdSel	'地区コード(セレクトボックス初期表示用)
	Dim agstrSrcRouteGpCd	'配送ルートグループコード
	'検索コンボボックス用テーブル
	Dim apstrSrcKigyoTbl()	'企業テーブル
	Dim apintSrcKigyoCnt	'企業テーブル取得数
	Dim apstrSrcGyoutaiTbl()'業態テーブル
	Dim apintSrcGyoutaiCnt  '業態テーブル取得数
	Dim apstrSrcAreaTbl()	'地区テーブル
	Dim apintSrcAreaCnt		'業態テーブル取得数
	Dim apstrSrcRouteGpTbl()'配送ルートグループテーブル
	Dim apintSrcRouteGpCnt	'配送ルートグループテーブル取得数
	'明細用テーブル
	Dim spintStoreTotalTbl()'設定全店舗数テーブル
	Dim spintStoreTotalNum	'設定全店舗数
	Dim apstrStoreTbl()		'店舗テーブル
	Dim apintStoreCnt		'店舗テーブル取得数
	Dim apstrRouteWKTbl()	'配送ルートワークテーブル
	Dim apintRouteWKCnt		'配送ルートワークテーブル取得数
	Dim apstrRouteGpTbl()	'配送ルートグループテーブル
	Dim apintRouteGpCnt		'配送ルートグループテーブル取得数
	Dim agintSelIdx
	Dim agintSelIdx2
	
	'コンボボックスの連動JavaScriptを作成
	Call csChgSecondListValue
	
	'メイン
	Call asMain
	
Sub asMain()
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngShiireCd = Session("wk_ComCD")			'仕入先コード
	aglngEigyouCd = Request("hidEigyouCd")		'営業所コード
	blnEditaleRouteCd = Request("hidEditaleRouteCd")	'配送ﾙｰﾄCD編集可フラグ
	blnFirstDisplay = Request("hidFirstDisplay")		'配送ﾙｰﾄCD編集可フラグ
	agintSelIdx = Request("hidSelectIdx")
	if agintSelIdx = "" then
		agintSelIdx = 0
	end if 
	agintSelIdx2 = Request("hidSelectIdx2")
	if agintSelIdx2 = "" then
		agintSelIdx2 = 0
	end if 
	
	'初回明細表示時システム日付の設定
	If blnFirstDisplay Then
		agstrWkDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	Else
		agstrWkDate = Request("hidWkTime")
	End If
	'ルート情報(配送ルートコード)
	aglngRouteCd = ""
	If Not isEmpty(Request("hidRouteCd")) Then
		aglngRouteCd = Cstr(Request("hidRouteCd"))
	End If
	'ルート情報(配送ルート名称)
	agstrRouteNm = ""
	If Not isEmpty(Request("hidRouteNm")) Then
		agstrRouteNm = Cstr(Request("hidRouteNm"))
	End If
	'ルート情報(配送ルート名称・固定)
	agstrRouteNmConst = agstrRouteNm
	If Not isEmpty(Request("hidRouteNmConst")) Then
		agstrRouteNmConst = Cstr(Request("hidRouteNmConst"))
	End If
	'検索情報(企業CD)
	agstrSrcKigyoCd = ""
	If Not isEmpty(Request("hidSrcKigyoCd")) Then
		agstrSrcKigyoCd = Cstr(Request("hidSrcKigyoCd"))
	End If
	'検索情報(業態CD)
	agstrSrcGyoutaiCd = ""
	agstrSrcGyoutaiCdSel = "null"
	If Not isEmpty(Request("hidSrcGyoutaiCd")) Then
		agstrSrcGyoutaiCd = Cstr(Request("hidSrcGyoutaiCd"))
		If agstrSrcGyoutaiCd <> "" Then
			agstrSrcGyoutaiCdSel = agstrSrcGyoutaiCd
		End If
	End If
	'検索情報(地区CD)
	agstrSrcAreaCd = ""
	agstrSrcAreaCdSel = "null"
	If Not isEmpty(Request("hidSrcAreaCd")) Then
		agstrSrcAreaCd = Cstr(Request("hidSrcAreaCd"))
		If agstrSrcAreaCd <> "" Then
			agstrSrcAreaCdSel = agstrSrcAreaCd
		End If
	End If
	'検索情報(配送ﾙｰﾄｸﾞﾙｰﾌﾟCD)
	agstrSrcRouteGpCd = ""
	If Not isEmpty(Request("hidSrcRouteGpCd")) Then
		agstrSrcRouteGpCd = Cstr(Request("hidSrcRouteGpCd"))
	End If
	
	'フェイズ設定
	agintPhase = Request("hidPhase")
	If agintphase = "" Then
		asDisplayMsg(99)
		Exit Sub
	End If
	
	'初回読み込み時、ワークテーブル作成
	If blnFirstDisplay Then
		If Not asMakeWorkTable() Then
			asDisplayMsg(99)
			Exit Sub
		End If
	End If
	
	Select Case agintPhase
		Case 0	'明細表示
			Call asGetMeisai
		Case 1	'新規登録
			Call asGetMeisai
		Case 2	'店舗検索時
			Call asGetMeisai
		Case 3	'店舗選択時
			'ワークテーブル操作
			If Not asUpdateWorkTable() Then
				asDisplayMsg(99)
				Exit Sub
			End If
			Call asGetMeisai
		Case 7	'データ削除処理
			Call asDeleteHTML
		Case 8	'データ更新処理
			Call asUpdateHTML
		Case 9	'データ登録処理
			Call asInsertHTML
	End Select
End Sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xTempTbl()
	Dim xTemp
	
	'明細画面用のデータを取得
	If Not asGetMeisaiData() Then
		Exit Sub
	End If
	
	Call asMeisaiHTML
	
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'*            : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
	Dim i
	Dim selected		'フォーム設定値
	Dim apintTempKey	'キー値の一時保持変数
	Dim xOnloadHtml
	Dim xOnloadHtml2

	if cint(agintSelIdx)>0 then
		xOnloadHtml="location.href='#start_position';"
	end if
	if cint(agintSelIdx2)>0 then
		xOnloadHtml2="location.href='#start_position2';"
	end if
%>
	<BODY onload="csChgSecondListValue(frmStoreSearchParam.selGyoutaiList, frmStoreSearchParam.selKigyoList.selectedIndex, <%=agstrSrcGyoutaiCdSel%>, false, false, agValGyoutai, agTxtGyoutai, agCntGyoutai, '');
				  csChgSecondListValue(frmStoreSearchParam.selAreaList, frmStoreSearchParam.selKigyoList.selectedIndex, <%=agstrSrcAreaCdSel%>, false, false, agValArea, agTxtArea, agCntArea, '');
		<% = xOnloadHtml%><% = xOnloadHtml2%>">
		<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" style="WIDTH:100%"><%'【外枠のテーブル】開始%>
		<TR><TD nowrap width="50%" valign="top">
			<% '*******店舗検索条件入力部******* %>
			<TABLE border="0" cellspacing="0" cellpadding="0" align="center" style="WIDTH:100%;"><%'［左側領域のテーブル］開始%>
			<TR><TD align="left" valign="bottom" height="30px">
				<FONT color="brown"><STRONG style="font-size:170%">||　店舗選択</STRONG></FONT>
			</TD></TR>
			<TR><TD align="left">
				<FORM name="frmStoreSearchParam">
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{店舗検索条件のテーブル}開始%>
					<TR>
						<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" style="width:100px">
							<FONT color="white">企業名</FONT>
						</TD>
						<TD nowrap width="*" bgcolor="<% = MASTER_TABLE_FIELD %>" >
							<SELECT size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%"
							 onchange="csChgSecondListValue(frmStoreSearchParam.selGyoutaiList, frmStoreSearchParam.selKigyoList.selectedIndex, null, false, false, agValGyoutai, agTxtGyoutai, agCntGyoutai, '');
										csChgSecondListValue(frmStoreSearchParam.selAreaList, frmStoreSearchParam.selKigyoList.selectedIndex, null, false, false, agValArea, agTxtArea, agCntArea, '');">
							<%For aglngCnt = 0 To apintSrcKigyoCnt - 1
								If agstrSrcKigyoCd = Cstr(apstrSrcKigyoTbl(0, aglngCnt)) Then
									selected = "selected"
								Else
									selected = ""
								End If%>
								<OPTION value="<% = apstrSrcKigyoTbl(0, aglngCnt) %>" <% = selected %>><% = apstrSrcKigyoTbl(1, aglngCnt) %></OPTION>
							<%Next%>
							</SELECT>
						</TD>
					</TR>
					<TR>
						<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" >
							<FONT color="white">業態名</FONT>
						</TD>
						<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
							<SELECT size="1" id="GyoutaiCdList" name="selGyoutaiList" style="WIDTH:100%">
							<%For aglngCnt = 0 To apintSrcGyoutaiCnt - 1%>
								<OPTION value="<% = apstrSrcGyoutaiTbl(0, aglngCnt) %>" <% = selected %>><% = apstrSrcGyoutaiTbl(1, aglngCnt) %></OPTION>
							<%Next%>
							</SELECT>
						</TD>
					</TR>
					<TR>
						<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" >
							<FONT color="white">地区名</FONT>
						</TD>
						<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
							<SELECT size="1" id="AreaCdList" name="selAreaList" style="WIDTH:100%">
							<%For aglngCnt = 0 To apintSrcAreaCnt - 1%>
								<OPTION value="<% = apstrSrcAreaTbl(0, aglngCnt) %>" <% = selected %>><% = apstrSrcAreaTbl(1, aglngCnt) %></OPTION>
							<%Next%>
							</SELECT>
						</TD>
					</TR>
					<TR>
						<TD nowrap rowspan=2 bgcolor="<% = MASTER_TABLE_TITLE %>" >
							<FONT color="white">配送ﾙｰﾄｸﾞﾙｰﾌﾟ</FONT>
						</TD>
						<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
							<SELECT size="1" id="RouteGpCdList" name="selRouteGpList" style="WIDTH:100%">
							<%For aglngCnt = 0 To apintSrcRouteGpCnt - 1
								If agstrSrcRouteGpCd = CStr(apstrSrcRouteGpTbl(0, aglngCnt)) Then
									selected = "selected"
								Else
									selected = ""
								End If%>
								<OPTION value="<% = apstrSrcRouteGpTbl(0, aglngCnt) %>" <% = selected %>><% = apstrSrcRouteGpTbl(1, aglngCnt) %></OPTION>
							<%Next%>
							</SELECT>
						</TD>
					</TR>
					<TR>
						<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >※未設定の店舗を検索</TD>
					</TR>
				</TABLE><%'{店舗検索条件のテーブル}終了%>
				</FORM>
			</TD></TR>
			<TR><TD style="height: 40px;">
			    <div style="width: 320px;" align="right">
				    <INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 120px; display:block; margin-left: auto;" onclick="afClickStoreSearch();">
				</div>
			</TD></TR>
			<TR><TD align="left">
				<% '*******店舗一覧表示部(ヘッダ)******* %>
				<%
				If (Request("hidSearchFlg") = "true") Or ((Request("hidSearchFlg") = "True")) Then
					'検索フラグが立っている場合のみ店舗一覧を表示
				%>
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{店舗一覧表示(ヘッダ)のテーブル}開始%>
					<TR>
						<TD width="70px" height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>企業名</FONT></TD>
						<TD width="*"   height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>店舗名称</FONT></TD>
					</TR>
				</TABLE><%'{店舗一覧表示(ヘッダ)のテーブル}終了%>
			</TD></TR>
			<TR><TD align="left">
				<% '*******店舗一覧表示部(データ)******* %>
				<DIV style="width: 338px; height: 300px; overflow-x:hidden; overflow-y:auto;"><%'※テーブルが幅320px、コンテナ領域が幅338px%>
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{店舗一覧表示(データ)のテーブル}開始%>
				<%
					apintTempKey =99999
					For aglngCnt = 0 To (apintStoreCnt - 1)
					'企業CDがキーブレイクした場合、企業名称を表示
						If Clng(apintTempKey) <> Clng(apstrStoreTbl(0, aglngCnt)) Then
							apintTempKey = Clng(apstrStoreTbl(0, aglngCnt))
					%>
					<TR bgcolor="<%=MASTER_TABLE_SUBFIELD%>" height="28px">
						<TD  colspan=2>
						<%	'企業名表示
							If cfSetSpace(apstrStoreTbl(1,aglngCnt)) = "　" Then 
								Response.Write(cfSetSpace(apstrStoreTbl(1,aglngCnt)))
							Else 
								Response.Write(apstrStoreTbl(1,aglngCnt))
							End If
						%>
					</TD>
					</TR>
					<%	End If%>	
					<TR bgcolor=<% = MASTER_TABLE_FIELD %> height="28px">
						<TD width="70px" align=right><% = apstrStoreTbl(2,aglngCnt) %></TD>
						<TD width="*">
							<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" style="WIDTH:100%">
								<TR>
<% if cint(agintSelIdx)-1=cint(aglngCnt) then %>
									<TD width="70%" align=left style="word-break: break-all;"><a name="start_position"><% = apstrStoreTbl(3,aglngCnt) %></a></TD>
<% else %>
									<TD width="70%" align=left style="word-break: break-all;"><% = apstrStoreTbl(3,aglngCnt) %></TD>
<% end if %>
									<TD width="*" align=right><INPUT type="button" value="選択" align=right style="HEIGHT: 20px; WIDTH: 40px"
									               onclick="afClickStoreSelect(0, <% = apstrStoreTbl(0, aglngCnt) %>, <% = apstrStoreTbl(2, aglngCnt) %>, <% = aglngCnt %>,frmSelect.hidSelectIdx2.value);"></TD>
								</TR>
							</TABLE>
						</TD>
					</TR><%
					Next
				%>
				</TABLE><%'{店舗一覧表示(データ)のテーブル}終了%>
				</DIV>
				<%
				End If
				%>
			</TD></TR>
			</TABLE><%'［左側領域のテーブル］終了%>
		</TD>
		<TD nowrap width="50%" valign="top">
			<TABLE border="0" cellspacing="0" cellpadding="0" align="center" width="92%"><%'［右側領域のテーブル］開始%>
			<TR><TD align="left" valign="bottom" height="30px">
				<FONT color="brown"><STRONG style="font-size:170%">||　配送ルート設定</STRONG></FONT>
			</TD></TR>
			<TR><TD align="left" valign="top">
				<% '*******配送ルート設定******* %>
				<FORM name="frmRouteInfo">
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{配送ルート設定のテーブル}開始%>
					<TR>
						<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">ｺｰﾄﾞ</FONT></TD>
						<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%If blnEditaleRouteCd Then %>
							<INPUT name="hidRouteCd" value="<% = aglngRouteCd %>" style="HEIGHT:22px; WIDTH:50px" maxlength="4">
						<%Else %>
							<% = aglngRouteCd %><INPUT type="hidden" name="hidRouteCd" value="<% = aglngRouteCd %>">
						<%End If %>
						</TD>
					</TR>
					<TR>
						<TD nowrap width="90px" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">配送ﾙｰﾄ名称</FONT></TD>
						<TD nowrap width="*" bgcolor="<% = MASTER_TABLE_FIELD %>">
							<INPUT name="hidRouteNm" value="<% = agstrRouteNm %>" style="HEIGHT:22px; WIDTH:100%" maxlength="20">
						</TD>
					</TR>
				</TABLE><%'{配送ルート設定のテーブル}終了%>
				</FORM>
			</TD></TR>
			<TR><TD align="left" valign="bottom" height="30px">
				<% '*******配送ルートパターン設定(ヘッダ)******* %>
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{配送ルートパターン設定(ヘッダ)のテーブル}開始%>
					<TR>
						<TD width="15%" height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>No</FONT></TD>
						<TD width="45%" height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>店舗名称</FONT></TD>
						<TD width="15%" height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>時間</FONT></TD>
						<TD width="*"   height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>&nbsp;</FONT></TD>
					</TR>
				</TABLE><%'{配送ルートパターン設定(ヘッダ)のテーブル}終了%>
			</TD></TR>
			<TR><TD align="left">
				<% '*******配送ルートパターン設定(データ)******* %>
				<DIV style="width: 338px; height: 148px; overflow-x:hidden; overflow-y:auto;"><%'※テーブルが幅320px、コンテナ領域が幅338px%>
				<FORM name="frmStoreInfo">
				<INPUT type="hidden" name="hidRouteWKCnt" value="<% = apintRouteWKCnt %>">
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{配送ルートパターン設定(データ)のテーブル}開始%>
					<%
				apintTempKey =99999
				For aglngCnt = 0 To (apintRouteWKCnt - 1)
				'企業CDがキーブレイクした場合、企業名称を表示
					If Clng(apintTempKey) <> Clng(apstrRouteWKTbl(0, aglngCnt)) Then
						apintTempKey = Clng(apstrRouteWKTbl(0, aglngCnt))
					%>
					<TR bgcolor="<%=MASTER_TABLE_SUBFIELD%>" height="28px">
						<TD colspan=4>
						<%'企業名表示
						If cfSetSpace(apstrRouteWKTbl(1,aglngCnt)) = "　" Then 
							Response.Write(cfSetSpace(apstrRouteWKTbl(1,aglngCnt)))
						Else 
							Response.Write(apstrRouteWKTbl(1,aglngCnt))
						End If
						%>
						</TD>
					</TR>
					<%End If%>	
					<TR bgcolor=<% = MASTER_TABLE_FIELD %> height="28px">
						<TD width="15%" align=right><% = (Cint(apstrRouteWKTbl(5, aglngCnt)) + 1) %></TD>
<% if cint(agintSelIdx2)-1=cint(aglngCnt) then %>
						<TD width="45%" align=left style="word-break: break-all;"><a name="start_position2"><% = apstrRouteWKTbl(3, aglngCnt) %></a></TD>
<% else %>
						<TD width="45%" align=left style="word-break: break-all;"><% = apstrRouteWKTbl(3, aglngCnt) %></TD>
<% end if %>
						
						<TD width="15%" ><INPUT type="text" name="StoreTime_<% = aglngCnt %>" maxlength="5" style="width:100%" value="<% = apstrRouteWKTbl(4, aglngCnt) %>"></TD>
						<TD width="*" align=left>
							<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" style="WIDTH:100%"><%'(ボタンを３個並べたテーブル)%>
							<TR>
						<%If aglngCnt = 0 Then
								selected = "disabled"
							Else
								selected = ""
							End If%>
								<TD><INPUT type="button" value="↑" <% = selected %> onclick="afClickStoreSelect(1, <% = apstrRouteWKTbl(0, aglngCnt) %>, <% = apstrRouteWKTbl(2, aglngCnt) %>,frmSelect.hidSelectIdx.value, <% = aglngCnt %>);"></TD>
						<%If aglngCnt = (apintRouteWKCnt - 1) Then
								selected = "disabled"
							Else
								selected = ""
							End If%>
								<TD><INPUT type="button" value="↓" <% = selected %> onclick="afClickStoreSelect(2, <% = apstrRouteWKTbl(0, aglngCnt) %>, <% = apstrRouteWKTbl(2, aglngCnt) %>, frmSelect.hidSelectIdx.value, <% = aglngCnt %>);"></TD>
								<TD><INPUT type="button" value="削" onclick="afClickStoreSelect(3, <% = apstrRouteWKTbl(0, aglngCnt) %>, <% = apstrRouteWKTbl(2, aglngCnt) %>,frmSelect.hidSelectIdx.value, <% = aglngCnt %>);"></TD>
							</TR>
							</TABLE>
						</TD>
					</TR><%
				Next
				%>
				</TABLE><%'{配送ルートパターン設定(データ)のテーブル}終了%>
				</FORM>
				</DIV>
			</TD></TR>
			<TR><TD align="left" valign="bottom" height="40px">
				<FONT color="brown"><STRONG style="font-size:170%">||　配送ルートグループ設定</STRONG></FONT>
			</TD></TR>
			<TR><TD align="left" valign="bottom">
				<FONT color="red"><STRONG style="font-size:110%">設定全店舗数：<% = spintStoreTotalNum %></STRONG></FONT>
			</TD></TR>
			<TR><TD align="left">
				<% '*******配送ルートグループ設定(ヘッダ)******* %>
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{配送ルートグループ設定(ヘッダ)のテーブル}開始%>
					<TR>
						<TD width="55%" height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>配送ﾙｰﾄｸﾞﾙｰﾌﾟ名</FONT></TD>
						<TD width="30%" height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>設定店舗数</FONT></TD>
						<TD width="*"   height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>設定</FONT></TD>
					</TR>
				</TABLE><%'{配送ルートグループ設定(ヘッダ)のテーブル}終了%>
			</TD></TR>
			<TR><TD align="left">
				<% '*******配送ルートグループ設定(データ)******* %>
				<DIV style="width: 338px; height: 137px; overflow-x:hidden; overflow-y:auto;"><%'※テーブルが幅320px、コンテナ領域が幅338px%>
				<FORM name="frmRouteGpInfo">
				<INPUT type="hidden" name="hidRouteGpCnt" value="<% = apintRouteGpCnt %>">
				<TABLE border="1" cellspacing="1" cellpadding="2" align="left" style="width: 320px;"><%'{配送ルートグループ設定(データ)のテーブル}開始%>
				<%
				For aglngCnt = 0 To (apintRouteGpCnt - 1) %>
					<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
						<TD width="55%" align=left><% = apstrRouteGpTbl(1,aglngCnt) %></TD>
						<TD width="30%" align=center><% = apstrRouteGpTbl(2,aglngCnt) %></TD>
					<%If apstrRouteGpTbl(3,aglngCnt) = 0 Then 
						selected = ""
					Else	
						selected = "checked"
					End If%>
						<TD width="*" align=center><INPUT type="checkbox" name="chkRouteGp" value="<%=apstrRouteGpTbl(0,aglngCnt)%>" <%=selected%>></TD>
					</TR><%
				Next
				%>
				</TABLE><%'{配送ルートグループ設定(データ)のテーブル}終了%>
				</FORM>
				</DIV>
			</TD></TR>
			<TR><TD>
				<% '*******コマンドボタン******* %>
				<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" style="WIDTH:100%"><%'{ボタン配置用のテーブル}開始%>
					<TR  valign="bottom" height="40px">
					<%If blnEditaleRouteCd Then %>
						<TD width="50%" align="center"><INPUT type=button style="HEIGHT: 25px; WIDTH: 90px" value="登録"     onclick="if (afChkData(0)) { afClickRegistBtn(); }"></TD>
						<TD width="*"   align="center"><INPUT type=button style="HEIGHT: 25px; WIDTH: 90px" value="入力ﾘｾｯﾄ" onclick="frmReset.submit();"></TD>
					<%Else %>
						<TD width="33%" align="center"><INPUT type=button style="HEIGHT: 25px; WIDTH: 90px" value="変更"     onclick="if (afChkData(1)) { afClickUpdateBtn(); }"></TD>
						<TD width="33%" align="center"><INPUT type=button style="HEIGHT: 25px; WIDTH: 90px" value="入力ﾘｾｯﾄ" onclick="frmReset.submit();"></TD>
						<TD width="*%"  align="center"><INPUT type=button style="HEIGHT: 25px; WIDTH: 90px" value="削除"     onclick="if (afChkData(2)) { afClickDeleteBtn(); }"></TD>
					<%End If %>
						
					</TR>
				</TABLE><%'{ボタン配置用のテーブル}終了%>
			</TD></TR>
			</TABLE><%'［右側領域のテーブル］終了%>
		</TD></TR>
		</TABLE><%'【外枠のテーブル】終了%>
		<% '=============店舗検索用フォーム============== %>
		<FORM name="frmSearch" action="meisai.asp" target="_self" method="post">
			<INPUT type="hidden" name="hidPhase" value="2">
			<INPUT type="hidden" name="hidEigyouCd" value="<% = Request("hidEigyouCd") %>">
			<INPUT type="hidden" name="hidEditaleRouteCd" value=<% = Request("hidEditaleRouteCd") %>>
			<INPUT type="hidden" name="hidRouteNmConst" value="<% = agstrRouteNmConst %>">
			<INPUT type="hidden" name="hidWkTime" value="<% = agstrWkDate %>">
			<INPUT type="hidden" name="hidFirstDisplay" value=false>
			<INPUT type="hidden" name="hidSearchFlg" value=true>
			<INPUT type="hidden" name="hidRouteCd">
			<INPUT type="hidden" name="hidRouteNm">
			<INPUT type="hidden" name="hidSrcKigyoCd">
			<INPUT type="hidden" name="hidSrcGyoutaiCd">
			<INPUT type="hidden" name="hidSrcAreaCd">
			<INPUT type="hidden" name="hidSrcRouteGpCd">
			<INPUT type="submit" name="submitBtn" style="display:none">
		</FORM>
		<% '=============店舗選択フォーム============== %>
		<FORM name="frmSelect" action="meisai.asp" target="_self" method="post">
			<INPUT type="hidden" name="hidPhase" value="3">
			<INPUT type="hidden" name="hidEigyouCd" value="<% = Request("hidEigyouCd") %>">
			<INPUT type="hidden" name="hidEditaleRouteCd" value=<% = Request("hidEditaleRouteCd") %>>
			<INPUT type="hidden" name="hidRouteNmConst" value="<% = agstrRouteNmConst %>">
			<INPUT type="hidden" name="hidWkTime" value="<% = agstrWkDate %>">
			<INPUT type="hidden" name="hidFirstDisplay" value=false>
			<INPUT type="hidden" name="hidSearchFlg" value=<% = Request("hidSearchFlg") %>>
			<INPUT type="hidden" name="hidStoreSelType">
			<INPUT type="hidden" name="hidStoreSelkigyoCd">
			<INPUT type="hidden" name="hidStoreSelStoreCd">
			<INPUT type="hidden" name="hidStoreSelTimeCSV">
			<INPUT type="hidden" name="hidRouteCd">
			<INPUT type="hidden" name="hidRouteNm">
			<INPUT type="hidden" name="hidSrcKigyoCd" value="<% = Request("hidSrcKigyoCd") %>">
			<INPUT type="hidden" name="hidSrcGyoutaiCd" value="<% = Request("hidSrcGyoutaiCd") %>">
			<INPUT type="hidden" name="hidSrcAreaCd" value="<% = Request("hidSrcAreaCd") %>">
			<INPUT type="hidden" name="hidSelectIdx" value=<% = agintSelIdx%>>
			<INPUT type="hidden" name="hidSelectIdx2" value=<% = agintSelIdx2%>>
			<INPUT type="hidden" name="hidSrcRouteGpCd" value="<% = Request("hidSrcRouteGpCd") %>">
			<INPUT type="submit" name="submitBtn" style="display:none">
		</FORM>
		<% '=============入力リセット============== %>
		<FORM name="frmReset" action="meisai.asp" target="_self" method="post">
		<%If blnEditaleRouteCd Then %>
			<INPUT type="hidden" name="hidEditaleRouteCd" value=true>
			<INPUT type="hidden" name="hidPhase" value="1">
		<%Else %>
			<INPUT type="hidden" name="hidEditaleRouteCd" value=false>
			<INPUT type="hidden" name="hidPhase" value="0">
			<INPUT type="hidden" name="hidRouteCd" value="<% = aglngRouteCd %>">
			<INPUT type="hidden" name="hidRouteNmConst" value="<% = agstrRouteNmConst %>">
		<%End If %>
			<INPUT type="hidden" name="hidEigyouCd" value="<% = Request("hidEigyouCd") %>">
			<INPUT type="hidden" name="hidFirstDisplay" value=true>
			<INPUT type="hidden" name="hidSearchFlg" value=false>
		</FORM>
		<% '=============登録用フォーム============== %>
		<FORM name="frmInsert" action="meisai.asp" target="_self" method="post">
			<INPUT type="hidden" name="hidPhase" value="9">
			<INPUT type="hidden" name="hidEigyouCd" value="<% = Request("hidEigyouCd") %>">
			<INPUT type="hidden" name="hidWkTime" value="<% = agstrWkDate %>">
			<INPUT type="hidden" name="hidRouteNmConst" value="<% = agstrRouteNmConst %>">
			<INPUT type="hidden" name="hidEditaleRouteCd" value=true>
			<INPUT type="hidden" name="hidRouteCd">
			<INPUT type="hidden" name="hidRouteNm">
			<INPUT type="hidden" name="hidStoreSelTimeCSV">
			<INPUT type="hidden" name="hidRouteGpSetCSV">
			<INPUT type="submit" name="submitBtn" style="display:none">
		</FORM>
		<% '=============更新用フォーム============== %>
		<FORM name="frmUpdate" action="meisai.asp" target="_self" method="post">
			<INPUT type="hidden" name="hidPhase" value="8">
			<INPUT type="hidden" name="hidEigyouCd" value="<% = Request("hidEigyouCd") %>">
			<INPUT type="hidden" name="hidWkTime" value="<% = agstrWkDate %>">
			<INPUT type="hidden" name="hidRouteNmConst" value="<% = agstrRouteNmConst %>">
			<INPUT type="hidden" name="hidEditaleRouteCd" value=false>
			<INPUT type="hidden" name="hidRouteCd">
			<INPUT type="hidden" name="hidRouteNm">
			<INPUT type="hidden" name="hidStoreSelTimeCSV">
			<INPUT type="hidden" name="hidRouteGpSetCSV">
			<INPUT type="submit" name="submitBtn" style="display:none">
		</FORM>
		<% '=============削除用フォーム============== %>
		<FORM name="frmDelete" action="meisai.asp" target="_self" method="post">
			<INPUT type="hidden" name="hidPhase" value="7">
			<INPUT type="hidden" name="hidEigyouCd" value="<% = Request("hidEigyouCd") %>">
			<INPUT type="hidden" name="hidWkTime" value="<% = agstrWkDate %>">
			<INPUT type="hidden" name="hidRouteNmConst" value="<% = agstrRouteNmConst %>">
			<INPUT type="hidden" name="hidEditaleRouteCd" value=false>
			<INPUT type="hidden" name="hidRouteCd">
			<INPUT type="hidden" name="hidRouteNm">
			<INPUT type="submit" name="submitBtn" style="display:none">
		</FORM>
	</BODY>
	</HTML>

<%
End Sub
%>

<%
Function asExecuteSQL(strSql, masterFlag)
'************************************************************************
'*  関数名　　: Sub asExecuteSQL() 
'*  版数　　　: 002
'*  機能概要　: データ登録処理を行い、結果HTMLを出力する
'*  引数　　　: マスタテーブルに対する実行の場合True
'*  戻り値　　: True:処理成功、Flase:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	asExecuteSQL = False
	
	On Error Resume Next
	
	objConn.execute strSql, aglngRecCnt
	
	If Err.Number <> 0 Then
		'エラー時、ログ出力
		If masterFlag Then
			Call csInsLog(0, xStr, 0, Err.Number, Err.Description, FALSE)
		End If
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
		
		'処理失敗時HTML出力
		Call asDisplayMsg(92)
		
		Exit Function
	End If
	
	If masterFlag Then
		'マスタ処理成功時、ログ出力
		Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If
	
	asExecuteSQL = True
End Function
%>

<%
Sub asUpdateHTML()
'************************************************************************
'*  関数名　　: Sub asUpdateHTML() 
'*  版数　　　: 002
'*  機能概要　: データ更新処理を行い、結果HTMLを出力する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xTemp
	Dim intPriority		'優先順位
	Dim strStoreTime	'時間
	Dim strTimeCSV		'時間CSV
	Dim strRouteGpCd	'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
	Dim strRuteGpSetCSV	'配送ﾙｰﾄｸﾞﾙｰﾌﾟCDのCSV
	
	On Error Resume Next
	
	'データベース接続
	Call cfConnectDatabase
	
	strTimeCSV = Request("hidStoreSelTimeCSV")
	strRuteGpSetCSV = Request("hidRouteGpSetCSV")
	
	'M_配送ﾙｰﾄﾊﾟﾀｰﾝ -- 存在チェック
	xStr = afGetSqlChkExisitsRoutePtnTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	objRS.Open xStr,objConn
	If objRS.EOF Then
		'すでに削除されている場合、エラー画面出力
		Call asDisplayMsg(1)
		'データベース接続解除
		Call cfCloseDatabase
		Exit Sub
	End If
	objRS.Close
	
	'店舗重複チェック
	For Each strRouteGpCd In split(strRuteGpSetCSV, ",")
		xStr = afGetSqlChkTyouhukuStore(aglngShiireCd, aglngEigyouCd, aglngRouteCd, strRouteGpCd, agstrWkDate)
		objRS.Open xStr,objConn
		If objRS.EOF = False Then
			'重複店舗が存在する
			Call asDisplayMsg(10)
			'データベース接続解除
			Call cfCloseDatabase
			Exit Sub
		End If
		'レコードクローズ
		objRS.Close
	Next
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
		
	'M_配送ﾙｰﾄ -- データ更新
	xStr = afGetSqlUpdateRuteTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, agstrRouteNm)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'WK_配送ﾙｰﾄﾊﾟﾀｰﾝ -- 時間更新
	intPriority = 0
	For Each strStoreTime In split(strTimeCSV, ",")
		xStr = afGetSqlUpdateWorkTblSetTime(Trim(strStoreTime), aglngShiireCd, aglngEigyouCd, intPriority, agstrWkDate)
		If Not asExecuteSQL(xStr, False) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		'次の優先順位
		intPriority = intPriority + 1
	Next
	
	'M_配送ﾙｰﾄﾊﾟﾀｰﾝ -- データ削除
	xStr = afGetSqlDeleteRutePtnTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_配送ﾙｰﾄﾊﾟﾀｰﾝ -- WK_配送ﾙｰﾄﾊﾟﾀｰﾝからデータ挿入
	xStr = afGetSqlInsertIntoRutePtnTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, agstrWkDate)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_配送ﾙｰﾄ設定 -- データ削除
	xStr = afGetSqlDeleteRouteSetTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_配送ﾙｰﾄ設定 -- データ挿入
	If Trim(strRuteGpSetCSV) = "" Then
		'配送ﾙｰﾄ設定がない場合、配送ﾙｰﾄｸﾞﾙｰﾌﾟCDが0のデータを作成	
		xStr = afGetSqlInsertRouteSetTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, 0)
		If Not asExecuteSQL(xStr, True) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		For Each strRouteGpCd In split(strRuteGpSetCSV, ",")
			xStr = afGetSqlInsertRouteSetTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, Trim(strRouteGpCd))
			If Not asExecuteSQL(xStr, True) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Sub
			End If
		Next
	End If
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	'データベース接続解除
	Call cfCloseDatabase
	'処理成功時HTML出力
	Call asDisplayMsg(4)
End sub
%>

<%
Sub asDeleteHTML()
'************************************************************************
'*  関数名　　: Sub asDeleteHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除処理を行い、結果HTMLを出力する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	On Error Resume Next
	
	'データベース接続
	Call cfConnectDatabase
	
	'M_配送ﾙｰﾄﾊﾟﾀｰﾝ -- 存在チェック
	xStr = afGetSqlChkExisitsRoutePtnTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	objRS.Open xStr,objConn
	If objRS.EOF Then
		'すでに削除されている場合、エラー画面出力
		Call asDisplayMsg(1)
		'データベース接続解除
		Call cfCloseDatabase
		Exit Sub
	End If
	objRS.Close
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	'M_配送ﾙｰﾄ -- データ削除
	xStr = afGetSqlDeleteRuteTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_配送ﾙｰﾄﾊﾟﾀｰﾝ -- データ削除
	xStr = afGetSqlDeleteRutePtnTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_配送ﾙｰﾄ設定 -- データ削除
	xStr = afGetSqlDeleteRouteSetTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	'データベース接続解除
	Call cfCloseDatabase
	
	'処理成功時HTML出力
	Call asDisplayMsg(3)
End sub
%>

<%
Sub asInsertHTML()
'************************************************************************
'*  関数名　　: Sub asInsertHTML() 
'*  版数　　　: 002
'*  機能概要　: データ登録処理を行い、結果HTMLを出力する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xTemp
	Dim intPriority		'優先順位
	Dim strStoreTime	'時間
	Dim strTimeCSV		'時間のCSV
	Dim strRouteGpCd	'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD
	Dim strRuteGpSetCSV	'配送ﾙｰﾄｸﾞﾙｰﾌﾟCDのCSV
	
	On Error Resume Next
	
	'データベース接続
	Call cfConnectDatabase
	
	strTimeCSV = Request("hidStoreSelTimeCSV")
	strRuteGpSetCSV = Request("hidRouteGpSetCSV")
	
	'M_配送ﾙｰﾄﾊﾟﾀｰﾝ -- 存在チェック
	xStr = afGetSqlChkExisitsRoutePtnTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	objRS.Open xStr,objConn
	If objRS.EOF = False Then
		'すでに登録されているとき、エラー画面出力
		Call asDisplayMsg(6)
		'データベース接続解除
		Call cfCloseDatabase
		Exit Sub
	End If
	objRS.Close
	
	'店舗重複チェック
	For Each strRouteGpCd In split(strRuteGpSetCSV, ",")
		xStr = afGetSqlChkTyouhukuStore(aglngShiireCd, aglngEigyouCd, aglngRouteCd, strRouteGpCd, agstrWkDate)
		objRS.Open xStr,objConn
		If objRS.EOF = False Then
			'重複店舗が存在する
			Call asDisplayMsg(10)
			'データベース接続解除
			Call cfCloseDatabase
			Exit Sub
		End If
		'レコードクローズ
		objRS.Close
	Next
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	'M_配送ﾙｰﾄ -- データ挿入
	xStr = afGetSqlInsertIntoRuteTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, agstrRouteNm)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'WK_配送ﾙｰﾄﾊﾟﾀｰﾝ -- 時間更新
	intPriority = 0
	For Each strStoreTime In split(strTimeCSV, ",")
		xStr = afGetSqlUpdateWorkTblSetTime(Trim(strStoreTime), aglngShiireCd, aglngEigyouCd, intPriority, agstrWkDate)
		If Not asExecuteSQL(xStr, False) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		'次の優先順位
		intPriority = intPriority + 1
	Next
	
	'M_配送ﾙｰﾄﾊﾟﾀｰﾝ -- WK_配送ﾙｰﾄﾊﾟﾀｰﾝからデータ挿入
	xStr = afGetSqlInsertIntoRutePtnTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, agstrWkDate)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_配送ﾙｰﾄ設定 -- データ削除
	xStr = afGetSqlDeleteRouteSetTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd)
	If Not asExecuteSQL(xStr, True) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_配送ﾙｰﾄ設定 -- データ挿入
	If Trim(strRuteGpSetCSV) = "" Then
		'配送ﾙｰﾄ設定がない場合、配送ﾙｰﾄｸﾞﾙｰﾌﾟCDが0のデータを作成	
		xStr = afGetSqlInsertRouteSetTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, 0)
		If Not asExecuteSQL(xStr, True) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		For Each strRouteGpCd In split(strRuteGpSetCSV, ",")
			xStr = afGetSqlInsertRouteSetTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, Trim(strRouteGpCd))
			If Not asExecuteSQL(xStr, True) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Sub
			End If
		Next
	End If
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	'データベース接続解除
	Call cfCloseDatabase
	
	'処理成功時HTML出力
	Call asDisplayMsg(2)
End Sub
%>

<%
Function asMakeWorkTable()
'************************************************************************
'*  関数名　　: asMakeWorkTable() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルの準備
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功・False:処理失敗
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xTemp
	
	On Error Resume Next
	
	asMakeWorkTable = False
	
	'データベース接続
	Call cfConnectDatabase
	
	'WK_配送ﾙｰﾄﾊﾟﾀｰﾝ -- データ削除
	xStr = afGetSqlClearWorkTbl()
	objConn.execute xStr, xTemp
	If Err.Number <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
		'データベース接続解除
		Call cfCloseDatabase
		Exit Function
	End If
	
	'登録・削除時のみ、M_配送ﾙｰﾄﾊﾟﾀｰﾝからワークテーブルにデータ挿入
	If Not blnEditaleRouteCd Then
		'WK_配送ﾙｰﾄﾊﾟﾀｰﾝ -- データ挿入
		xStr = afGetSqlSetupWorkTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, agstrWkDate)
		objConn.execute xStr, xTemp
		If Err.Number <> 0 Then
			'エラー時、ログ出力
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			'データベース接続解除
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	'データベース接続解除
	Call cfCloseDatabase
	
	asMakeWorkTable = True
End Function
%>

<%
Function asUpdateWorkTable()
'************************************************************************
'*  関数名　　: asUpdateWorkTable() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルの更新
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功・False:処理失敗
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim xTemp
	Dim intSelType		'ワーク操作タイプ
	Dim strStoreTime	'時間
	Dim intPriority		'優先順位
	Dim strTimeCSV		'時間
	Dim lngKigyoCd		'企業CD
	Dim lngStoreCd		'店舗CD
	
	On Error Resume Next
	
	asUpdateWorkTable = False
	
	intSelType = Request("hidStoreSelType")
	lngKigyoCd = Request("hidStoreSelkigyoCd")
	lngStoreCd = Request("hidStoreSelStoreCd")
	strTimeCSV = Request("hidStoreSelTimeCSV")
	
	'データベース接続
	Call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	'WK_配送ﾙｰﾄﾊﾟﾀｰﾝ -- 時間更新
	intPriority = 0
	For Each strStoreTime In split(strTimeCSV, ",")
		xStr = afGetSqlUpdateWorkTblSetTime(Trim(strStoreTime), aglngShiireCd, aglngEigyouCd, intPriority, agstrWkDate)
		objConn.execute xStr, xTemp
		If Err.Number <> 0 Then
			objConn.RollbackTrans
			'エラー時、ログ出力
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			'データベース接続解除
			Call cfCloseDatabase
			Exit Function
		End If
		'次の優先順位
		intPriority = intPriority + 1
	Next
			
	'操作タイプ毎処理
	Select Case intSelType
		Case 0	'データ追加
			xStr = afGetSqlAddStoreToWorkTbl(aglngShiireCd, aglngEigyouCd, lngKigyoCd, lngStoreCd, agstrWkDate)
		Case 1	'優先順位上げる
			xStr = afGetSqlUpdateWorkTblPriorityUp(aglngShiireCd, aglngEigyouCd, lngKigyoCd, lngStoreCd, agstrWkDate)
		Case 2	'優先順位下げる
			xStr = afGetSqlUpdateWorkTblPriorityDown(aglngShiireCd, aglngEigyouCd, lngKigyoCd, lngStoreCd, agstrWkDate)
		Case 3	'データ削除
			xStr = afGetSqlPreDeleteWorkTbl(aglngShiireCd, aglngEigyouCd, lngKigyoCd, lngStoreCd, agstrWkDate)
			objConn.execute xStr, xTemp
			If Err.Number <> 0 Then
				objConn.RollbackTrans
				'エラー時、ログ出力
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
				'データベース接続解除
				Call cfCloseDatabase
				Exit Function
			End If
			xStr = afGetSqlDeleteWorkTbl(aglngShiireCd, aglngEigyouCd, lngKigyoCd, lngStoreCd, agstrWkDate)
	End Select
	objConn.execute xStr, xTemp
	If Err.Number <> 0 Then
		objConn.RollbackTrans
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
		'データベース接続解除
		Call cfCloseDatabase
		Exit Function
	End If
		
	'ｺﾐｯﾄ
	objConn.CommitTrans
	'データベース接続解除
	Call cfCloseDatabase
	
	asUpdateWorkTable = True
End Function
%>

<%
Function asGetMeisaiData()
'************************************************************************
'*  関数名　　: asGetMeisaiData() 
'*  版数　　　: 001
'*  機能概要　: 明細画面用データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功、False:処理失敗
'*  備考　　　: 
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim agstrResultFlg
	
	asGetMeisaiData = False
	
	'データベース接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	'********* 検索条件 *********
	'企業データ取得
	xStr = afGetSqlSelectKigyoList(aglngShiireCd, aglngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcKigyoCnt, apstrSrcKigyoTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
		Case Else	'取得成功
			'企業コンボボックス連動JavaScriptの準備
			Call csMoveArray(apstrSrcKigyoTbl, cgintFirst)
	End Select
	'対象企業が存在しない場合、エラー画面表示
	If (apintSrcKigyoCnt <= 1) Then
		Response.Redirect("kigyouError.asp?menuBtnFlag=false")
		Exit Function
	End If
	
	'業態データ取得
	xStr = afGetSqlSelectGyoutaiList(aglngShiireCd, aglngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr, apintSrcGyoutaiCnt, apstrSrcGyoutaiTbl, false)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
		Case Else	'取得成功
			'企業コンボボックス連動JavaScriptの準備
			cgstrSecondValueNm	= "agValGyoutai"	'子リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "agTxtGyoutai"		'子リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "agCntGyoutai"	'子リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcGyoutaiTbl, cgintSecond)
			Call csMakeSecondArray(agstrResultFlg, apintSrcKigyoCnt, 0, 0, 1, 2)
	End Select
	
	'地区データ取得
	xStr = afGetSqlSelectAreaList(aglngShiireCd, aglngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr,apintSrcAreaCnt, apstrSrcAreaTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
		Case Else	'取得成功
			'企業コンボボックス連動JavaScriptの準備
			cgstrSecondValueNm	= "agValArea"	'子リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "agTxtArea"		'子リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "agCntArea"	'子リスト親毎カウント JAVA格納配列名
			Call csMoveArray(apstrSrcAreaTbl, cgintSecond)
			Call csMakeSecondArray(agstrResultFlg, apintSrcKigyoCnt, 0, 0, 1, 2)
	End Select
	
	'配送ルートグループマスタ取得
	xStr = afGetSqlSelectRouteGpList(aglngShiireCd, aglngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr,apintSrcRouteGpCnt, apstrSrcRouteGpTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	
	'********* 検索結果 *********
	'店舗マスタ取得
	xStr = afGetSqlSelectSrcStoreResultTbl(aglngShiireCd, aglngEigyouCd, agstrWkDate, agstrSrcKigyoCd, agstrSrcGyoutaiCd, agstrSrcAreaCd, agstrSrcRouteGpCd)
	agstrResultFlg = cfMkArraySearchData(xStr,apintStoreCnt, apstrStoreTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	
	'********* 配送ﾙｰﾄ・ﾙｰﾄｸﾞﾙｰﾌﾟ設定 *********
	'WK配送ﾙｰﾄﾊﾟﾀｰﾝ取得
	xStr = afGetSqlSelectWorkRoutePtnTbl(aglngShiireCd, aglngEigyouCd, agstrWkDate)
	agstrResultFlg = cfMkArraySearchData(xStr,apintRouteWKCnt, apstrRouteWKTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	
	'設定全店舗数取得
	xStr = afGetSqlSelectTotalStoreNum(aglngShiireCd, aglngEigyouCd)
	agstrResultFlg = cfMkArraySearchData(xStr,spintStoreTotalNum, spintStoreTotalTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	If spintStoreTotalNum <> 0 Then
		spintStoreTotalNum = spintStoreTotalTbl(0, 0)
	Else
		spintStoreTotalNum = 0
	End If
	
	'配送ﾙｰﾄｸﾞﾙｰﾌﾟ設定取得
	If blnEditaleRouteCd Then
		'新規登録の場合
		xStr = afGetSqlSelectRouteGpSettingTbl(aglngShiireCd, aglngEigyouCd, "", Session.SessionID, agstrWkDate)
	Else
		'変更・削除の場合
		xStr = afGetSqlSelectRouteGpSettingTbl(aglngShiireCd, aglngEigyouCd, aglngRouteCd, Session.SessionID, agstrWkDate)
	End If
	agstrResultFlg = cfMkArraySearchData(xStr,apintRouteGpCnt, apstrRouteGpTbl, False)
	Select Case agstrResultFlg
		Case SQL_NG	'取得エラー
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gmff80")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	
	'データベース接続解除
	Call cfCloseDatabase
	
	'正常終了
	asGetMeisaiData = True
	
End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
'************************************************************************
	Dim apstrMsg

	Select Case apintMsgCd
		Case 1
			apstrMsg = "配送ﾙｰﾄｺｰﾄﾞ「" & aglngRouteCd & "」は、他のユーザにより<br>データが削除されています"
		Case 2
			apstrMsg = "登録が終了しました"
		Case 3
			apstrMsg = "削除が終了しました"
		Case 4
			apstrMsg = "更新が終了しました"
		Case 6
			apstrMsg = "配送ﾙｰﾄｺｰﾄﾞ「" & aglngRouteCd & "」は登録済みです"
		Case 7
			apstrMsg = "配送ﾙｰﾄｺｰﾄﾞ「" & aglngRouteCd & "」は、他のユーザにより<br>データが削除されています"
		Case 10
			apstrMsg = "別ﾙｰﾄで同一店舗が存在します。<br>店舗またはｸﾞﾙｰﾌﾟを選択しなおしてください。"
		Case 92
			apstrMsg = "登録に失敗しました"
		Case 93
			apstrMsg = "削除に失敗しました"
		Case 94
			apstrMsg = "更新に失敗しました"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください" '& xstr
	End Select	
	
	%>
	<BODY>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<TR align="center">
			<TD NOWRAP align="center">
				<CENTER>
				<FONT color="red"><STRONG><%=apstrMsg%></STRONG></FONT>
	<%Select Case apintMsgCd
		Case 6, 10%>
				<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
					<INPUT type="hidden" name="hidPhase" value="2">
					<INPUT type="hidden" name="hidEigyouCd" value="<% = Request("hidEigyouCd") %>">
					<INPUT type="hidden" name="hidEditaleRouteCd" value=<% = Request("hidEditaleRouteCd") %>>
					<INPUT type="hidden" name="hidRouteCd" value="<% = aglngRouteCd %>">
					<INPUT type="hidden" name="hidRouteNm" value="<% = agstrRouteNm %>">
					<INPUT type="hidden" name="hidRouteNmConst" value="<% = agstrRouteNmConst %>">
					<INPUT type="hidden" name="hidWkTime" value="<% = agstrWkDate %>">
					<INPUT type="hidden" name="hidFirstDisplay" value=false>
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</FORM>
	<% End Select %>
				</CENTER>
			</TD>
		</TR>
		</TABLE>
	<%Select Case apintMsgCd
		Case 2, 3, 4%>
		<% 'リストリロード用フォーム %>
		<FORM name="frmListReload" action="list.asp" target="fraList" method="post">
			<INPUT type="hidden" name="hidKensakuHoukou" value="0">
			<INPUT type="hidden" name="hidRcdNumber" value="0">
			<INPUT type="hidden" name="selBusyoList" value="<% = Request("hidEigyouCd") %>">
			<INPUT type="submit" name="submitBtn" style="display:none">
		</FORM>
		<SCRIPT>
		<!--
		frmListReload.submitBtn.click();
		-->
		</SCRIPT>
	<% End Select %>
	</BODY>
	</HTML>
	<% 
End Sub
%>
    	         



