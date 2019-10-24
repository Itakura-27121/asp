<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : recipeset.asp
'*  版数　　　　　: 002
'*  機能概要　　　: レシピ設定画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/20 Ver 001 版数を001とする  by 林田
'*  更新履歴　　　: 2001/04/09 Ver 002 レシピ設定画面がページ設定可になったことによる変更	by 林田
'*  　　　　　　　: 2005/06/02 Ver 003 項目追加(発注制御区分)  by toho大森
'*  　　　　　　　: 2006/07/13 Ver 004 店舗レシピ、基本食材対応  by 山村
'*          　　  : 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim aplngKigyoCd		'企業CD
Dim aplngTenpoCd		'店舗CD
Dim aplngGyotaiCd		'業態CD
Dim apstrMenuCd			'ﾒﾆｭｰCD 
Dim apintMenuKbn		'ﾒﾆｭｰ区分(0:ﾒﾆｭｰ,1:半製品)
Dim apintOldNewKbn		'新旧区分(0:共通,1:旧ﾒﾆｭｰ,2:新ﾒﾆｭｰ)
Dim apintRecipeKbn		'ﾚｼﾋﾟ設定区分
Dim apstrDate

Dim apstrSessionID		'セッションID
Dim apstrWkTime			'作成日付
Dim apstrPhase			'更新フェーズ

Dim apintRecipeCnt		'ﾚｼﾋﾟ登録件数
Dim apstrRecipeData()	'ﾚｼﾋﾟﾃﾞｰﾀ
Dim apblnResult			'検索結果

Const COL_BSYOKUCD=0
Const COL_BSYOKUNM=1
Const COL_KSYOKUCD=2
Const COL_KSYOKUNM=3
Const COL_KIKAKU=4
Const COL_SU=5
Const COL_TANNI=6
Const COL_TANKA=7
Const COL_KINGAKU=8
Const COL_CAL=9
Const COL_CONTROL=10
Const COL_DEL=11
Const COL_SYOKUZAI=12

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
</head>

<SCRIPT Language="JavaScript">
<!--

history.forward(); //ブラウザの戻るボタンを無効化

var Win;
	
<%

	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
	
%>

function CommandRedrawOK(){
	parent.fraCommand.imgKousin.src="../images/koushin.gif";
	parent.fraCommand.imgKousin.disabled=false;
}
function CommandRedrawNone(){
	parent.fraCommand.imgKousin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKousin.disabled=true;
}

function asOpenWindow(pjKbn,pjLikeNm){
	frmSyokuzaiSet.hidOpenPhase.value=pjKbn;
	frmSyokuzaiSet.hidLikeNm.value=pjLikeNm;
	Win = window.open("","SyokuzaiSetWin","width=950,height=600,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
	frmSyokuzaiSet.submit();
}

function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}

function ajReKeisan(pjIdx){
var jSu=0;
var jKin=0;
var jCal=0;
var jIdx=0;

	if (frmKoushin.hidCount.value==1){
		if (frmKoushin.txtSuryo.value==""){return}
		jSu=cfChgStrToNum(frmKoushin.txtSuryo.value);
		idKingaku.innerText=cfChgNumToStr(csRoundNumber(jSu*frmKoushin.hidTanka.value,1,1),1);
		// add-sta 2009/06/04 by 鈴木 明細のカロリー表示を修正
		idCal.innerText=cfChgNumToStr(csRoundNumber(jSu*frmKoushin.hidCal.value,1,1),1);
		// add-end 2009/06/04 by 鈴木
		idKinKei.innerText=cfChgNumToStr(csRoundNumber(jSu*frmKoushin.hidTanka.value,1,1),1);
		idCalKei.innerText=csRoundNumber(jSu*frmKoushin.hidCal.value,1,1);
	}else{
		if (frmKoushin.txtSuryo[pjIdx].value==""){return}
		jSu=cfChgStrToNum(frmKoushin.txtSuryo[pjIdx].value);
		frmKoushin.hidKingaku[pjIdx].value=csRoundNumber(jSu*frmKoushin.hidTanka[pjIdx].value,1,1);
		idKingaku[pjIdx].innerText=cfChgNumToStr(frmKoushin.hidKingaku[pjIdx].value,1);
		frmKoushin.hidCalKei[pjIdx].value=csRoundNumber(jSu*frmKoushin.hidCal[pjIdx].value*10,1,1)/10;
		idCal[pjIdx].innerText=frmKoushin.hidCalKei[pjIdx].value;
		for (jIdx=0;jIdx<frmKoushin.hidCount.value;jIdx++){
			jKin=jKin+Number(frmKoushin.hidKingaku[jIdx].value);
			jCal=jCal+Number(frmKoushin.hidCalKei[jIdx].value*10);
		}
		idKinKei.innerText=cfChgNumToStr(jKin,1);
		idCalKei.innerText=jCal/10;		
	}
}

function ajSetData(pjIdx){
	if (frmKoushin.hidCount.value==1){
		if (frmKoushin.chkSeigyo.checked==true){
			frmKoushin.hidSeigyo.value=1}
		else{
			frmKoushin.hidSeigyo.value=0}
		if (frmKoushin.chkDel.checked==true){
			frmKoushin.hidDel.value=1}
		else{
			frmKoushin.hidDel.value=0}
	}else{	
		if (frmKoushin.chkSeigyo[pjIdx].checked==true){
			frmKoushin.hidSeigyo[pjIdx].value=1}
		else{
			frmKoushin.hidSeigyo[pjIdx].value=0}
		if (frmKoushin.chkDel[pjIdx].checked==true){
			frmKoushin.hidDel[pjIdx].value=1}
		else{
			frmKoushin.hidDel[pjIdx].value=0}
	}
}


//-->
</script>

<%

	'フォーマット関数呼び出し
	call csRoundNumber
	call cfChgNumToStr
	call cfChgStrToNum

	'メイン
	call asMain
	'データベースクローズ
	call cfCloseDatabase
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if Not(cfConnectDatabase) then	'DB接続
		call asErrorHTML(100)
		exit sub
	end if

	'変数にセット
	call asDataSet

	'画面フェイズ
	select Case apstrPhase
	Case "1"
	'更新モード
		if  Not(afWkUpd) then exit sub
		if afUpdTable then
			call asErrorHTML(1)
		end if
	case "2"
		if Not(afWkUpd) then exit sub
		if Not(afMakeData) then exit sub
		'HTML文作成
		call asEditHTML
	Case else
	'HTML文作成
		'対象データを配列に格納する
		if Not(afCreateWk) then exit sub
		if Not(afMakeData) then exit sub
		'HTML文作成
		call asEditHTML
	End select

End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/20 Ver 001 版数を001とする  by 林田
'************************************************************************

	'一番初めのみセッションIDと作成日付をゲット
	if Request("hidWkTime") = "" then
		apstrWkTime = cfSetDatetime()
	else
		apstrWkTime = Request("hidWkTime")
	end if
	'SESSIONID
	apstrSessionID  = SESSION.SessionID
	'フェイズ設定
	apstrPhase = Request("hidPhase")	
	
	apstrDate = Request("hidYoyaku")
	if apstrDate="" then
		apstrDate=Format(now,"yyyy/mm/dd")
	end if
					
	'企業コード
	aplngKigyoCd = Session("wk_ComCD")
	'業態コード
	aplngGyotaiCd = Request("selGyotaiList")				
	'店舗コード
	aplngTenpoCd = Request("selTenpoList")				
	'メニューコード
	apstrMenuCd = Request("hidmenuCd")
	'半製品区分
	apintMenuKbn = Request("radMenuKbn")
	'ﾚｼﾋﾟ設定区分
	apintRecipeKbn = Request("radRecipeKbn")
	if apintRecipeKbn="0" then
		aplngGyotaiCd=0
	end if
	'新旧区分
	apintOldNewKbn = Request("radOldNewKbn")
	if apintOldNewKbn="" then
		apintOldNewKbn=0
	end if
	if apintMenuKbn=1 then
		apintOldNewKbn=0
	end if
	
End sub
%>

<%
function afMakeData()
'************************************************************************
'*  関数名　: Sub afMakeData() 
'*  版数　　　: 002
'*  機能概要　: データを変数に格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2001/03/27 Ver 002 単価の抽出方法の変更	by 林田
'*  　　　　　: 2005/06/02 Ver 003 項目追加(発注制御区分)  by toho大森
'*  　　　　　: 2006/07/13 Ver 004 店舗ﾚｼﾋﾟ,基本食材機能追加  by 山村
'************************************************************************
Dim xSql
	
	afMakeData=false

	'	ワークファイルをSELECT
	xSql = " SELECT " 
	xSql = xSql & " 基本食材CD"
	xSql = xSql & ",基本食材名" 
	xSql = xSql & ",特定食材CD"
	xSql = xSql & ",特定食材名" 
	xSql = xSql & ",規格" 
	xSql = xSql & ",数量" 
	xSql = xSql & ",調理単位" 
	xSql = xSql & ",単価" 
	xSql = xSql & ",金額" 
	xSql = xSql & ",ｶﾛﾘｰ" 
	xSql = xSql & ",発注制御区分" 
	xSql = xSql & ",削除ﾌﾗｸﾞ" 
	xSql = xSql & ",食材CD" 
	xSql = xSql & " FROM WM_ﾚｼﾋﾟ"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'" 
	xSql = xSql & " AND 作成日時='" & apstrWkTime & "'" 
	xSql = xSql & " AND 識別=1" 
	xSql = xSql & " ORDER BY 大分類CD,基本食材CD,特定食材CD,食材CD"

	'検索結果を配列に格納
	apblnResult =  cfMkArraySearchData(xSql,apintRecipeCnt,apstrRecipeData,false)

	if apblnResult=SQL_NG then
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	end if	

	afMakeData=true
	
End function
%>

<%
Function afCreateWk()
'************************************************************************
'*  関数名　　: Function afCreateWk() 
'*  版数　　　: 002
'*  機能概要　: ワークファイル作成(一度目以外→一度目はストアドにて作成)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/09 Ver 001 版数を001とする  by 林田 
'*  　　　　　: 2001/04/20 Ver 002 更新後、ﾛｸﾞをはくように変更  by 林田
'*  　　　　　: 2005/06/02 Ver 003 項目追加(発注制御区分)  by toho大森
'*  　　　　　: 2006/07/13 Ver 004 店舗ﾚｼﾋﾟ、基本食材対応  by 山村
'************************************************************************
Dim xSql		'SQL
Dim xKSyokuzai()
Dim xCnt
Dim xUpdSyokuzai()
Dim xTemp

Dim xIdx	'ループカウンタ


on error resume next

	afCreateWk = false

	xSql = "INSERT INTO WM_ﾚｼﾋﾟ ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",識別"
	xSql = xSql & ",削除ﾌﾗｸﾞ"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",食材CD"
	xSql = xSql & ",食材名"
	xSql = xSql & ",基本食材CD"
	xSql = xSql & ",基本食材名"
	xSql = xSql & ",特定食材CD"
	xSql = xSql & ",特定食材名"
	xSql = xSql & ",規格"
	xSql = xSql & ",数量"
	xSql = xSql & ",調理単位"
	xSql = xSql & ",単価"
	xSql = xSql & ",金額"
	xSql = xSql & ",ｶﾛﾘｰ"
	xSql = xSql & ",発注制御区分)"
	'SELECT
	xSql = xSql & " SELECT"
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrWkTime & "'"
	xSql = xSql & ",1"
	xSql = xSql & ",0"
	xSql = xSql & ",IsNull(WK_企業食材.大分類CD,M_基本食材.大分類CD)"
	xSql = xSql & ",''"
	xSql = xSql & ",''"
	xSql = xSql & ",WK_ﾚｼﾋﾟ.基本食材CD"
	xSql = xSql & ",IsNull(M_基本食材.食材略称,'')"
	xSql = xSql & ",WK_ﾚｼﾋﾟ.食材CD"
	xSql = xSql & ",IsNull(WK_企業食材.企業食材名称,'')"
	xSql = xSql & ",IsNull(WK_企業食材.規格,'')"
	xSql = xSql & ",WK_ﾚｼﾋﾟ.使用数量"
	xSql = xSql & ",単位名称"
	xSql = xSql & ",CASE WHEN 売価 is Null THEN M_基本食材.標準単価 ELSE ROUND(CASE WHEN 調理倍率=0 THEN 0 ELSE 売価/調理倍率 END,2) END"
	xSql = xSql & ",0"
	xSql = xSql & ",Round(IsNull(M_ｶﾛﾘｰ.ｶﾛﾘｰ/M_ｶﾛﾘｰ.換算係数,0),1)"
	xSql = xSql & ",WK_ﾚｼﾋﾟ.発注制御区分"
	xSql = xSql & " FROM"
	'ﾒｲﾝ
	select case apintRecipeKbn
	case "3"
		xSql = xSql & " (SELECT 企業CD,店舗CD KeyCD,ﾒﾆｭｰCD,基本食材CD,食材CD,使用数量,発注制御区分 FROM M_店舗ﾚｼﾋﾟ"
		xSql = xSql & "  WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & " AND ﾒﾆｭｰCD='" & apstrMenuCd & "'" 
		xSql = xSql & "   AND ﾒﾆｭｰ区分=" & apintMenuKbn & " AND 新旧区分=" & apintOldNewKbn
		xSql = xSql & " ) WK_ﾚｼﾋﾟ"
	case else
		xSql = xSql & " (SELECT 企業CD,業態CD KeyCD,ﾒﾆｭｰCD,基本食材CD,食材CD,使用数量,発注制御区分 FROM M_ﾚｼﾋﾟ"
		xSql = xSql & "  WHERE 企業CD=" & aplngKigyoCd & " AND 業態CD=" & aplngGyotaiCd & " AND ﾒﾆｭｰCD='" & apstrMenuCd & "'" 
		xSql = xSql & "   AND ﾒﾆｭｰ区分=" & apintMenuKbn & " AND 新旧区分=" & apintOldNewKbn
		if apintRecipeKbn=0 then
			xSql = xSql & " AND ﾚｼﾋﾟ区分=3" 
		else
			xSql = xSql & " AND ﾚｼﾋﾟ区分=" & cint(apintRecipeKbn)-1 
		end if
		xSql = xSql & " ) WK_ﾚｼﾋﾟ"
	end select
	'JOIN
	xSql = xSql & " LEFT JOIN M_基本食材"
	xSql = xSql & "  ON WK_ﾚｼﾋﾟ.企業CD=M_基本食材.企業CD"
	xSql = xSql & " AND WK_ﾚｼﾋﾟ.基本食材CD=M_基本食材.基本食材CD"
	'食材ﾏｽﾀJOIN
	if aplngTenpoCd<>"" then
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称"
		xSql = xSql & " ,CASE WHEN 半製品区分=1 THEN 半製品原価 ELSE CASE WHEN 新仕入先開始日>'" & apstrDate & "'"
		xSql = xSql & "  THEN CASE WHEN 新単価開始日>'" & apstrDate & "' THEN 店舗旧売価 ELSE 店舗新売価 END"
		xSql = xSql & "  ELSE CASE WHEN 新新単価開始日>'" & apstrDate & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END END END 売価"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 規格 ELSE 新規格 END 規格"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		xSql = xSql & " FROM VM_企業店舗食材"
		xSql = xSql & "  WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd 
		xSql = xSql & " ) WK_企業食材"
		xSql = xSql & "  ON WK_ﾚｼﾋﾟ.企業CD=WK_企業食材.企業CD"
		xSql = xSql & " AND WK_ﾚｼﾋﾟ.食材CD=WK_企業食材.企業食材CD"
	else
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " (SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "'"
		xSql = xSql & "  THEN CASE WHEN 新単価開始日>'" & apstrDate & "' THEN 店舗旧売価 ELSE 店舗新売価 END"
		xSql = xSql & "  ELSE CASE WHEN 新新単価開始日>'" & apstrDate & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END END 売価"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 規格 ELSE 新規格 END 規格"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		xSql = xSql & " ,CASE WHEN 新仕入先開始日>'" & apstrDate & "' THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		xSql = xSql & " FROM VM_企業業態食材"
		xSql = xSql & "  WHERE 企業CD=" & aplngKigyoCd 
		if aplngGyotaiCd<>"0" then
			xSql = xSql & "  AND 業態CD=" & aplngGyotaiCd 
		end if
		xSql = xSql & " UNION SELECT 企業CD,企業食材CD,大分類CD,調理単位CD,調理倍率,企業食材名称"
		xSql = xSql & " ,半製品原価 売価"
		xSql = xSql & " ,'' 規格,'',0"
		xSql = xSql & " FROM M_企業食材"
		xSql = xSql & "  WHERE 企業CD=" & aplngKigyoCd & " AND 半製品区分=1"  
		xSql = xSql & " ) WK_企業食材"
		xSql = xSql & "  ON WK_ﾚｼﾋﾟ.企業CD=WK_企業食材.企業CD"
		xSql = xSql & " AND WK_ﾚｼﾋﾟ.食材CD=WK_企業食材.企業食材CD"
	end if
	xSql = xSql & " LEFT JOIN M_ｶﾛﾘｰ"
	xSql = xSql & "  ON WK_企業食材.企業CD=M_ｶﾛﾘｰ.企業CD"
	xSql = xSql & " AND WK_企業食材.企業食材CD=M_ｶﾛﾘｰ.企業食材CD"
	xSql = xSql & " AND IsNull(WK_企業食材.業者食材CD,'')=M_ｶﾛﾘｰ.業者食材CD"
	xSql = xSql & " AND IsNull(WK_企業食材.仕入先CD,0)=M_ｶﾛﾘｰ.業者CD"
	xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql & "   ON IsNull(WK_企業食材.調理単位CD,M_基本食材.調理単位CD)=M_単位.単位CD"
	objConn.execute xSql
	
	if Err.number<>0 then
		call asErrorHTML(99)
		exit function
	end if

	'基本食材選択時
	xSql = " SELECT "
	xSql = xSql & " 基本食材CD "
	xSql = xSql & " FROM WM_ﾚｼﾋﾟ"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'" 
	xSql = xSql & " AND 作成日時='" & apstrWkTime & "'" 
	xSql = xSql & " AND 特定食材CD=''" 
	xSql = xSql & " AND 識別=1" 
	xSql = xSql & " ORDER BY 1"
	select case cfMkArraySearchData(xSql,xCnt,xKSyokuzai,false)
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	case SQL_SUCCESS
		for xIdx=0 to xCnt-1
			xSql = "SELECT TOP 1"
			xSql = xSql & " WK_ﾒｲﾝ.調理倍率" 
			xSql = xSql & ",CASE WHEN WK_食材.新仕入先開始日>'" & apstrDate & "'"
			xSql = xSql & "  THEN CASE WHEN WK_食材.新単価開始日>'" & apstrDate & "' THEN WK_食材.店舗旧売価 ELSE WK_食材.店舗新売価 END"
			xSql = xSql & "  ELSE CASE WHEN WK_食材.新新単価開始日>'" & apstrDate & "' THEN WK_食材.新店舗旧売価 ELSE WK_食材.新店舗新売価 END END 売価"
			xSql = xSql & ",CASE WHEN WK_食材.新仕入先開始日>'" & apstrDate & "' THEN WK_食材.規格 ELSE WK_食材.新規格 END 規格"
			xSql = xSql & ",WK_ﾒｲﾝ.企業食材CD" 
			xSql = xSql & ",WK_食材.企業食材名称" 
			xSql = xSql & ",Round(IsNull(M_ｶﾛﾘｰ.ｶﾛﾘｰ/M_ｶﾛﾘｰ.換算係数,0),1)"
			xSql = xSql & " FROM (SELECT * FROM M_基本食材選択 WHERE 企業CD=" & aplngKigyoCd & " AND 基本食材CD='" & xKSyokuzai(0,xIdx) & "') WK_ﾒｲﾝ"
			if aplngTenpoCd="" then
				xSql = xSql & " INNER JOIN (SELECT * FROM VM_企業業態食材 WHERE 企業CD=" & aplngKigyoCd 
				if aplngGyotaiCd<>"0" then
					xSql = xSql & "  AND 業態CD=" & aplngGyotaiCd 
				end if
				xSql = xSql & ") WK_食材"
			else
				xSql = xSql & " INNER JOIN (SELECT * FROM VM_企業店舗食材 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & ") WK_食材"
			end if
			xSql = xSql & "  ON WK_ﾒｲﾝ.企業CD=WK_食材.企業CD"
			xSql = xSql & " AND WK_ﾒｲﾝ.企業食材CD=WK_食材.企業食材CD"
			xSql = xSql & " LEFT JOIN M_ｶﾛﾘｰ"
			xSql = xSql & "  ON WK_食材.企業CD=M_ｶﾛﾘｰ.企業CD"
			xSql = xSql & " AND WK_食材.企業食材CD=M_ｶﾛﾘｰ.企業食材CD"
			xSql = xSql & " AND IsNull((CASE WHEN WK_食材.新仕入先開始日>'" & apstrDate & "' THEN WK_食材.業者食材CD ELSE WK_食材.新業者食材CD END),'')=M_ｶﾛﾘｰ.業者食材CD"
			xSql = xSql & " ORDER BY WK_ﾒｲﾝ.優先順位"
			select case cfMkArraySearchData(xSql,xTemp,xUpdSyokuzai,false)
			case SQL_NG
			'Dbエラー時処理
				call asErrorHTML(99)
				exit Function
			case SQL_SUCCESS
				xSql = "UPDATE WM_ﾚｼﾋﾟ SET"
				if xUpdSyokuzai(0,0) = "0" then
					xSql = xSql & " 単価=" & xUpdSyokuzai(1,0)
				else
					xSql = xSql & " 単価=" & xUpdSyokuzai(1,0)/xUpdSyokuzai(0,0) 
				end if
				xSql = xSql & ",規格='" & xUpdSyokuzai(2,0) & "'"
				xSql = xSql & ",食材CD='" & xUpdSyokuzai(3,0) & "'"
				xSql = xSql & ",食材名='" & xUpdSyokuzai(4,0) & "'"
				xSql = xSql & ",ｶﾛﾘｰ=" & xUpdSyokuzai(5,0) 
				xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'" 
				xSql = xSql & " AND 作成日時='" & apstrWkTime & "'" 
				xSql = xSql & " AND 基本食材CD='" & xKSyokuzai(0,xIdx) & "'" 
				xSql = xSql & " AND 識別=1" 
				objConn.execute xSql
	
				if Err.number<>0 then
					call asErrorHTML(99)
					exit function
				end if
			end select
				
		next
	end select
	
	afCreateWk = true

end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 002
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2001/03/27 Ver 002 単価の抽出方法の変更	by 林田
'*  　　　　　: 2005/06/02 Ver 003 項目追加(発注制御区分)  by toho大森
'*  　　　　　: 2006/07/13 Ver 004 店舗ﾚｼﾋﾟ、基本食材対応によるレイアウト変更 by 山村
'*          　: 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xIdx	'ループカウンタ
Dim xChecked
Dim xDelChecked
Dim xBgColor
Dim xHtml
Dim xHtml2
Dim xCalKei
Dim xKinkei
Dim xSu

%>		
<BODY onload="CommandRedrawOK();asWindowChk();" onunload="asWindowChk();">

	<form action="recipeset.asp" method="post" name="frmKoushin" target="fraRecipeMeisai" onsubmit="return false">
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<TR height="26px">
		<TD width="10%" align="left">
			<INPUT type="button" value="食材追加" name=btnUp style="WIDTH: 75px" 
					onclick="asOpenWindow('','');">
		</TD>
		<TD width="80%" align="center">
			<TABLE  ALIGN="center" width="200px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<%=MASTER_TABLE_BORDERCOLOR%> bordercolordark=<%=MASTER_TABLE_BORDERCOLORDARK%> bordercolorlight=<%=MASTER_TABLE_BORDERCOLORLIGHT%>>
			<TR height="100%">		
				<TD NOWRAP ALIGN="center" bgcolor=<%=MASTER_TABLE_TITLE%>>
					<FONT color=white>件数：<b><%=apintRecipeCnt%></b>件</FONT></TD></TR>	
			</TABLE>	
		</TD></TR>
	</TABLE>		
			
	<TABLE WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<%=MASTER_TABLE_BORDERCOLOR %> bordercolordark=<%=MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<%=MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr height="22px" bgcolor=<%=MASTER_TABLE_TITLE%> >
		<td noWrap ALIGN="center" colspan="2"><font color="white">基本食材</font></td>
		<td noWrap ALIGN="center" colspan="3"><font color="white">企業食材</font></td>
		<td noWrap width="7%" ALIGN="center" rowspan="2"><font color="white">使用数量</font></td>
		<td noWrap width="7%" ALIGN="center" rowspan="2"><font color="white">調理<br>単位</font></td>
		<td noWrap width="7%" ALIGN="center" rowspan="2"><font color="white">単価</font></td>
		<td noWrap width="8%" ALIGN="center" rowspan="2"><font color="white">金額</font></td>
		<td noWrap width="4%" ALIGN="center" rowspan="2"><font color="white">ｶﾛﾘｰ</font></td>
		<td noWrap width="2%" ALIGN="center" rowspan="2"><font color="white">発注<br>制御</font></td>
		<td noWrap width="2%"ALIGN="center" rowspan="2"><font color="white">削除</font></td>
	<tr height="22px" bgcolor=<%=MASTER_TABLE_TITLE%> >
		<td noWrap width="9%" ALIGN="center"><font color="white">食材ｺｰﾄﾞ</font></td>
		<td noWrap width="16%" ALIGN="center"><font color="white">食材略称</font></td>
		<td noWrap width="9%" ALIGN="center"><font color="white">食材ｺｰﾄﾞ</font></td>
		<td noWrap width="22%" ALIGN="center"><font color="white">企業食材名称</font></td>
		<td noWrap width="11%" ALIGN="center"><font color="white">規格</font></td>
	</tr>
<%

	for xIdx = 0 to apintRecipeCnt-1
		if clng(apstrRecipeData(COL_CONTROL,xIdx))=1 then
			xChecked="checked"
		else
			xChecked=""
		end if
		if clng(apstrRecipeData(COL_DEL,xIdx))=1 then
			xDelChecked="checked"
		else
			xDelChecked=""
		end if
		
		if apstrRecipeData(COL_BSYOKUCD,xIdx)<>"" and apstrRecipeData(COL_SYOKUZAI,xIdx)="" and apstrRecipeData(COL_KSYOKUCD,xIdx)="" then
			xBgColor="Khaki"
		else
			xBgColor=MASTER_TABLE_FIELD
		end if
		
		if apstrRecipeData(COL_BSYOKUCD,xIdx)<>"" then
			xHtml="<a href=" & chr(34) & "Javascript:asOpenWindow('" & apstrRecipeData(COL_BSYOKUCD,xIdx) & "','" & apstrRecipeData(COL_BSYOKUNM,xIdx) & "')" & chr(34) & ">" & apstrRecipeData(COL_BSYOKUCD,xIdx) & "</a>"
			xHtml2="<a href=" & chr(34) & "Javascript:asOpenWindow('" & apstrRecipeData(COL_BSYOKUCD,xIdx) & "','" & apstrRecipeData(COL_BSYOKUNM,xIdx) & "')" & chr(34) & ">" & apstrRecipeData(COL_BSYOKUNM,xIdx) & "</a>"
		else
			xHtml=cfSetSpace(apstrRecipeData(COL_BSYOKUCD,xIdx))
			xHtml2=cfSetSpace(apstrRecipeData(COL_BSYOKUNM,xIdx))
		end if
		xCalKei=ccur(xCalKei)+ccur(Round(apstrRecipeData(COL_SU,xIdx)*apstrRecipeData(COL_CAL,xIdx)*10)/10)
		xKinkei=clng(xKinkei)+clng(cfRoundFormatNumber(apstrRecipeData(COL_SU,xIdx)*apstrRecipeData(COL_TANKA,xIdx),0))
		if apstrRecipeData(COL_SU,xIdx)="0" then
			xSu=""
		else
			xSu=apstrRecipeData(COL_SU,xIdx)
		end if
%>
	<tr height="22px" bgcolor=<%=xBgColor%> >
		<td noWrap ALIGN="right"><%=xHtml%>
			<input type="hidden" name="hidBSyokuzaiCD" value="<%=apstrRecipeData(COL_BSYOKUCD,xIdx)%>"></td>
		<td ALIGN="left"><%=xHtml2%></td>
		<td noWrap ALIGN="right"><%=cfSetSpace(apstrRecipeData(COL_KSYOKUCD,xIdx))%>
			<input type="hidden" name="hidSyokuzaiCD" value="<%=apstrRecipeData(COL_KSYOKUCD,xIdx)%>"></td>
		<td ALIGN="left"><%=cfSetSpace(apstrRecipeData(COL_KSYOKUNM,xIdx))%></td>
		<td ALIGN="left"><%=cfSetSpace(apstrRecipeData(COL_KIKAKU,xIdx))%></td>
		<td ALIGN="center">
			<INPUT type="text" name="txtSuryo" style="HEIGHT: 20px; WIDTH: 100%" maxlength="11" style="text-align:right"
				   value="<%=xSu%>"
				   onBlur="ajReKeisan(<%=xIdx%>)">
		<td ALIGN="left"><%=cfSetSpace(apstrRecipeData(COL_TANNI,xIdx))%></td>
		<td noWrap ALIGN="right"><%=FormatNumber(cfSetZero(apstrRecipeData(COL_TANKA,xIdx)),2,-1,0,-1)%></td>
		<td noWrap ALIGN="right" id="idKingaku"><%=FormatNumber(MyRound(apstrRecipeData(COL_SU,xIdx)*apstrRecipeData(COL_TANKA,xIdx),0),0,,,-1)%></td>
		<td noWrap ALIGN="right" id="idCal"><%=MyRound(apstrRecipeData(COL_SU,xIdx)*apstrRecipeData(COL_CAL,xIdx),1)%></td>
		<td align="center">
			<INPUT type="checkbox" name="chkSeigyo" style="WIDTH: 34px; HEIGHT: 20px" value="1"<%=xChecked%> onclick="ajSetData(<%=xIdx%>);">
			<INPUT type="hidden" name="hidSeigyo" value="<%=apstrRecipeData(COL_CONTROL,xIdx)%>"></td>
		<td align="center">
			<INPUT type="checkbox" name="chkDel" style="WIDTH: 34px; HEIGHT: 20px" value="1" <%=xDelChecked%> onclick="ajSetData(<%=xIdx%>);">
			<INPUT type="hidden" name="hidDel" value="0">
			<INPUT type="hidden" name="hidTanka" value="<%=apstrRecipeData(COL_TANKA,xIdx)%>">
			<INPUT type="hidden" name="hidCal" value="<%=apstrRecipeData(COL_CAL,xIdx)%>">
			<INPUT type="hidden" name="hidCalKei" value="<%=MyRound(apstrRecipeData(COL_SU,xIdx)*apstrRecipeData(COL_CAL,xIdx),1)%>">
			<INPUT type="hidden" name="hidKingaku" value="<%=MyRound(apstrRecipeData(COL_SU,xIdx)*apstrRecipeData(COL_TANKA,xIdx),0)%>">
		</td>
	</tr>
<%
		next
%>			
	<tr height="22px" bgcolor=<%=MASTER_TABLE_TITLE%> >
		<td noWrap ALIGN="right" colspan="8"><font color="white">合計</font></td>
		<td noWrap ALIGN="right" bgcolor=<%=MASTER_TABLE_FIELD%> id="idKinKei" ><%=FormatNumber(cfSetZero(xKinkei),0,,,-1)%></td>
		<td noWrap ALIGN="right" bgcolor=<%=MASTER_TABLE_FIELD%> id="idCalKei" ><%=cfSetZero(xCalKei)%></td>
		<td noWrap ALIGN="right" colspan="2">&nbsp;</td></tr>
		
		<input type="hidden" name="selGyotaiList" value=<%=aplngGyotaiCd%>>
		<input type="hidden" name="selTenpoList" value=<%=aplngTenpoCd%>>
		<input type="hidden" name="radMenuKbn" value=<%=apintMenuKbn %>>
		<input type="hidden" name="radOldNewKbn" value=<%=apintOldNewKbn%>>
		<input type="hidden" name="radRecipeKbn" value=<%=apintRecipeKbn%>>
		<input type="hidden" name="hidmenuCd" value="<%=apstrMenuCd%>">
		<INPUT type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<INPUT type="hidden" name="hidKousinFLG" value="1">
		<INPUT type="hidden" name="hidPhase">
		<INPUT type="hidden" name="hidCount" value="<%=xIdx%>">
		<input type="hidden" name="hidYoyaku" value="<%=apstrDate%>">
	</form>

	<form action="defaultsyokuzai.asp" method="post" name="frmSyokuzaiSet" target="SyokuzaiSetWin" onsubmit="return false">
		<input type="hidden" name="selGyotaiList" value=<%=aplngGyotaiCd%>>
		<input type="hidden" name="selTenpoList" value=<%=aplngTenpoCd%>>
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<input type="hidden" name="hidLikeNm" value="">
		<input type="hidden" name="radMenuKbn" value=<%=Request("radMenuKbn")%>>
		<input type="hidden" name="hidmenuCd" value="<%=apstrMenuCd%>">
		<input type="hidden" name="hidOpenPhase" value="1">
		<input type="hidden" name="hidYoyaku" value="<%=apstrDate%>">
	</form>
	
</BODY>
</HTML>
<%
end sub
%>
<%
function afWkUpd()
'************************************************************************
'*  関数名　　: afWkUpd() 
'*  版数　　　: 001
'*  機能概要　: ワーク更新
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xSyokuzai
Dim xBaseSyokuzai
Dim xSu
Dim xDel
Dim xControl
Dim xIdx

on error resume next

	afWkUpd=false
	
	xSyokuzai = Split(Request("hidSyokuzaiCD") & ",*",",")			'食材CD
	xBaseSyokuzai = Split(Request("hidBSyokuzaiCD") & ",*",",")	'基本食材CD
	xSu = Split(Request("txtSuryo"),",")					'数量
	xDel = Split(Request("hidDel"),",")
	xControl = Split(Request("hidSeigyo"),",")
	
	for xIdx=0 to ubound(xSu)
		if Trim(xDel(xIdx))="" then
			xDel(xIdx)=0
		end if
		if Trim(xControl(xIdx))="" then
			xControl(xIdx)=0
		end if
	
		if Not isNumeric(xSu(xIdx)) then
			xSu(xIdx)=0
		end if
				
		xSql = "UPDATE WM_ﾚｼﾋﾟ SET"
		xSql = xSql & " 数量=" & xSu(xIdx)
		xSql = xSql & ",削除ﾌﾗｸﾞ=" & xDel(xIdx)
		xSql = xSql & ",発注制御区分=" & xControl(xIdx)
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
		xSql = xSql & " AND 基本食材CD='" & Trim(xBaseSyokuzai(xIdx)) & "'"
		xSql = xSql & " AND 特定食材CD='" & Trim(xSyokuzai(xIdx)) & "'"
		xSql = xSql & " AND 識別=1"
		
		objConn.execute xSql
		
		if Err.number<>0 then
			call asErrorHTML(99)
			exit function
		end if
	
	next
	
	afWkUpd=true
	
end function
%>

<%
function afUpdTable()
'************************************************************************
'*  関数名　　: Sub afUpdTable() 
'*  版数　　　: 002
'*  機能概要　: テーブル更新
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/22 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2001/04/20 Ver 002 更新後、ﾛｸﾞをはくように変更  by 林田
'*  　　　　　: 2005/06/02 Ver 003 項目追加(発注制御区分)  by toho大森
'*  　　　　　: 2006/07/14 Ver 004 全面見直し WKから更新するように変更 By 山村
'*          　: 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql
Dim xIdx
Dim xTblNm
Dim xKeyNm
Dim xKeyCd
Dim xCnt

on error resume next

	afUpdTable=false
	
	'WKより取得
	if cint(apintRecipeKbn)=3 then
		xTblNm="M_店舗ﾚｼﾋﾟ"
		xKeyNm="店舗CD"
		xKeyCd=aplngTenpoCd
	else
		xTblNm="M_ﾚｼﾋﾟ"
		xKeyNm="業態CD"
		xKeyCd=aplngGyotaiCd
	end if
	
	objConn.BeginTrans
	
	xSql = "DELETE FROM " & xTblNm
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql & " AND " & xKeyNm & "=" & xKeyCd
	xSql = xSql & " AND ﾒﾆｭｰCD='" & apstrMenuCd & "'"
	xSql = xSql & " AND ﾒﾆｭｰ区分=" & apintMenuKbn 
	xSql = xSql & " AND 新旧区分=" & apintOldNewKbn 
	select case cint(apintRecipeKbn)
	case 0
		xSql = xSql & " AND ﾚｼﾋﾟ区分=3"  
	case 3
	case else
		xSql = xSql & " AND ﾚｼﾋﾟ区分=" & cint(apintRecipeKbn)-1 
	end select
	objConn.execute xSql, xCnt
		
	if Err.number<>0 then
		objConn.RollbackTrans
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asErrorHTML(99)
		exit function
	else
		CALL csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	xSql = "INSERT INTO " & xTblNm & "("
	xSql = xSql & " 企業CD"
	xSql = xSql & "," & xKeyNm
	xSql = xSql & ",ﾒﾆｭｰCD"
	xSql = xSql & ",ｻﾌﾞﾒﾆｭｰCD"
	xSql = xSql & ",新旧区分"
	xSql = xSql & ",基本食材CD"
	xSql = xSql & ",食材CD"
	xSql = xSql & ",ﾒﾆｭｰ区分"
	if cint(apintRecipeKbn)<>3 then
		xSql = xSql & ",ﾚｼﾋﾟ区分"
	end if
	xSql = xSql & ",発注制御区分"
	xSql = xSql & ",使用数量"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " SELECT"
	xSql = xSql & " " & aplngKigyoCd	
	xSql = xSql & "," & xKeyCd
	xSql = xSql & ",'" & apstrMenuCd & "'"
	xSql = xSql & ",0" 
	xSql = xSql & "," & apintOldNewKbn
	xSql = xSql & ",基本食材CD" 
	xSql = xSql & ",特定食材CD" 
	xSql = xSql & "," & apintMenuKbn
	select case cint(apintRecipeKbn)
	case 0
		xSql = xSql & ",3"  
	case 3
	case else
		xSql = xSql & "," & cint(apintRecipeKbn)-1
	end select
	xSql = xSql & ",発注制御区分" 
	xSql = xSql & ",数量" 
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & cfSetDatetime() & "'"
	xSql = xSql & " FROM WM_ﾚｼﾋﾟ"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'" 
	xSql = xSql & " AND 作成日時='" & apstrWkTime & "'" 
	xSql = xSql & " AND 識別=1"
	xSql = xSql & " AND 削除ﾌﾗｸﾞ=0"
	
	
	objConn.execute xSql,xCnt
		
	if Err.number<>0 then
		objConn.RollbackTrans
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asErrorHTML(99)
		exit function
	else
		CALL csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objConn.CommitTrans
	
	afUpdTable=true
	
end function
%>




<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2005/01/18 Ver 002 DL/UL機能の追加  by 元野
'************************************************************************
Dim xMsg

	select case cint(pErr)
	case "1"
		xMsg="更新が終了しました"
	case 100
		xMsg="データベースの接続に失敗しました（管理者へお問い合わせください）"
	case else
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
%>
	<BODY onload="CommandRedrawNone();asWindowChk();" onunload="asWindowChk();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<font color="red"><strong><%=xMsg%></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%
Function MyRound(ByVal a, ByVal b)
    Dim k
    Dim x
    If b >= 0 Then
        k = CLng(10 ^ b)
        x = Int(a * k + 0.5) / k
        MyRound = x
    Else
        k = CLng(10 ^ (-b))
        x = Int(a / k + 0.5) * k
        MyRound = x
    End If
End Function
%>