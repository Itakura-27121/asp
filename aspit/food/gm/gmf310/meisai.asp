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
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/20 Ver 001 版数を001とする  by 林田
'*  　　　　　　　: 2001/05/18 Ver 002 メニュー名でもリンク可能に変更 by 山村
'*  　　　　　　　: 2005/01/18 Ver 003 DL/UL機能の追加  by 元野
'*  　　　　　　　: 2005/06/02 Ver 004 項目追加(発注制御区分)  by toho大森
'*  　　　　　　　: 2006/07/18 Ver 005 店舗ﾚｼﾋﾟ対応  by 山村
'*                : 2009/11/30 Rev 9.11.30 添付ファイル DL/UL対応 by 池松
'*          　　  : 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*          　　  : Rev 13.10.25 メニューの店舗レシピダウンロード時の業態店舗CDが"0"となるバグ修正 by 鈴木
'************************************************************************
Dim apintKensu				'検索結果の1ページ表示件数
Dim apintSerchHoukou		'検索方向
Dim apintRecNum				'レコードナンバー

Dim aplngKigyoCd			'企業コード
Dim	aplngGyotaiCd			'業態コード
Dim	aplngTenpoCd			'業態コード
Dim	apintMenuKbn			'メニュー半製品区分
Dim	aplngGroupCd			'メニューグループコード
Dim	aplngBumonCd			'メニュー部門コード
Dim	apstrCdFrom				'コードFrom
Dim	apstrCdTo				'コードTo
Dim	apstrName				'名称
Dim aplngBunrui1			'ﾒﾆｭｰ分類1
Dim aplngBunrui2			'ﾒﾆｭｰ分類2
Dim apintRecipeKbn			'ﾚｼﾋﾟ設定区分(0:企業,1:業態,2:業態/店舗,3:店舗)
Dim apintOldNewKbn			'ﾒﾆｭｰ新旧区分

Dim aplngTotalCnt			'検索データ総数
Dim apstrMstData()			'検索結果データ
Dim apResult				'検索結果フラグ
	
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
</head>

<script Language="JavaScript">
<!--

history.forward(); //ブラウザの戻るボタンを無効化

function CommandRedrawOK()
{
	parent.fraCommand.imgDownLoad.src="../images/download.gif";
	parent.fraCommand.imgDownLoad.disabled=false;
}
function CommandRedrawNone()
{
	parent.fraCommand.imgDownLoad.src="../images/download_disable.gif";
	parent.fraCommand.imgDownLoad.disabled=true;
}

var RecipeWin

/*
// ---- upd-sta (Rev 9.11.30) by y.ikematsu ----
function asOpenWin(pjMenuCd,pjYMD)
{
    RecipeWin = window.open("","RecipeWin","width=950,height=700,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
    frmRecipeset.hidmenuCd.value=pjMenuCd;
    frmRecipeset.hidYoyaku.value=pjYMD;
    frmRecipeset.submit();
}
*/
function asOpenWin(pjMenuCd,pjYMD,pSearchDate)
{
    RecipeWin = window.open("","RecipeWin","width=950,height=700,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
    frmRecipeset.hidmenuCd.value=pjMenuCd;
    frmRecipeset.hidYoyaku.value=pjYMD;
    frmRecipeset.hidSearchDate.value=pSearchDate;
    frmRecipeset.submit();
}
// ---- upd-end (Rev 9.11.30) by y.ikematsu ----




function asWindowChk()
{
	if (RecipeWin==null){
		return true;
	}
	if (RecipeWin.closed){
		return true;
	}else{
		RecipeWin.close();
	}
}

// ---- add-sta (Rev 9.11.30) by y.ikematsu ----
// ファイルUL/DLウィンドウをポップアップ表示する
var FileWin

function ajPopFileWindow(jMode, jMenuCd, jRecipeKbn, jOldNewKbn, jMenuKbn, jDate, jGyotaiCd, jTenpoCd, jFoodCnt)
{
var url
var option
var jTenpoCd
var jGyotaiCd
	
	asFileWindowChk();

	url = 'pop_file_up.asp?hidOpenMode=' + jMode + '&hidTenpoCd=' + jTenpoCd + '&hidMenuCd=';
	url = url + jMenuCd  + '&hidGyotaiCd=' + jGyotaiCd + '&hidFirstFlg=1';
	url = url + '&hidRecipeKbn=' + jRecipeKbn + '&hidOldNewKbn=' + jOldNewKbn + '&hidMenuKbn=' + jMenuKbn;
	url = url + '&hidYoyaku=' + jDate + '&hidFoodCnt=' + jFoodCnt

	option = 'width=500,height=80,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	FileWin = window.open(url,'Help',option)

}

function asFileWindowChk()
{
	if (FileWin==null){
		return true;
	}
	if (FileWin.closed){
		return true;
	}else{
		FileWin.close();
	}
}
// ---- add-end (Rev 9.11.30) by y.ikematsu ----


//-->
</script>

<%	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase

sub asMain()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/18 Ver 001 by 元野
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then 
		call asErrorHTML_DATA(99)
		exit sub
	end if
	
	'変数にセット
	call asDataSet
	
	select case Request("DownLoadFlg")
	case "1"
		'ﾀﾞｳﾝﾛｰﾄﾞ
		call asSet_DownLoadFile
		exit sub
	case "2" 
		call asUpLoad
		exit sub
	case else 
		'明細表示
		call asGetData	
	end select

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
'*  　　　　　: 2005/01/18 Ver 001 DL/UL機能の追加  by 元野
'************************************************************************
	'変数にセット
	
	'企業コード
	aplngKigyoCd = Session("wk_ComCD")
	
	'トータルデータ
	aplngTotalCnt	 = Request("hidTotalData")	
	
	'表示件数
	apintKensu = Request("selHyoujiKensuList")
	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		apintSerchHoukou = 0
	else
		apintSerchHoukou = Request("hidKensakuHoukou")
	end if
	'検索開始レコード位置設定
	apintRecNum = Request("hidRcdNumber")

	'ﾒﾆｭｰ半製品区分
	apintMenuKbn = Request("radMenuKbn")
	
	'業態コード
	aplngGyotaiCd = Request("selGyotaiList")
	'店舗コード
	aplngTenpoCd = Request("selTenpoList")

	'メニューグループコード
	aplngGroupCd = Request("selMenuGrpList")
	'メニュー部門コード
	aplngBumonCd = Request("selMenuBumonList")
	'ﾒﾆｭｰ新旧区分
	apintOldNewKbn = Request("radOldNewKbn")
	'ﾚｼﾋﾟ設定区分
	apintRecipeKbn = Request("radRecipeKbn")

	'CDFrom,CDTo
	apstrCdFrom = Request("txtFrom")
	apstrCdTo = Request("txtTo")
	'名称
	apstrName = Request("txtName")

	aplngBunrui1=Request("selMenuBunrui1")
	aplngBunrui2=Request("selMenuBunrui2")
	
End sub
%>


<%
Sub	asSet_DownLoadFile
'************************************************************************
'*  関数名　　: asSet_DownLoadFile 
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/18 Ver 001 DL/UL機能の追加  by 元野
'*  　　　　　: 2005/06/02 Ver 002 項目追加(発注制御区分)  by toho大森
'************************************************************************
Dim xSql 
Dim xMenuTbl
Dim xKeyKbn
Dim xKeyNm
Dim xKeyCd
Dim xNewNm

Dim xResult
Dim xCnt
Dim apstrField()
Dim apstrMstData()


	'SQL作成
	if apintMenuKbn = "0" then
		if aplngTenpoCd="" then
			xMenuTbl = "M_ﾒﾆｭｰ"
			xKeyKbn = "0"
			xKeyNm = "業態CD"
			xKeyCd = aplngGyotaiCd
		else
			xMenuTbl = "M_店舗ﾒﾆｭｰ"
			xKeyKbn = "1"
			xKeyNm = "店舗CD"
			xKeyCd = aplngTenpoCd
			xSql = "SELECT 業態CD FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd
			if cfGetSearchData(xSql,aplngGyotaiCd,false)=SQL_NG then
				call asErrorHTML_DATA(SQL_NG)
				exit sub
			end if
		end if
		if apintOldNewKbn="2" then
			xNewNm="新"
		end if
		
		xSql = "SELECT "
		xSql = xSql & " WK_ﾚｼﾋﾟ.企業CD"
		xSql = xSql & "," & cint(apintRecipeKbn)-1 & " ﾚｼﾋﾟ設定単位"
		If apintRecipeKbn = "3" Then
			xSql = xSql & "," & xKeyCd & " 業態店舗CD"
		Else
			xSql = xSql & "," & aplngGyotaiCd & " 業態店舗CD"
		End If
		'select case apintRecipeKbn
		'case "2" 
		'	xSql = xSql & "," & xKeyCd & " 業態店舗CD"
		'case "3" 
		'	xSql = xSql & ",0 業態店舗CD"
		'case else
		'	xSql = xSql & "," & aplngGyotaiCd & " 業態店舗CD"
		'end select
		xSql = xSql & "," & apintMenuKbn & " ﾒﾆｭｰ半製品区分"
		xSql = xSql & "," & apintOldNewKbn & " 新旧区分"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.ｻﾌﾞﾒﾆｭｰCD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.基本食材CD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.食材CD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.使用数量"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.発注制御区分"
		xSql = xSql & " FROM " & xMenuTbl
		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCDの絞込み有りの場合JOIN
		if aplngGroupCd<>"NOSELECT" then
			xSql = xSql & " INNER JOIN " & xMenuTbl & "部門"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=" & xMenuTbl & "部門.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=" & xMenuTbl & "部門." & xKeyNm
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰ部門CD=" & xMenuTbl & "部門.ﾒﾆｭｰ部門CD"
		end if
		'ﾒﾆｭｰ分類1の絞込みあり
		if aplngBunrui1<>"NOSELECT" then
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd
			xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_KEY単位分類設定"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類設定.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類設定.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類設定.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui1 & ") WK_KEY単位分類"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=2 AND KeyCD=" & aplngGyotaiCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui1 & ") WK_共通分類"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_共通分類.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & ".業態CD=WK_共通分類.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_共通分類.ﾒﾆｭｰCD"
		end if
		if aplngBunrui2<>"NOSELECT" then
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd
			xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_KEY単位分類設定2"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類設定2.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類設定2.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類設定2.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui2 & ") WK_KEY単位分類2"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類2.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類2.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類2.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=2 AND KeyCD=" & aplngGyotaiCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui2 & ") WK_共通分類2"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_共通分類2.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & ".業態CD=WK_共通分類2.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_共通分類2.ﾒﾆｭｰCD"
		end if
		select case apintRecipeKbn
		case "1","2"
			xSql = xSql & " INNER JOIN (SELECT * FROM M_ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 業態CD=" & aplngGyotaiCd & " AND ﾒﾆｭｰ区分=0"
			xSql = xSql & "             AND ﾚｼﾋﾟ区分=" & cint(apintRecipeKbn)-1 & " AND 新旧区分=" & apintOldNewKbn
			xSql = xSql & "            ) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND CONVERT(varchar," & xMenuTbl & ".ﾒﾆｭｰCD)=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		case else
			xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & " AND ﾒﾆｭｰ区分=0 AND 新旧区分=" & apintOldNewKbn
			xSql = xSql & "            ) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND CONVERT(varchar," & xMenuTbl & ".ﾒﾆｭｰCD)=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		end select
		xSql = xSql & " WHERE " & xMenuTbl & ".企業CD=" & aplngKigyoCd
		xSql = xSql & " AND " & xMenuTbl & "." & xKeyNm & "=" & xKeyCd
		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCDの絞込み
		if aplngGroupCd<>"NOSELECT" then
			xSql = xSql & " AND " & xMenuTbl & "部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=" & aplngGroupCd
		end if
		'ﾒﾆｭｰ部門CDの絞込み
		if aplngBumonCd<>"NOSELECT" then
			xSql = xSql & " AND (" & xMenuTbl & "." & xNewNm & "ﾒﾆｭｰ部門CD=" & aplngBumonCd
			if apintOldNewKbn="0" then
				xSql = xSql & " OR " & xMenuTbl & ".新ﾒﾆｭｰ部門CD=" & aplngBumonCd
			end if
			xSql = xSql & ")"
		end if
		'ﾒﾆｭｰCDの絞込み
		if apstrCdFrom<>"" then
			xSql = xSql & " AND " & xMenuTbl & ".ﾒﾆｭｰCD>='" & apstrCdFrom & "'"
		end if
		if apstrCdTo<>"" then
			xSql = xSql & " AND " & xMenuTbl & ".ﾒﾆｭｰCD<='" & apstrCdTo & "'"
		end if
		'ﾒﾆｭｰ名称の絞込み
		if apstrName<>"" then
			xSql = xSql & " AND (" & xMenuTbl & "." & xNewNm & "ﾒﾆｭｰ名称 Like '%" & apstrName & "%'"
			if apintOldNewKbn="0" then
				xSql = xSql & " OR " & xMenuTbl & ".新ﾒﾆｭｰ名称 Like '%" & apstrName & "%'"
			end if
			xSql = xSql & ")"
		end if
		if aplngBunrui1<>"NOSELECT" then
			xSql = xSql & " AND CASE WHEN WK_KEY単位分類設定.ﾒﾆｭｰCD Is Null THEN WK_共通分類.ﾒﾆｭｰ分類CD ELSE WK_KEY単位分類.ﾒﾆｭｰ分類CD END = " & aplngBunrui1
		end if		
		if aplngBunrui2<>"NOSELECT" then
			xSql = xSql & " AND CASE WHEN WK_KEY単位分類設定2.ﾒﾆｭｰCD Is Null THEN WK_共通分類2.ﾒﾆｭｰ分類CD ELSE WK_KEY単位分類2.ﾒﾆｭｰ分類CD END = " & aplngBunrui2
		end if	
		'新ﾒﾆｭｰ
		if apintOldNewKbn="2" then
			xSql = xSql & " AND " & xNewNm & "ﾒﾆｭｰ名称<>''"
		end if	
		xSql = xSql & " ORDER BY " & xMenuTbl & ".ﾒﾆｭｰCD"
	else
		if aplngTenpoCd="" then
			xKeyCd=aplngGyotaiCd
			if xKeyCd="" then
				xKeyCd=0
			end if
		else
			xKeyCd = aplngTenpoCd
			xSql = "SELECT 業態CD FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd
			if cfGetSearchData(xSql,aplngGyotaiCd,false)=SQL_NG then
				call asErrorHTML_DATA(SQL_NG)
				exit sub
			end if
		end if
		'メニュー半製品区分が半製品の場合
		xSql = "SELECT "
		xSql = xSql & " WK_ﾚｼﾋﾟ.企業CD"
		if apintRecipeKbn="0" then
			xSql = xSql & ",3 ﾚｼﾋﾟ設定単位"
		else
			xSql = xSql & "," & cint(apintRecipeKbn)-1 & " ﾚｼﾋﾟ設定単位"
		end if
		xSql = xSql & "," & xKeyCd & " 業態店舗CD"
		xSql = xSql & "," & apintMenuKbn & " ﾒﾆｭｰ半製品区分"
		xSql = xSql & "," & apintOldNewKbn & " 新旧区分"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.ｻﾌﾞﾒﾆｭｰCD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.基本食材CD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.食材CD"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.使用数量"
		xSql = xSql & ",WK_ﾚｼﾋﾟ.発注制御区分"
		xSql = xSql & " FROM M_企業食材"
		select case apintRecipeKbn
		case "0"
			xSql = xSql & " INNER JOIN (SELECT * FROM M_ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 業態CD=0 AND ﾚｼﾋﾟ区分=3 AND ﾒﾆｭｰ区分=1"
			xSql = xSql & "           ) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON M_企業食材.企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND M_企業食材.企業食材CD=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		case "1"
			xSql = xSql & " INNER JOIN (SELECT * FROM M_ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 業態CD=" & aplngGyotaiCd & " AND ﾚｼﾋﾟ区分=0 AND ﾒﾆｭｰ区分=1"
			xSql = xSql & "           ) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON M_企業食材.企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND M_企業食材.企業食材CD=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		case else
			xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & " AND ﾒﾆｭｰ区分=1"
			xSql = xSql & "           ) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON M_企業食材.企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND M_企業食材.企業食材CD=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		end select
		xSql = xSql & " WHERE M_企業食材.企業CD=" & aplngKigyoCd		
		xSql = xSql & "   AND 半製品区分=1"
		'食材CDの絞込み
		if apstrCdFrom<>"" then
			xSql = xSql & " AND M_企業食材.企業食材CD>='" & apstrCdFrom & "'"
		end if
		if apstrCdTo<>"" then
			xSql = xSql & " AND M_企業食材.企業食材CD<='" & apstrCdTo & "'"
		end if
		'食材名称の絞込み
		if apstrName<>"" then
			xSql = xSql & " AND M_企業食材.企業食材名称 Like '%" & apstrName & "%'"
		end if
		xSql = xSql & " ORDER BY M_企業食材.企業食材CD"
	end if
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,xCnt,apstrMstData,false)

	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	end select		
	
	Redim apstrField(1,10)
	apstrField(0,0)="企業CD"
	apstrField(1,0)=1
	apstrField(0,1)="ﾚｼﾋﾟ設定単位"
	apstrField(1,1)=1
	apstrField(0,2)="業態店舗CD"
	apstrField(1,2)=1
	apstrField(0,3)="ﾒﾆｭｰ半製品区分"
	apstrField(1,3)=1
	apstrField(0,4)="新旧区分"
	apstrField(1,4)=1
	apstrField(0,5)="ﾒﾆｭｰCD"
	apstrField(1,5)=0
	apstrField(0,6)="ｻﾌﾞﾒﾆｭｰCD"
	apstrField(1,6)=1
	apstrField(0,7)="基本食材CD"
	apstrField(1,7)=0
	apstrField(0,8)="食材CD"
	apstrField(1,8)=0
	apstrField(0,9)="使用数量"
	apstrField(1,9)=1
	apstrField(0,10)="発注制御区分"
	apstrField(1,10)=1
	
	'ダウンロード
	call afcsDownLoad(apstrField,apstrMstData,"recipe",false,false)
			
end sub
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2001/03/28 Ver 002 売価の抽出方法変更  by 林田
'*  　　　　　: 2005/01/18 Ver 003 DL/UL機能の追加  by 元野
'*  　　　　　: 2006/07/11 Ver 004 店舗ﾒﾆｭｰ対応 By 山村
'*            : 2009/11/30 Rev 9.11.30 添付ボタン追加対応(取得項目追加) by 池松
'*          　: 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql 
Dim xMenuTbl
Dim xKeyKbn
Dim xKeyNm
Dim xKeyCd
Dim xNewNm

'---- add-sta (Rev 9.11.30) by y.ikematsu ----
Dim xTenpoCd   'M_ﾚｼﾋﾟメニュー添付検索条件(店舗CD)
Dim xGyotaiCd  'M_ﾚｼﾋﾟメニュー添付検索条件(業態CD)
Dim xBaseDate  '基準日(検索条件)

	xBaseDate = Request("selDateY") & "/" & Right("00" & Request("selDateM"),2) & "/" & Right("00" & Request("selDateD"),2)
'---- add-end (Rev 9.11.30) by y.ikematsu ----

	
	'SQL作成
	if apintMenuKbn = "0" then
		if aplngTenpoCd="" then
			xMenuTbl = "M_ﾒﾆｭｰ"
			xKeyKbn = "0"
			xKeyNm = "業態CD"
			xKeyCd = aplngGyotaiCd
		'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			xGyotaiCd = "M_ﾒﾆｭｰﾚｼﾋﾟ添付.業態CD = M_ﾒﾆｭｰ.業態CD "
			xTenpoCd  = "M_ﾒﾆｭｰﾚｼﾋﾟ添付.店舗CD = 0 "
		'---- add-end (Rev 9.11.30) by y.ikematsu ----
		
		else
			xMenuTbl = "M_店舗ﾒﾆｭｰ"
			xKeyKbn = "1"
			xKeyNm = "店舗CD"
			xKeyCd = aplngTenpoCd
		
		'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			xGyotaiCd = "M_ﾒﾆｭｰﾚｼﾋﾟ添付.業態CD =0 "
			xTenpoCd  = "M_ﾒﾆｭｰﾚｼﾋﾟ添付.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
		'---- add-end (Rev 9.11.30) by y.ikematsu ----
		
			xSql = "SELECT 業態CD FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd
			if cfGetSearchData(xSql,aplngGyotaiCd,false)=SQL_NG then
				call asErrorHTML_DATA(SQL_NG)
				exit sub
			end if
		end if
		if apintOldNewKbn="2" then
			xNewNm="新"
		end if
		
	'---- upd-sta (Rev 9.11.30) by y.ikematsu ----
		'xSql = "SELECT " & xMenuTbl & ".ﾒﾆｭｰCD," & xNewNm & "ﾒﾆｭｰ名称," & xNewNm & "原価,登録件数"
		'xSql = xSql & "," & xNewNm & "売価," & xNewNm & "原価率"
		'xSql = xSql & "," & xNewNm & "予約日"
		
	if apintOldNewKbn="0" then
		'区分が"共通"の場合、日付条件により取得するものを新/旧から判定する
		xSql = "SELECT " & xMenuTbl & ".ﾒﾆｭｰCD" 
		xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新ﾒﾆｭｰ名称 " 
		xSql = xSql & "ELSE ﾒﾆｭｰ名称 END ELSE ﾒﾆｭｰ名称 END "
		xSql = xSql & "as ﾒﾆｭｰ名称 "
		xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新原価 " 
		xSql = xSql & "ELSE 原価 END ELSE 原価 END "
		xSql = xSql & "as 原価 "
		xSql = xSql & ",登録件数"
		xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新売価 " 
		xSql = xSql & "ELSE 売価 END ELSE 売価 END "
		xSql = xSql & "as 売価 "
		xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新原価率 " 
		xSql = xSql & "ELSE 原価率 END ELSE 原価率 END "
		xSql = xSql & "as 原価率 "
		xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新予約日 " 
		xSql = xSql & "ELSE 予約日 END ELSE 予約日 END "
		xSql = xSql & "as 予約日 "
	else
		xSql = "SELECT " & xMenuTbl & ".ﾒﾆｭｰCD," & xNewNm & "ﾒﾆｭｰ名称," & xNewNm & "原価,登録件数"
		xSql = xSql & "," & xNewNm & "売価," & xNewNm & "原価率"
		xSql = xSql & "," & xNewNm & "予約日"
	end if
	'---- upd-end (Rev 9.11.30) by y.ikematsu ----
		
	'---- add-sta (Rev 9.11.30) by y.ikematsu ----
		xSql = xSql & "," & "M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 "
		xSql = xSql & "," & "M_ﾒﾆｭｰﾚｼﾋﾟ添付.添付ファイル "
	'---- add-end (Rev 9.11.30) by y.ikematsu ----
		
		xSql = xSql & " FROM " & xMenuTbl
		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCDの絞込み有りの場合JOIN
		if aplngGroupCd<>"NOSELECT" then
			xSql = xSql & " INNER JOIN " & xMenuTbl & "部門"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=" & xMenuTbl & "部門.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=" & xMenuTbl & "部門." & xKeyNm
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰ部門CD=" & xMenuTbl & "部門.ﾒﾆｭｰ部門CD"
		end if
		'ﾒﾆｭｰ分類1の絞込みあり
		if aplngBunrui1<>"NOSELECT" then
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd
			xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_KEY単位分類設定"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類設定.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類設定.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類設定.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui1 & ") WK_KEY単位分類"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=2 AND KeyCD=" & aplngGyotaiCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui1 & ") WK_共通分類"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_共通分類.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & ".業態CD=WK_共通分類.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_共通分類.ﾒﾆｭｰCD"
		end if
		if aplngBunrui2<>"NOSELECT" then
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd
			xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_KEY単位分類設定2"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類設定2.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類設定2.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類設定2.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=" & xKeyKbn & " AND KeyCD=" & xKeyCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui2 & ") WK_KEY単位分類2"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_KEY単位分類2.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & "." & xKeyNm & "=WK_KEY単位分類2.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_KEY単位分類2.ﾒﾆｭｰCD"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD,ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=2 AND KeyCD=" & aplngGyotaiCd & " AND ﾒﾆｭｰ分類CD=" & aplngBunrui2 & ") WK_共通分類2"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_共通分類2.企業CD"
			xSql = xSql & "   AND " & xMenuTbl & ".業態CD=WK_共通分類2.KeyCD" 
			xSql = xSql & "   AND " & xMenuTbl & ".ﾒﾆｭｰCD=WK_共通分類2.ﾒﾆｭｰCD"
		end if
		select case apintRecipeKbn
		case "1","2"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰCD,COUNT(食材CD) 登録件数 FROM M_ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 業態CD=" & aplngGyotaiCd & " AND ﾒﾆｭｰ区分=0"
			xSql = xSql & "             AND ﾚｼﾋﾟ区分=" & cint(apintRecipeKbn)-1 & " AND 新旧区分=" & apintOldNewKbn
			xSql = xSql & "            GROUP BY 企業CD,ﾒﾆｭｰCD) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND CONVERT(varchar," & xMenuTbl & ".ﾒﾆｭｰCD)=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			if aplngTenpoCd="" then
				xSql = xSql & " LEFT JOIN M_企業修正 on M_企業修正.企業CD = M_メニュー.企業CD "
				xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰﾚｼﾋﾟ添付 on M_メニューレシピ添付.企業CD = M_メニュー.企業CD "
				xSql = xSql & "AND CONVERT(varchar,M_ﾒﾆｭｰ.ﾒﾆｭｰCD) = M_ﾒﾆｭｰﾚｼﾋﾟ添付.ﾒﾆｭｰCD "
			else
				xSql = xSql & " LEFT JOIN M_企業修正 on M_企業修正.企業CD = M_店舗メニュー.企業CD "
				xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰﾚｼﾋﾟ添付 on M_メニューレシピ添付.企業CD = M_店舗メニュー.企業CD "
				xSql = xSql & "AND CONVERT(varchar,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD) = M_ﾒﾆｭｰﾚｼﾋﾟ添付.ﾒﾆｭｰCD " 
			end if
			xSql = xSql & "AND " & xTenpoCd & " "
			xSql = xSql & "AND " & xGyotaiCd & " "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.新旧区分 = " & apintOldNewKbn	 & " "
		'---- add-end (Rev 9.11.30) by y.ikematsu ----
		case else
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰCD,COUNT(食材CD) 登録件数 FROM M_店舗ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & " AND ﾒﾆｭｰ区分=0 AND 新旧区分=" & apintOldNewKbn
			xSql = xSql & "            GROUP BY 企業CD,ﾒﾆｭｰCD) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON " & xMenuTbl & ".企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND CONVERT(varchar," & xMenuTbl & ".ﾒﾆｭｰCD)=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			xSql = xSql & " LEFT JOIN M_企業修正 on M_企業修正.企業CD = M_店舗メニュー.企業CD "
			xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰﾚｼﾋﾟ添付 on M_メニューレシピ添付.企業CD = M_店舗メニュー.企業CD "
			xSql = xSql & "AND CONVERT(varchar,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD) = M_ﾒﾆｭｰﾚｼﾋﾟ添付.ﾒﾆｭｰCD " 
			xSql = xSql & "AND " & xTenpoCd & " "
			xSql = xSql & "AND " & xGyotaiCd & " "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.新旧区分 = " & apintOldNewKbn	 & " "
		'---- add-end (Rev 9.11.30) by y.ikematsu ----
		end select	
		xSql = xSql & " WHERE " & xMenuTbl & ".企業CD=" & aplngKigyoCd
		xSql = xSql & " AND " & xMenuTbl & "." & xKeyNm & "=" & xKeyCd
		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCDの絞込み
		if aplngGroupCd<>"NOSELECT" then
			xSql = xSql & " AND " & xMenuTbl & "部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=" & aplngGroupCd
		end if
		'ﾒﾆｭｰ部門CDの絞込み
		if aplngBumonCd<>"NOSELECT" then
			xSql = xSql & " AND (" & xMenuTbl & "." & xNewNm & "ﾒﾆｭｰ部門CD=" & aplngBumonCd
			if apintOldNewKbn="0" then
				xSql = xSql & " OR " & xMenuTbl & ".新ﾒﾆｭｰ部門CD=" & aplngBumonCd
			end if
			xSql = xSql & ")"
		end if
		'ﾒﾆｭｰCDの絞込み
		if apstrCdFrom<>"" then
			xSql = xSql & " AND " & xMenuTbl & ".ﾒﾆｭｰCD>='" & apstrCdFrom & "'"
		end if
		if apstrCdTo<>"" then
			xSql = xSql & " AND " & xMenuTbl & ".ﾒﾆｭｰCD<='" & apstrCdTo & "'"
		end if
		'ﾒﾆｭｰ名称の絞込み
		if apstrName<>"" then
			xSql = xSql & " AND (" & xMenuTbl & "." & xNewNm & "ﾒﾆｭｰ名称 Like '%" & apstrName & "%'"
			if apintOldNewKbn="0" then
				xSql = xSql & " OR " & xMenuTbl & ".新ﾒﾆｭｰ名称 Like '%" & apstrName & "%'"
			end if
			xSql = xSql & ")"
		end if
		if aplngBunrui1<>"NOSELECT" then
			xSql = xSql & " AND CASE WHEN WK_KEY単位分類設定.ﾒﾆｭｰCD Is Null THEN WK_共通分類.ﾒﾆｭｰ分類CD ELSE WK_KEY単位分類.ﾒﾆｭｰ分類CD END = " & aplngBunrui1
		end if		
		if aplngBunrui2<>"NOSELECT" then
			xSql = xSql & " AND CASE WHEN WK_KEY単位分類設定2.ﾒﾆｭｰCD Is Null THEN WK_共通分類2.ﾒﾆｭｰ分類CD ELSE WK_KEY単位分類2.ﾒﾆｭｰ分類CD END = " & aplngBunrui2
		end if	
		'新ﾒﾆｭｰ
		if apintOldNewKbn="2" then
			xSql = xSql & " AND " & xNewNm & "ﾒﾆｭｰ名称<>''"
'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			xSql = xSql & " AND 新予約日 <= '" & xBaseDate & "' "
			xSql = xSql & " AND 終了日 >= '" & xBaseDate & "' "
		elseif apintOldNewKbn="1" then
			'旧ﾒﾆｭｰの日付設定
			'終了日 ::: 新ﾒﾆｭｰ開始日が9999/99/99でなければ、新ﾒﾆｭｰ開始日 - 1日
			xSql = xSql & " AND 予約日 <= '" & xBaseDate & "' "
			xSql = xSql & "AND CASE WHEN 新予約日 <> '9999/99/99' THEN "
			xSql = xSql & "CONVERT(VARCHAR, DATEADD(day, -1, 新予約日),111) ELSE 終了日 END >= '" & xBaseDate & "' "
		elseif apintOldNewKbn="0" then
			'共通の場合
			xSql = xSql & "AND CASE WHEN 新予約日 <> '9999/99/99' THEN "
			xSql = xSql & "CASE WHEN 新予約日 <= '" & xBaseDate & "' THEN 新予約日 ELSE 予約日 END "
			xSql = xSql & "ELSE 予約日 END <= '" & xBaseDate & "' "
			xSql = xSql & " AND 終了日 >= '" & xBaseDate & "' "	
'---- add-end (Rev 9.11.30) by y.ikematsu ----
		end if	
		
		xSql = xSql & " ORDER BY " & xMenuTbl & ".ﾒﾆｭｰCD"
	else
		'メニュー半製品区分が半製品の場合
		xSql = " SELECT M_企業食材.企業食材CD, M_企業食材.企業食材名称, M_企業食材.半製品原価,登録件数" 
	'---- add-sta (Rev 9.11.30) by y.ikematsu ----
		xSql = xSql & ",null, null, null "
		xSql = xSql & "," & "M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 "
		xSql = xSql & "," & "M_ﾒﾆｭｰﾚｼﾋﾟ添付.添付ファイル "
	'---- add-end (Rev 9.11.30) by y.ikematsu ----
		xSql = xSql & " FROM M_企業食材"
		select case apintRecipeKbn
		case "0"
			'"企業" 選択時
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰCD,COUNT(食材CD) 登録件数 FROM M_ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 業態CD=0 AND ﾚｼﾋﾟ区分=3 AND ﾒﾆｭｰ区分=1"
			xSql = xSql & "            GROUP BY 企業CD,ﾒﾆｭｰCD) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON M_企業食材.企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND M_企業食材.企業食材CD=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			xSql = xSql & " LEFT JOIN M_企業修正 on M_企業修正.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰﾚｼﾋﾟ添付 on M_ﾒﾆｭｰﾚｼﾋﾟ添付.企業CD = M_企業食材.企業CD " 
			xSql = xSql & "AND CONVERT(varchar,M_ﾒﾆｭｰﾚｼﾋﾟ添付.ﾒﾆｭｰCD) = M_企業食材.企業食材CD "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.業態CD = 0 "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.店舗CD = 0 "
		'---- add-end (Rev 9.11.30) by y.ikematsu ----
		case "1"
			'"業態" 選択時
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰCD,COUNT(食材CD) 登録件数 FROM M_ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 業態CD=" & aplngGyotaiCd & " AND ﾚｼﾋﾟ区分=0 AND ﾒﾆｭｰ区分=1"
			xSql = xSql & "            GROUP BY 企業CD,ﾒﾆｭｰCD) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON M_企業食材.企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND M_企業食材.企業食材CD=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			xSql = xSql & " LEFT JOIN M_企業修正 on M_企業修正.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰﾚｼﾋﾟ添付 on M_ﾒﾆｭｰﾚｼﾋﾟ添付.企業CD = M_企業食材.企業CD " 
			xSql = xSql & "AND CONVERT(varchar,M_ﾒﾆｭｰﾚｼﾋﾟ添付.ﾒﾆｭｰCD) = M_企業食材.企業食材CD "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.業態CD = " & aplngGyotaiCd & " "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.店舗CD = 0 "
		'---- add-end (Rev 9.11.30) by y.ikematsu ----
		case else
			'"店舗" 選択時
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰCD,COUNT(食材CD) 登録件数 FROM M_店舗ﾚｼﾋﾟ"
			xSql = xSql & "             WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & " AND ﾒﾆｭｰ区分=1"
			xSql = xSql & "            GROUP BY 企業CD,ﾒﾆｭｰCD) WK_ﾚｼﾋﾟ"
			xSql = xSql & "    ON M_企業食材.企業CD=WK_ﾚｼﾋﾟ.企業CD"
			xSql = xSql & "   AND M_企業食材.企業食材CD=WK_ﾚｼﾋﾟ.ﾒﾆｭｰCD"
		'---- add-sta (Rev 9.11.30) by y.ikematsu ----
			xSql = xSql & " LEFT JOIN M_企業修正 on M_企業修正.企業CD = M_企業食材.企業CD  "
			xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰﾚｼﾋﾟ添付 on M_ﾒﾆｭｰﾚｼﾋﾟ添付.企業CD = M_企業食材.企業CD " 
			xSql = xSql & "AND CONVERT(varchar,M_ﾒﾆｭｰﾚｼﾋﾟ添付.ﾒﾆｭｰCD) = M_企業食材.企業食材CD "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.業態CD = 0 "
			xSql = xSql & "AND M_ﾒﾆｭｰﾚｼﾋﾟ添付.店舗CD = " & aplngTenpoCd & " "
		'---- add-end (Rev 9.11.30) by y.ikematsu ----
		end select

		xSql = xSql & " WHERE M_企業食材.企業CD=" & aplngKigyoCd		
		xSql = xSql & "   AND 半製品区分=1"
		'食材CDの絞込み
		if apstrCdFrom<>"" then
			xSql = xSql & " AND M_企業食材.企業食材CD>='" & apstrCdFrom & "'"
		end if
		if apstrCdTo<>"" then
			xSql = xSql & " AND M_企業食材.企業食材CD<='" & apstrCdTo & "'"
		end if
		'食材名称の絞込み
		if apstrName<>"" then
			xSql = xSql & " AND M_企業食材.企業食材名称 Like '%" & apstrName & "%'"
		end if
		xSql = xSql & " ORDER BY M_企業食材.企業食材CD"
	end if

	'検索結果を配列に格納
	apResult = cfMkSearchTbl(xSql,apintSerchHoukou,Cint(apintKensu),apintRecNum,aplngTotalCnt,apstrMstData,false)

	select case apResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'明細作成
		call asEditHTML
	end select	


End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田 
'*  　　　　　: 2005/01/18 Ver 002 DL/UL機能の追加  by 元野
'*  　　　　　: 2006/07/11 Ver 003 ﾚｲｱｳﾄ変更  by 山村
'*            : 2009/11/30 Rev 9.11.30 レイアウト変更(添付資料項目 追加) by 池松
'************************************************************************
Dim xIdx
Dim xButtonBack
Dim xButtonNext
Const COL_MENUCD=0
Const COL_MENUNM=1
Const COL_BAIKA=4
Const COL_GENKA=2
Const COL_GENKARATE=5
Const COL_Recipe=3
Const COL_DATE=6
'---- add-sta (Rev 9.11.30) by y.ikematsu ----
Const COL_FDBFLG=7		'FDB参加区分
Const COL_UPLOAD_FILE=8 '添付ファイル

Dim xBaseDate  '基準日(検索条件)

	xBaseDate = Request("selDateY") & "/" & Right("00" & Request("selDateM"),2) & "/" & Right("00" & Request("selDateD"),2)
'---- add-end (Rev 9.11.30) by y.ikematsu ----

'HTML作成	
%>
	
<body onload="CommandRedrawOK();asWindowChk();asFileWindowChk();" onunload="asWindowChk();asFileWindowChk();">

	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="870px" height="100%">
	<tr><td>
	<div id="Layer_Top" style="width:820px; height:50px; z-index:1; left:5px; top: 5px;overflow: hidden;">
<%
	'改ページボタン表示判別
	select case apResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmAction.hidKensakuHoukou.value=1;frmAction.DownLoadFlg.value=0;frmAction.submit();'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmAction.hidKensakuHoukou.value=2;frmAction.DownLoadFlg.value=0;frmAction.submit();'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmAction.hidKensakuHoukou.value=2;frmAction.DownLoadFlg.value=0;frmAction.submit();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmAction.hidKensakuHoukou.value=1;frmAction.DownLoadFlg.value=0;frmAction.submit();'>"
	end select
%>
		<!-- ボタン表示(ボタン全使用可) -->
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="1">
		<td width="25%" align="right"><%=xButtonBack%></td>
		<td NOWRAP align="center" width="40%">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
			<tr><td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aplngTotalCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for xIdx=1 to (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu)
					if xIdx = clng(apintRecNum)/clng(apintKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu) %>ページ）
				</font></td></tr>
			</table></td>
		<td align="left" width="33%"><%=xButtonNext%></td></tr>
	</table>

	<table WIDTH="800px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<tr height="22px" bgcolor="<%=MASTER_TABLE_TITLE%>">
<%	if apintMenuKbn = "0" then %>
		<td noWrap width="14%" ALIGN="center"><font color="white">メニューコード</font></td>
		<td noWrap width="38%" ALIGN="center"><font color="white">メニュー名称</font></td>
		<td noWrap width="9%" ALIGN="center"><font color="white">売価</font></td>
		<td noWrap width="9%" ALIGN="center"><font color="white">原価</font></td>
		<td noWrap width="9%" ALIGN="center"><font color="white">原価率</font></td>
<%	else %>
		<td noWrap width="15%" ALIGN="center"><font color="white">食材コード</font></td>
		<td noWrap width="48%" ALIGN="center"><font color="white">食材名</font></td>
		<td noWrap width="15%" ALIGN="center"><font color="white">原価</font></td>
<%	end if %>
		<td noWrap width="10%" ALIGN="center"><font color="white">設定食材数</font></td>
		
<% '---- add-sta (Rev 9.11.30) by y.ikematsu ---- 
	   'ファイネット参加企業のみ、表示	
	if cint(apstrMstData(COL_FDBFLG,0)) = 1 then
%>
		<td noWrap ALIGN="center"><font color="white">添付資料</font></td>
<% 
	end if
		'---- add-end (Rev 9.11.30) by y.ikematsu ---- %>
	</tr></table>
	</div>
	<div id="Layer_Buttom" style="position:static; width:820px; height:80%; z-index:1; left:5px; top: 5px;overflow: auto;">
	<table WIDTH="800px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">

<%
	for xIdx = 0 to ubound(apstrMstData,2)
		if apintMenuKbn = "0" then
%>
	<tr height="22px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<td noWrap ALIGN="right" width="14%">
			<!-- <a href="JavaScript:asOpenWin('<%=apstrMstData(COL_MENUCD,xIdx)%>','<%=apstrMstData(COL_DATE,xIdx)%>');"><%=cfSetSpace(apstrMstData(COL_MENUCD,xIdx))%></a></td> -->
			<a href="JavaScript:asOpenWin('<%=apstrMstData(COL_MENUCD,xIdx)%>','<%=apstrMstData(COL_DATE,xIdx)%>', '<%=xBaseDate%>');"><%=cfSetSpace(apstrMstData(COL_MENUCD,xIdx))%></a></td>
		<td noWrap ALIGN="left" width="38%">
			<a href="JavaScript:asOpenWin('<%=apstrMstData(COL_MENUCD,xIdx)%>','<%=apstrMstData(COL_DATE,xIdx)%>', '<%=xBaseDate%>');"><%=cfSetSpace(apstrMstData(COL_MENUNM,xIdx))%></a></td>
		<td noWrap ALIGN="right" width="9%">
			<%=FormatNumber(cfSetZero(apstrMstData(COL_BAIKA,xIdx)),0)%></td>
		<td noWrap ALIGN="right" width="9%">
			<%=FormatNumber(cfSetZero(apstrMstData(COL_GENKA,xIdx)),0)%></td>
		<td noWrap ALIGN="right" width="9%">
			<%=FormatNumber(cfSetZero(apstrMstData(COL_GENKARATE,xIdx)),2)%></td>
		<td noWrap ALIGN="right" width="10%">
			<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%></td>
		
<%	'---- add-sta (Rev 9.11.30) by y.ikematsu ---- 
	'ファイネット参加企業のみ、表示	
	if cint(apstrMstData(COL_FDBFLG,xIdx)) = 1 then
%>
			<td noWrap ALIGN="center">	
<%		'添付ファイルの有無で表示項目を変える(ボタン or 画像) 
			if isNull(apstrMstData(COL_UPLOAD_FILE, xIdx)) then
				'本部ログイン時のみ表示(ボタン) 	
				if cint(Session("wk_ComType")) = 3 then
%>
					<input type="button" id="btnFileUp_Menu" value="添付" 
						   onclick="ajPopFileWindow(0, 
													'<%=apstrMstData(COL_MENUCD,xIdx)%>',
													'<%=apintRecipeKbn%>',
												    '<%=apintOldNewKbn%>',
												    '<%=apintMenuKbn%>',
												    '<%=apstrMstData(COL_DATE,xIdx)%>',
												    '<%=aplngGyotaiCd%>',
												    '<%=aplngTenpoCd%>',
												    '<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%>');">
<%          else  %>
				   <img src="images/ix_leaf.gif" id="imgFileUp_Menu" alt="テンプレートファイル" width="14px" height="18px"
						onclick="ajPopFileWindow(0, 
										     '<%=apstrMstData(COL_MENUCD,xIdx)%>',
										     '<%=apintRecipeKbn%>',
										     '<%=apintOldNewKbn%>',
										     '<%=apintMenuKbn%>',
										     '<%=apstrMstData(COL_DATE,xIdx)%>',
										     '<%=aplngGyotaiCd%>',
											 '<%=aplngTenpoCd%>',
											 '<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%>');">
<%          end if  %>
<%		else   %>   
				<img src="images/ix_leaf.gif" id="imgFileUp_Menu" alt="添付ファイル" width="14px" height="18px" style="cursor:pointer" 
					 onclick="ajPopFileWindow(1, 
										     '<%=apstrMstData(COL_MENUCD,xIdx)%>',
										     '<%=apintRecipeKbn%>',
										     '<%=apintOldNewKbn%>',
										     '<%=apintMenuKbn%>',
										     '<%=apstrMstData(COL_DATE,xIdx)%>',
										     '<%=aplngGyotaiCd%>',
											 '<%=aplngTenpoCd%>',
											 '<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%>');">
<%		end if %> 
			</td>
<%	end if
	'---- add-end (Rev 9.11.30) by y.ikematsu ---- %>
		
	</tr>
<%	
		else
%>
	<tr height="22px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<td noWrap ALIGN="right" width="15%">
			<!--<a href="JavaScript:asOpenWin('<%=apstrMstData(COL_MENUCD,xIdx)%>','');"><%=cfSetSpace(apstrMstData(COL_MENUCD,xIdx))%></a></td> -->
			<a href="JavaScript:asOpenWin('<%=apstrMstData(COL_MENUCD,xIdx)%>','','');"><%=cfSetSpace(apstrMstData(COL_MENUCD,xIdx))%></a></td>
		<td noWrap ALIGN="left" width="48%">
			<!-- <a href="JavaScript:asOpenWin('<%=apstrMstData(COL_MENUCD,xIdx)%>','');"><%=cfSetSpace(apstrMstData(COL_MENUNM,xIdx))%></a></td> -->
			<a href="JavaScript:asOpenWin('<%=apstrMstData(COL_MENUCD,xIdx)%>','','');"><%=cfSetSpace(apstrMstData(COL_MENUNM,xIdx))%></a></td>
		<td noWrap ALIGN="right" width="15%">
			<%=FormatNumber(cfSetZero(apstrMstData(COL_GENKA,xIdx)),2)%></td>
		<td noWrap ALIGN="right" width="12%">
			<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%>
		
<%		'---- add-sta (Rev 9.11.30) by y.ikematsu ---- 
	 'ファイネット参加企業のみ、表示	
	if cint(apstrMstData(COL_FDBFLG,xIdx)) = 1 then
%>
		<td noWrap ALIGN="center">	
<%			'添付ファイルの有無で表示項目を変える(ボタン or 画像) 
			if isNull(apstrMstData(COL_UPLOAD_FILE, xIdx)) then
				'本部ログイン時のみ表示(ボタン) 	
				if cint(Session("wk_ComType")) = 3 then
%>
					<input type="button" id="btnFileUp_Menu" value="添付" 
					       onclick="ajPopFileWindow(0, 
												    '<%=apstrMstData(COL_MENUCD,xIdx)%>',
												    '<%=apintRecipeKbn%>',
												    '<%=apintOldNewKbn%>',
												    '<%=apintMenuKbn%>',
												    '<%=apstrMstData(COL_DATE,xIdx)%>',
												    '<%=aplngGyotaiCd%>',
													'<%=aplngTenpoCd%>',
													'<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%>');">
<%				else  %>
				   <img src="images/ix_leaf.gif" id="imgFileUp_Menu" alt="テンプレートファイル" width="14px" height="18px"
						onclick="ajPopFileWindow(0, 
										     '<%=apstrMstData(COL_MENUCD,xIdx)%>',
										     '<%=apintRecipeKbn%>',
										     '<%=apintOldNewKbn%>',
										     '<%=apintMenuKbn%>',
										     '<%=apstrMstData(COL_DATE,xIdx)%>',
										     '<%=aplngGyotaiCd%>',
											 '<%=aplngTenpoCd%>',
											 '<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%>');">
<%				end if  %>
<%			else   %>   
					<img src="images/ix_leaf.gif" id="imgFileUp_Menu" alt="添付ファイル" width="14px" height="18px" style="cursor:pointer"
					     onclick="ajPopFileWindow(1, 
					                             '<%=apstrMstData(COL_MENUCD,xIdx)%>',
					                             '<%=apintRecipeKbn%>',
												 '<%=apintOldNewKbn%>',
												 '<%=apintMenuKbn%>',
												 '<%=apstrMstData(COL_DATE,xIdx)%>',
												 '<%=aplngGyotaiCd%>',
												 '<%=aplngTenpoCd%>',
												 '<%=cfSetSpace(apstrMstData(COL_Recipe,xIdx))%>');">
<%			end if %> 
		</td>
<%	end if
	'---- add-end (Rev 9.11.30) by y.ikematsu ---- %>
	
	</tr>
<%	
		end if
	next
%>
	</table>
	</div>
	</td>
	</tr>
	</table>		

		<form action="meisai.asp" method="post" name="frmAction" target="_self">
			<input type="hidden" name="hidKensakuHoukou" value="2">
			<input type="hidden" name="hidRcdNumber" value="<%=apintRecNum%>">
			<input type="hidden" name="hidTotalData" value="<%=aplngTotalCnt%>">
			<input type="hidden" name="selHyoujiKensuList" value="<%=apintKensu%>">
			<input type="hidden" name="selGyotaiList" value="<%=aplngGyotaiCd%>">
			<input type="hidden" name="selTenpoList" value="<%=aplngTenpoCd%>">
			<input type="hidden" name="radMenuKbn" value="<%=apintMenuKbn %>">
			<input type="hidden" name="selMenuGrpList" value="<%=aplngGroupCd%>">
			<input type="hidden" name="selMenuBumonList" value="<%=aplngBumonCd%>">
			<input type="hidden" name="selMenuBunrui1" value="<%=aplngBunrui1%>">
			<input type="hidden" name="selMenuBunrui2" value="<%=aplngBunrui2%>">
			<input type="hidden" name="radOldNewKbn" value="<%=apintOldNewKbn%>">
			<input type="hidden" name="radRecipeKbn" value="<%=apintRecipeKbn%>">
			<input type="hidden" name="txtFrom" value="<%=request("txtFrom")%>">
			<input type="hidden" name="txtTo" value="<%=request("txtTo")%>">
			<input type="hidden" name="txtName" value="<%=request("txtName")%>">
			<input type="hidden" name="hidmenuCd">
			<input type="hidden" name="DownLoadFlg" value="0">
			
<%'---- add-sta (Rev 9.11.30) by y.ikematsu ----%>
			<input type="hidden" name="selDateY" value="<%=request("selDateY")%>">
			<input type="hidden" name="selDateM" value="<%=request("selDateM")%>">
			<input type="hidden" name="selDateD" value="<%=request("selDateD")%>">
<%'---- add-end (Rev 9.11.30) by y.ikematsu ----%>
			
		</form>
		<form action="defaultrecipe.asp" method="post" name="frmRecipeset" target="RecipeWin">
			<input type="hidden" name="selGyotaiList" value="<%=aplngGyotaiCd%>">
			<input type="hidden" name="selTenpoList" value="<%=aplngTenpoCd%>">
			<input type="hidden" name="radMenuKbn" value="<%=apintMenuKbn %>">
			<input type="hidden" name="radOldNewKbn" value="<%=apintOldNewKbn%>">
			<input type="hidden" name="radRecipeKbn" value="<%=apintRecipeKbn%>">
			<input type="hidden" name="hidmenuCd">
			<input type="hidden" name="hidYoyaku">
<%'---- add-sta (Rev 9.11.30) by y.ikematsu ----%>
			<input type="hidden" name="hidSearchDate">
<%'---- add-end (Rev 9.11.30) by y.ikematsu ----%>
		</form>

	</body>
	</html>
<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmAction.hidKensakuHoukou.value=1;
	frmAction.hidRcdNumber.value=<% = apintKensu%> * (xNum - 2);
	frmAction.submit();
}


//-->
</script>
<%
end sub
%>

<%
Sub	afcsDownLoad(apstrHeadder(),apstrData(),apstrFileNm,apFlg,apFlg2)
'************************************************************************
'*  関数名　　	: afcsDownLoad 
'*  版数　　　	: 001
'*  機能概要　	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ(csv)
'*  引数　　　	: apstrHeadder:ヘッダ情報(二次元配列)1行目_ﾍｯﾀﾞｰ名称,2行目_数値文字ﾌﾗｸﾞ(1:数値)
'*				: apstrData:ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(二次元配列), apFlg:文字列判定(true:有 false:無)
'*				: apstrFileNm:ﾀﾞｳﾝﾛｰﾄﾞFile名
'*              : apFlg2:最終レコード(e)ﾀﾞｳﾝﾛｰﾄﾞの有無
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  　  　　　　: 2005/01/18 Ver 001 DL/UL機能の追加  by 元野
'************************************************************************
Dim apstrCsv    
Dim apintIdx_c
Dim apintIdx_r

    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=" & apstrFileNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾃﾞｰﾀｸﾘｱ
	apstrCsv = ""
	'ﾍｯﾀﾞｰｾｯﾄ
	for apintIdx_c = 0 to ubound(apstrHeadder,2)
		apstrCsv = apstrCsv &  apstrHeadder(0,apintIdx_c) & ","
    next

    apstrCsv = apstrCsv & VbNewLine
	
	'ｶｳﾝﾀ初期化
	apintIdx_r = 0
    Do until apintIdx_r > ubound(apstrData,2)
		for apintIdx_c = 0 to ubound(apstrHeadder,2)
			'数値判断
			if cint(apstrHeadder(1,apintIdx_c))=0 then
				'文字列
				if right(apstrHeadder(0,apintIdx_c),4)="食材CD" or right(apstrHeadder(0,apintIdx_c),6)="ﾒﾆｭｰCD" AND _
				   not(apstrData(apintIdx_c,apintIdx_r)="" OR isnull(apstrData(apintIdx_c,apintIdx_r))) then
				'食材CD
					apstrCsv = apstrCsv & """[" & apstrData(apintIdx_c,apintIdx_r) & "]"","
				else
				'その他				 
					apstrCsv = apstrCsv & """" & apstrData(apintIdx_c,apintIdx_r) & ""","
				end if
			else
				'数値
				apstrCsv = apstrCsv & apstrData(apintIdx_c,apintIdx_r) & ","
			end if
        next

        apstrCsv = apstrCsv & VbNewLine
        apintIdx_r = apintIdx_r + 1
	    Response.Write apstrCsv
	    Response.flush
		apstrCsv=""
    loop
    
    Response.End

end sub
%>

<%
Sub asUpLoad()
'************************************************************************
'*  関数名　　: asUpLoad() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　　: 2005/01/18 Ver 001 DL/UL機能の追加  by 元野
'************************************************************************
'HTML作成
Dim apstrDir
Dim apTempDir	

	apTempDir = cfSetDatetime()
	apTempDir = left(apTempDir,4) & Mid(apTempDir,6,2) & Mid(apTempDir,9,2) & Mid(apTempDir,12,2) & Mid(apTempDir,15,2) & right(apTempDir,2)

	xStr = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) then
		call asDisplayMsg(4)
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if
	
	'アップロードファイル名指定
	Session("UploadFileName") = "recipe"
	
%>
<script language="JavaScript">
//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile = frmUpLoad.uploadFile1.value;
	var apFileLen = apFile.length;
    var apPathLen = apFile.length - 11;
    var apFileNm = apFile.substring(apPathLen,apFileLen);
    
	if (apFile == ""){
	   alert("ファイル名を入力してください！");
	   return;}
	if (apFileNm != '\\recipe.csv'){
	   alert("ファイル名が<recipe.csv>ではありません！");}
	else{
	   frmUpLoad.submit();}
	return;
}
//-->
</script>
<body onload="CommandRedrawNone();">
	<table border="0" width="100%" height="100%">
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
		<tr>
			<td bgcolor="<%=MASTER_TABLE_TITLE%>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<input type="file" name="uploadFile1" style="width:350px"></td></tr></table>
			<br>
			<input type="button" value="送　信" style="HEIGHT:25px;WIDTH:80px" id="submit1" name="submit1" onclick="aschkFileNM();">
			<input type="reset" value="入力リセット" style="HEIGHT:25px;WIDTH:80px" id="reset1" name="resInput"></td>
		</center>
	</form>
	</td></table>
	</body>
</html>
<%
end sub
%>

<%
Sub asErrorHTML_DATA(pErr)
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

	select case pErr
	case SQL_DATA_NONE
		xMsg="検索データはありませんでした"
	case else
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
%>
	<body onload="CommandRedrawNone();asWindowChk();asFileWindowChk();" onunload="asWindowChk();asFileWindowChk();">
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
