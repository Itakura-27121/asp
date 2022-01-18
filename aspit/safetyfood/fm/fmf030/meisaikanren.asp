<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisaikanren.asp
'*  機能概要    : 明細画面表示
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2009/04/21 Rev 9.4.21  取得件数制御追加/ITFコード関連付け対応 by tamura
'*              : 2009/11/11 Rev 9.11.11 項目【企業登録フラグ】追加対応 by Seike
'*              : 2010/10/14 Rev 10.10.14 企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移処理追加　by 神田
'*              : 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 12.7.30 詳細ボタン押下時、更新モードにならないバグを修正 by 田坂
'*              : Rev 14.9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev 15.5.28 仕入先で企業複数選択して関連付け時、企業全体設定となるバグ修正 by tamura
'*              : Rev 17.3.16 企業が関連付けた場合のTBLFLG更新漏れ対応　by 土井
'*              : Rev19.2.13 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) ASP画面遷移をPHP新画面へ切替 by 藤本
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品一覧</title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<style type="text/css">
.tdSyokuhin
{
    BACKGROUND-COLOR:#90EE90
}
.tdSyouhin
{
    BACKGROUND-COLOR:#C0C0C0
}
</style>
</head>
<%
Dim agstrSessionID          'SESSIONID
Dim agstrDateTime           '現在日時
Dim aplngGyosyaCd           '引継業者CD
Dim apstrGyosyaNm           '引継業者名称
Dim aplngShokuzaiCd         '引継業者食材ｺｰﾄﾞ
Dim apstrShokuzaiNm         '引継業者食材名称
Dim apstrKigyoCd            '引継企業ｺｰﾄﾞ(ｶﾝﾏ区切りの場合あり。企業ﾛｸﾞｲﾝ時は、単一)
Dim apstrComType            '引継企業種別
Dim apintTransFlg           '遷移ﾌﾗｸﾞ(食材関連付ﾏｽﾀから遷移時:0 
									 '業者企業食材ﾏｽﾀより遷移時:1 
									 '企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀより遷移:2)
Dim apintKigyoFlg           '企業ﾌﾗｸﾞ(FDB商品ﾃﾞｰﾀ照会から遷移 業者Login時:0,企業Login時:1)
Dim apintDisplyFlg          '表示ﾌﾗｸﾞ(1;更新ﾓｰﾄﾞ 2;閲覧ﾓｰﾄﾞ)
Dim agstrTblData()			'検索結果データ
Dim aglngTotalData			'検索データ総数
Dim agstrError              'ｴﾗｰﾒｯｾｰｼﾞ

Const COL_SYOKUZAICD  = 0
Const COL_SYOKUZAINM  = 1
Const COL_GYOUSYACD   = 2
Const COL_GYOUSYANM   = 3
Const COL_MAKERCD     = 4
Const COL_MAKERPRICD  = 5
Const COL_COMITEMCD   = 6 
Const COL_FDBFLG      = 7
Const COL_MAKERNM     = 8
Const COL_ITEMNM      = 9
Const COL_JICFS       = 10
Const COL_PRICE       = 11
Const COL_CONTENT     = 12 
Const COL_UNIT        = 13
Const COL_RELEASEDATE = 14
Const COL_NEWDATE     = 15
Const COL_IMGGYOUSYACD= 16
Const COL_IMAGEFLG    = 17
Const COL_ROWCOUNT    = 18
Const COL_ITEMKANA    = 18  
Const COL_ITFCOUNT    = 19
Const COL_ITFCD       = 20
'▼Rev 9.11.11	add▼
Const COL_KIGYOFLG	  = 21
Const COL_QUALITYFLG  = 22
Const COL_VALUEFLG	  = 23
Const COL_SHOHINGYOUSYACD		= 24
Const COL_MAKERKANRENSIIRECD    = 25'◇メーカーとの関連を示す仕入先CD
'▲by Seike		end▲
Const COL_BUTTONDISABLED = 26
Const COL_KIGYOSHOHINFLG = 27
Const COL_SELECTFLG = 28
Const COL_ROWSPAN     = 0 
Const COL_HEIGHT      = 1

	'ﾒｲﾝ
	call Main
	
Sub Main()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisaikanren.asp)" & err.Description, "Error","fmf030")
		exit sub
	end if

    '引継遷移ﾌﾗｸﾞ
    apintTransFlg=cstr(Request("hidTransFlg"))
	    
	'    
    '食材関連付実行時
    if Request("hidUpFlg") = "1" then
    	'ﾃﾞｰﾀ更新
		if not(afUpdate) then exit sub
		'食材関連付ﾏｽﾀへ戻る
		call asKanrenHTML()
		exit sub
    end if
    
'    if apintTransFlg = "0" or apintTransFlg = "1" then
    if apintTransFlg = "0" or apintTransFlg = "1" or apintTransFlg = "2" then
    	'食材関連付ﾏｽﾀ/業者企業食材ﾏｽﾀからの遷移ｾｯｼｮﾝID/現在日時/企業ｺｰﾄﾞ
		agstrSessionID = Request("hidSessionID_K")	
		agstrDateTime  = Request("hidDateTime_K")
		apstrKigyoCd = Request("hidKigyoCd")
		apstrComType = CStr(Request("hidComType_S"))
    else
    	'FDB商品ﾃﾞｰﾀ照会/FDB商品一覧からの遷移ｾｯｼｮﾝID/現在日時/企業ｺｰﾄﾞ
		agstrSessionID = Request("hidSessionID_S")
		agstrDateTime  = Request("hidDateTime_S")
		apstrKigyoCd = Request("hidKigyoCd_S")
		apstrComType = CStr(Request("hidComType_S"))
		'企業ﾌﾗｸﾞ
		if apstrKigyoCd <> "" then
			apintKigyoFlg = "1"
		else
			apintKigyoFlg = "0"
			apstrKigyoCd = 0
		end if
    end if

	'業者CD
	aplngGyosyaCd = Request("hidGyosyaCd")
	'業者名称
	apstrGyosyaNm = Request("hidGyosyaNm")
	'業者食材ｺｰド
	aplngShokuzaiCd = Request("hidShokuzaiCd")
	'業者食材名称
	apstrShokuzaiNm = Request("hidShokuzaiNm")
    
    '表示ﾌﾗｸﾞ(1;更新ﾓｰﾄﾞ 2;閲覧ﾓｰﾄﾞ)
    if apintKigyoFlg = "0" then
		apintDisplyFlg = 1
    elseif apintKigyoFlg = "1" then
		apintDisplyFlg = 2
    else
		apintDisplyFlg = 2
    end if
       
    'Fdb商品情報を検索し、データを配列に格納
	if afSelect_FdbData() = false then exit sub
	
	'**食材関連付ﾏｽﾀ/業者企業食材ﾏｽﾀ/FDB商品ﾃﾞｰﾀ照会業者Login時**
'	if apintTransFlg = "0" or apintTransFlg = "1" or apintKigyoFlg = "0" then
	if apintTransFlg = "0" or apintTransFlg = "1" or apintKigyoFlg = "0" or apintTransFlg = "2" then
		call asEditHTML1
	else
	'**FDB商品ﾃﾞｰﾀ照会企業Login時**
		call asEditHTML2
	end if
			
	'javascript書出
	call asJavascript()
	
	'DB接続解除
	call cfCloseDatabase

end sub
%>

<%
Function afSelect_FdbData()
'************************************************************************
'*  関数名　　: Function afSelect_FdbData()
'*  版数　　　: 001
'*  機能概要　: WM_FDB商品情報からデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/01/20 Rev 8.12.15 新規作成  by 北原
'*  　　　　　: 2009/04/21 Rev 9.4.21  取得件数制御追加 by tamura
'*  　　　　　: 2009/11/11 Rev 9.11.11 項目【企業登録フラグ】追加対応 by Seike
'*　　　　　　: 2010/10/14 Rev 10.10.14 業者登録商品のITFを取得　by 神田
'*			　: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*            : Rev 14. 9.12 企業公開商品の抽出条件修正 by 末永
'************************************************************************
	Dim xIdx			'ｲﾝﾃﾞｯｸｽ
	Dim xGyoshaCd			'引継業者ｺｰﾄﾞ
	Dim xCdKey
	Dim xFukusuGyoshaFlg	'複数業者ﾌﾗｸﾞ(0:全て単一業者ｺｰﾄﾞ , 1:複数の業者ｺｰﾄﾞが存在)
		
    afSelect_FdbData = False

'add sta Rev 10.10.14
	'■引継業者ｺｰﾄﾞに異なる業者ｺｰﾄﾞが入っているかﾁｪｯｸ■
	If apintTransFlg = "2" Then
		xGyoshaCd = Split(Request("hidGyosyaCd"),",")
		xFukusuGyoshaFlg = 0
		xCdKey = Trim(xGyoshaCd(0))
		For xIdx = 0 To Ubound(xGyoshaCd)
			If Trim(xGyoshaCd(xIdx)) <> xCdKey Then
				xFukusuGyoshaFlg = 1
				Exit For
			End If
		Next
	End If
'add end Rev 10.10.14

	'▼Rev9.11.11	add-sta▼
	'■取得件数を調べて最大件数(FDB_SEARCH_MAX)以上なら処理を抜ける■
	xStr = " Select Count(*) from WM_FDB商品情報 "
	xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & "   AND 作成日時 = '" & agstrDateTime & "' "
	'検索データの取得
	select case cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afSelect_FdbData(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_SUCCESS  '成功
		'取得件数に応じて処理分岐
		If agstrTblData(0,0) >= FDB_SEARCH_MAX Then
			'指定件数を超えて抽出された場合、エラー画面表示
			Call asErrorHTML(2)
			Exit Function
		end if
	case else
	end select
	'▲by seike 	add-end▲

	'SQL文作成
'	If ((apintTransFlg = "0") Or (apintTransFlg = "1") Or (apintKigyoFlg = "0")) Then
	If ((apintTransFlg = "0") Or (apintTransFlg = "1") Or (apintKigyoFlg = "0")) Or (apintTransFlg = "2") Then
		'**食材関連付ﾏｽﾀ/FDB商品ﾃﾞｰﾀ照会業者Login時**
		xStr = ""
		xStr = xStr & "SELECT distinct"
		xStr = xStr & "		  業者食材CD"
		xStr = xStr & "     , 業者食材名称"
		xStr = xStr & "     , WM_FDB商品情報.業者CD"
		xStr = xStr & "     , 業者名称"
		xStr = xStr & "     , WM_FDB商品情報.メーカーコード"
		xStr = xStr & "     , WM_FDB商品情報.メーカープライベートコード"
		xStr = xStr & "     , WM_FDB商品情報.共通商品コード"
		xStr = xStr & "     , FDBFLG"
		xStr = xStr & "     , メーカー名"
		xStr = xStr & "     , 商品名"
		xStr = xStr & "     , JICFS名称"
		xStr = xStr & "     , 希望小売価格"
		xStr = xStr & "     , WM_FDB商品情報.内容量"
		xStr = xStr & "     , 内容量単位"
		xStr = xStr & "     , 発売日"
		xStr = xStr & "     , 最新更新日付"
		xStr = xStr & "     , 画像ﾌｧｲﾙ業者CD"
		xStr = xStr & "     , 画像ﾌｧｲﾙﾌﾗｸﾞ"
		xStr = xStr & "     , REPLACE(商品カナ名・長, '''', '') AS 商品カナ名・長"
		xStr = xStr & "     , ISNULL(COUNT_ITF,0)"
		xStr = xStr & "     , ISNULL(ITFｺｰﾄﾞ情報.ITFｺｰﾄﾞ,0)"
		'■Rev9.11.11	add-sta■
		xStr = xStr & "     , WM_FDB商品情報.企業登録ﾌﾗｸﾞ"
		xStr = xStr & "     , WM_FDB商品情報.品質非公開ﾌﾗｸﾞ"
		xStr = xStr & "     , WM_FDB商品情報.価格非公開ﾌﾗｸﾞ"
		xStr = xStr & "     , WM_FDB商品情報.商品情報業者CD"
		if Clng(Session("WK_ComType")) = 2 then
			xStr = xStr & "     , M_ﾕｰｻﾞ関連付け.企業CD"
		Else 
			xStr = xStr & "     , 0 "		
		end if
		'■by Seike		add-end■
		'■Rev12.2.10	add-sta■'規格書、変更履歴ボタン制御用
		If apintKigyoFlg = "0" then '商品データ照会（業者ログイン）から遷移時
			xStr = xStr & "     ,CASE WHEN ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日,'0000/00/00') <= '" & format(Now, "yyyy/mm/dd") & "' "
			xStr = xStr & "            AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日,'9999/99/99') >= '" & format(DateAdd("yyyy",-1,now()), "yyyy/mm/dd") & "' "
			xStr = xStr & "      THEN '' "
			xStr = xStr & "      ELSE 'disabled' END as ボタン制御 "
		Else
			xStr = xStr & "     ,'' as ボタン制御 "
		End if				
		'■Rev12.2.10	add-end■
		If CStr(Session("WK_ComType")) = CON_SIIRE Then
    		xStr = xStr & "     , ISNULL(M_FDBﾒｰｶｰ登録商品.企業公開商品ﾌﾗｸﾞ,'0') "
	    Else
	        xStr = xStr & "     , 0 AS 企業公開商品ﾌﾗｸﾞ "
	    End if
	    xStr = xStr & ", CASE WHEN M_FDB公開商品設定.企業CD IS NULL AND WM_FDB商品情報.企業公開商品ﾌﾗｸﾞ = 1 THEN 0 ELSE 1 END AS 選択ﾌﾗｸﾞ "
		xStr = xStr & "  FROM WM_FDB商品情報"
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_FDB商品情報_商品基本他 FDB商品情報"
'chg sta Rev 10.10.14
'		xStr = xStr & "    ON FDB商品情報.業者CD = (CASE WHEN WM_FDB商品情報.FDBFLG=1 THEN 0 ELSE WM_FDB商品情報.業者CD END)"
		xStr = xStr & "    ON FDB商品情報.業者CD = (CASE WHEN WM_FDB商品情報.FDBFLG=1 THEN 0 ELSE WM_FDB商品情報.商品情報業者CD END)"
'chg end Rev 10.10.14
		xStr = xStr & "   AND WM_FDB商品情報.メーカーコード = FDB商品情報.メーカーコード"
		xStr = xStr & "   AND WM_FDB商品情報.メーカープライベートコード = FDB商品情報.メーカープライベートコード"
		xStr = xStr & "   AND WM_FDB商品情報.共通商品コード=FDB商品情報.共通商品コード"
		if Clng(Session("WK_ComType")) = 2 then
			'□■　M_FDBメーカー登録商品　■□
			xStr = xStr & "  LEFT JOIN"	'※M_FDBﾒｰｶｰ登録商品で指定業者CDが0と自社CDと両方のデータがある場合、自社CDのデータを優先して取得する
			xStr = xStr & "       (SELECT M_FDBﾒｰｶｰ登録商品.*"
			xStr = xStr & "          FROM M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
			xStr = xStr & "         INNER JOIN"
			xStr = xStr & "               (SELECT メーカーコード"
			xStr = xStr & "                     , メーカープライベートコード"
			xStr = xStr & "                     , 共通商品コード"
			xStr = xStr & "                     , MAX(指定業者CD) AS 指定業者CD"
			xStr = xStr & "                  FROM M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
			xStr = xStr & "                 WHERE M_FDBﾒｰｶｰ登録商品.指定業者CD = 0"
			xStr = xStr & "                    OR M_FDBﾒｰｶｰ登録商品.指定業者CD = " & Clng(Session("WK_ComCD"))
			xStr = xStr & "                 GROUP BY"
			xStr = xStr & "                       メーカーコード"
			xStr = xStr & "                     , メーカープライベートコード"
			xStr = xStr & "                     , 共通商品コード"
			xStr = xStr & "               ) TEMP_FDBﾒｰｶｰ登録商品"
			xStr = xStr & "            ON M_FDBﾒｰｶｰ登録商品.メーカーコード             = TEMP_FDBﾒｰｶｰ登録商品.メーカーコード"
			xStr = xStr & "           AND M_FDBﾒｰｶｰ登録商品.メーカープライベートコード = TEMP_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
			xStr = xStr & "           AND M_FDBﾒｰｶｰ登録商品.共通商品コード             = TEMP_FDBﾒｰｶｰ登録商品.共通商品コード"
			xStr = xStr & "           AND M_FDBﾒｰｶｰ登録商品.指定業者CD                 = TEMP_FDBﾒｰｶｰ登録商品.指定業者CD"
			xStr = xStr & "       ) M_FDBﾒｰｶｰ登録商品"
			xStr = xStr & "   ON  M_FDBメーカー登録商品.メーカーコード				= WM_FDB商品情報.メーカーコード "
			xStr = xStr & "   AND M_FDBメーカー登録商品.メーカープライベートコード	= WM_FDB商品情報.メーカープライベートコード "
			xStr = xStr & "   AND M_FDBメーカー登録商品.共通商品コード				= WM_FDB商品情報.共通商品コード "
			'□■　M_ユーザ関連付け　■□
			xStr = xStr & "  LEFT JOIN"
			xStr = xStr & "       M_ﾒｰｶｰ"
			xStr = xStr & "    ON FDB商品情報.業者CD = 0"
			xStr = xStr & "   AND FDB商品情報.メーカーコード = M_ﾒｰｶｰ.ﾒｰｶｰCD"
			xStr = xStr & "  LEFT JOIN"
			xStr = xStr & "       M_ﾕｰｻﾞ関連付け"
			xStr = xStr & "    ON M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾕｰｻﾞ関連付け.関連企業CD"
			xStr = xStr & "   AND M_ﾕｰｻﾞ関連付け.企業CD =  " & CLng(Session("WK_ComCD"))
			xStr = xStr & "   AND M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & CStr(Session("LogonID")) & "'"
		End If
		'ITF情報数取得
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       (SELECT M_FDBITF情報.業者CD"
		xStr = xStr & "             , M_FDBITF情報.メーカーコード"
		xStr = xStr & "             , M_FDBITF情報.メーカープライベートコード"
		xStr = xStr & "             , M_FDBITF情報.共通商品コード"
		xStr = xStr & "             , COUNT(M_FDBITF情報.ITFコード) COUNT_ITF "
		xStr = xStr & "          FROM M_FDBITF情報 "
		xStr = xStr & "         GROUP BY"
		xStr = xStr & "               M_FDBITF情報.業者CD"
		xStr = xStr & "             , M_FDBITF情報.メーカーコード"
		xStr = xStr & "             , M_FDBITF情報.メーカープライベートコード"
		xStr = xStr & "             , M_FDBITF情報.共通商品コード"
		xStr = xStr & "       ) M_FDBITF情報 "
		xStr = xStr & "    ON FDB商品情報.業者CD = M_FDBITF情報.業者CD "
		xStr = xStr & "   AND FDB商品情報.メーカーコード = M_FDBITF情報.メーカーコード "
		xStr = xStr & "   AND FDB商品情報.メーカープライベートコード = M_FDBITF情報.メーカープライベートコード "
		xStr = xStr & "   AND FDB商品情報.共通商品コード = M_FDBITF情報.共通商品コード "
		'ITFコード 1件のものだけ名称取得
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       (SELECT M_FDBITF情報.業者CD"
		xStr = xStr & "             , M_FDBITF情報.メーカーコード"
		xStr = xStr & "             , M_FDBITF情報.メーカープライベートコード"
		xStr = xStr & "             , M_FDBITF情報.共通商品コード"
		xStr = xStr & "             , M_FDBITF情報.ITFコード "
		xStr = xStr & "          FROM M_FDBITF情報 "
		xStr = xStr & "       ) ITFｺｰﾄﾞ情報 "
		xStr = xStr & "    ON ITFｺｰﾄﾞ情報.業者CD = M_FDBITF情報.業者CD "
		xStr = xStr & "   AND ITFｺｰﾄﾞ情報.メーカーコード = M_FDBITF情報.メーカーコード "
		xStr = xStr & "   AND ITFｺｰﾄﾞ情報.メーカープライベートコード = M_FDBITF情報.メーカープライベートコード "
		xStr = xStr & "   AND ITFｺｰﾄﾞ情報.共通商品コード = M_FDBITF情報.共通商品コード "
		xStr = xStr & "   AND COUNT_ITF = 1 "		
		'■Rev12.2.10	add-sta■'規格書、変更履歴ボタン制御用
		If apintKigyoFlg = "0" then '商品データ照会（業者ログイン）から遷移時
			xStr = xStr & " LEFT JOIN M_FDBASPIT使用期間 "
			xStr = xStr & "   ON  FDB商品情報.メーカーコード = M_FDBASPIT使用期間.メーカーコード "
			xStr = xStr & "   AND FDB商品情報.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
			xStr = xStr & "   AND FDB商品情報.共通商品コード = M_FDBASPIT使用期間.共通商品コード "
			xStr = xStr & "   AND FDB商品情報.業者CD = M_FDBASPIT使用期間.業者CD  "		
		End if 
		'■Rev12.2.10	add-end■
		xStr = xStr & " LEFT JOIN M_FDB公開商品設定"
		xStr = xStr & " ON  M_FDB公開商品設定.メーカーコード = WM_FDB商品情報.メーカーコード"
		xStr = xStr & " AND M_FDB公開商品設定.メーカープライベートコード = WM_FDB商品情報.メーカープライベートコード"
		xStr = xStr & " AND M_FDB公開商品設定.共通商品コード = WM_FDB商品情報.共通商品コード"
		xStr = xStr & " AND M_FDB公開商品設定.仕入先CD = 0 "
		xStr = xStr & " AND M_FDB公開商品設定.業者CD = 0 "
		xStr = xStr & " AND M_FDB公開商品設定.企業CD in (" & apstrKigyoCd & ")"
		xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xStr = xStr & "   AND 作成日時 = '" & agstrDateTime & "' "
'add sta Rev 10.10.14
		'複数の業者ｺｰﾄﾞがある場合は、ﾒｰｶｰ及び企業で登録した商品のみ表示
		If xFukusuGyoshaFlg = 1 Then
			xStr = xStr & "   AND (商品情報業者CD = 0 "
			xStr = xStr & "        OR 企業登録ﾌﾗｸﾞ = 1 )"
		Else
			'業者ｺｰﾄﾞが1つ かつ 企業ﾛｸﾞｲﾝ関連付ﾏｽﾀの場合は、該当業者orﾒｰｶｰor企業で登録した商品のみ表示
			If apintTransFlg = "2" Then
				xStr = xStr & "   AND (商品情報業者CD = 0 "
				xStr = xStr & "        OR 商品情報業者CD = " & Trim(xGyoshaCd(0))
				xStr = xStr & "        OR 企業登録ﾌﾗｸﾞ = 1 )"
			End If		
		End If
'add end Rev 10.10.14
		xStr = xStr & " ORDER BY"
		xStr = xStr & "       業者CD"
		xStr = xStr & "     , メーカーコード"
		xStr = xStr & "     , メーカープライベートコード"
		xStr = xStr & "     , 共通商品コード"
'add sta Rev 10.10.14	'企業ﾛｸﾞｲﾝ関連付の際は、業者毎(ﾒｰｶｰ毎)で商品を分ける
		If apintTransFlg = "2" Then
			xStr = xStr & "     , FDBFLG"
		End If
'add end Rev 10.10.14
		xStr = xStr & "     , 業者食材CD"
		xStr = xStr & "     , 業者食材名称"
	Else
		'**FDB商品ﾃﾞｰﾀ照会企業Login時**
		xStr = ""
		xStr = xStr & "SELECT distinct"
		xStr = xStr & "		  WM_FDB商品情報.業者食材CD"
		xStr = xStr & "     , WM_FDB商品情報.業者食材名称"
		xStr = xStr & "     , WM_FDB商品情報.業者CD"
		xStr = xStr & "     , WM_FDB商品情報.業者名称"
		xStr = xStr & "     , WM_FDB商品情報.メーカーコード"
		xStr = xStr & "     , WM_FDB商品情報.メーカープライベートコード"
		xStr = xStr & "     , WM_FDB商品情報.共通商品コード"
		xStr = xStr & "     , WM_FDB商品情報.FDBFLG"
		xStr = xStr & "     , WM_FDB商品情報.メーカー名"
		xStr = xStr & "     , WM_FDB商品情報.商品名"
		xStr = xStr & "     , WM_FDB商品情報.JICFS名称"
		xStr = xStr & "     , WM_FDB商品情報.希望小売価格"
		xStr = xStr & "     , WM_FDB商品情報.内容量"
		xStr = xStr & "     , WM_FDB商品情報.内容量単位"
		xStr = xStr & "     , WM_FDB商品情報.発売日"
		xStr = xStr & "     , WM_FDB商品情報.最新更新日付"
		xStr = xStr & "     , WM_FDB商品情報.画像ﾌｧｲﾙ業者CD"
		xStr = xStr & "     , WM_FDB商品情報.画像ﾌｧｲﾙﾌﾗｸﾞ"
		xStr = xStr & "     , 同一ﾒｰｶｰ.同一ﾒｰｶｰ数"
		xStr = xStr & "     , 0"
		xStr = xStr & "     , CASE WHEN M_FDB商品関連1.ITFコード Is Not Null"
		xStr = xStr & "            THEN M_FDB商品関連1.ITFコード"
		xStr = xStr & "            ELSE M_FDB商品関連2.ITFコード END"
		'■Rev9.11.11	add-sta■
		xStr = xStr & "     , WM_FDB商品情報.企業登録ﾌﾗｸﾞ"
		xStr = xStr & "     , WM_FDB商品情報.品質非公開ﾌﾗｸﾞ"
		xStr = xStr & "     , WM_FDB商品情報.価格非公開ﾌﾗｸﾞ"
		xStr = xStr & "     , WM_FDB商品情報.商品情報業者CD"
		'■by Seike		add-end■
		'■Rev12.2.10	add-sta■'規格書、変更履歴ボタン制御用
		xStr = xStr & "     , 0 "  'dammy(indexをあわせるため)
		xStr = xStr & "     ,CASE WHEN ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日,'0000/00/00') <= '" & format(Now, "yyyy/mm/dd") & "' "
		xStr = xStr & "            AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日,'9999/99/99') >= '" & format(DateAdd("yyyy",-1,now()), "yyyy/mm/dd") & "' "
		xStr = xStr & "      THEN '' "
		xStr = xStr & "      ELSE 'disabled' END as ボタン制御 "	
		'■by sako		add-end■	
		xStr = xStr & "  FROM WM_FDB商品情報 "
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       (SELECT COUNT(*) AS 同一ﾒｰｶｰ数"
		xStr = xStr & "             , メーカーコード"
		xStr = xStr & "             , メーカープライベートコード"
		xStr = xStr & "             , 共通商品コード"
		xStr = xStr & "             , FDBFLG "
		xStr = xStr & "          FROM WM_FDB商品情報 "
		xStr = xStr & "         WHERE SESSIONID = '" & agstrSessionID & "'"
		xStr = xStr & "           AND 作成日時 = '" & agstrDateTime & "'"
		xStr = xStr & "         GROUP BY"
		xStr = xStr & "               メーカーコード"
		xStr = xStr & "             , メーカープライベートコード"
		xStr = xStr & "             , 共通商品コード"
		xStr = xStr & "             , FDBFLG "
		xStr = xStr & "       ) 同一ﾒｰｶｰ"
		xStr = xStr & "    ON WM_FDB商品情報.メーカーコード= 同一ﾒｰｶｰ.メーカーコード"
		xStr = xStr & "   AND WM_FDB商品情報.メーカープライベートコード=同一ﾒｰｶｰ.メーカープライベートコード"
		xStr = xStr & "   AND WM_FDB商品情報.共通商品コード= 同一ﾒｰｶｰ.共通商品コード"
		xStr = xStr & "   AND WM_FDB商品情報.FDBFLG= 同一ﾒｰｶｰ.FDBFLG "
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_FDB商品関連 M_FDB商品関連1"
		xStr = xStr & "    ON M_FDB商品関連1.企業CD = " & apstrKigyoCd
		xStr = xStr & "   AND WM_FDB商品情報.業者CD = M_FDB商品関連1.業者CD"
		xStr = xStr & "   AND WM_FDB商品情報.業者食材CD = M_FDB商品関連1.業者食材CD"
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_FDB商品関連 M_FDB商品関連2"
		xStr = xStr & "    ON M_FDB商品関連2.企業CD = 0"
		xStr = xStr & "   AND WM_FDB商品情報.業者CD = M_FDB商品関連2.業者CD"
		xStr = xStr & "   AND WM_FDB商品情報.業者食材CD = M_FDB商品関連2.業者食材CD"
		''■Rev12.2.10	add-sta■規格書、変更履歴ボタン制御用JOIN
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
		xStr = xStr & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.企業CD "
		xStr = xStr & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
		xStr = xStr & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
		xStr = xStr & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
		xStr = xStr & " LEFT JOIN M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間"
		xStr = xStr & "   ON  M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード "
		xStr = xStr & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
		xStr = xStr & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード "
		xStr = xStr & "   AND M_FDB商品情報_商品基本他.企業CD = M_FDBASPIT使用期間.企業CD  "		
		''■Rev12.2.10	add-end■
		xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xStr = xStr & "   AND 作成日時 = '" & agstrDateTime & "'"
		xStr = xStr & " ORDER BY"
		xStr = xStr & "       メーカーコード"
		xStr = xStr & "     , メーカープライベートコード"
		xStr = xStr & "     , 共通商品コード"
		xStr = xStr & "     , FDBFLG"
		xStr = xStr & "     , 業者食材CD"
		xStr = xStr & "     , 業者食材名称"
		xStr = xStr & "     , 業者CD"
	End If
	'検索データの取得
	select case cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afSelect_FdbData(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_SUCCESS  '成功
        call csOutputLogTxt(err.number, "afSelect_FdbData(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		'▼Rev9.11.11	削除▼
		'取得件数に応じて処理分岐
		'If aglngTotalData >= FDB_SEARCH_MAX Then
		'	指定件数を超えて抽出された場合、エラー画面表示
		'	Call asErrorHTML(2)
		'	Exit Function
		'end if
		'▲by seike		削除▲
	case else
	end select
	

	afSelect_FdbData=true
				
end function
%>

<%
function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(9桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim acintNumIn
Dim apintNum
Dim apintKekka
Dim apintLen
   
    if xNum <> "" then
		acintNumIn = Split(xNum,".")
		apintNum = acintNumIn(0)
		select case len(apintNum)
		case 1,2,3
			apintKekka = apintNum
		case 6,5,4
			apintLen = len(apintNum) - 3
			apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)				
		case 7,8,9
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
	
		end select
	
		if ubound(acintNumIn,1)>0 then
		apintKekka = apintKekka & "." & acintNumIn(1)
		end if
	end if
	cfKanmaformat = apintKekka

end function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: M_FDB商品関連付の登録/更新
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*　　　　　　: 2010/10/14 Rev 10.10.14 企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ登録処理追加　by 神田
'*　　　　　　: Rev 17.3.16 企業が関連付けた場合のTBLFLG更新漏れ対応　by 土井
'************************************************************************
Dim xUpdShokuzaiCd	    '業者食材CD
Dim xUpdShokuzaiNm	    '業者食材名称
Dim xUpdGyosyaCd	    '業者CD
Dim xUpdKigyoCd	        '企業CD
Dim xUpdMakerCd         'ﾒｰｶｰｺｰﾄﾞ
Dim xUpdMakerPriCd      'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Dim xUpdComItemCd       '共通商品ｺｰﾄﾞ
Dim xUpdITFCd			'ITFｺｰﾄﾞ
Dim xUpdFdbFlg          'FDBFLG
Dim xUpdxIdx            '選択ｲﾝﾃﾞｯｸｽ
Dim xKigyoFlg			'企業登録ﾌﾗｸﾞ
Dim xIdx			    '添字
Dim xCount			    'ﾃﾞｰﾀ数
Dim agstrData()         'ﾃﾞｰﾀ格納
on error resume next

    afUpdate = false

    xUpdShokuzaiCd = Split(Request("hidShokuzaiCd"),",")
    xUpdShokuzaiNm = Split(Request("hidShokuzaiNm"),",")
    xUpdGyosyaCd = Split(Request("hidGyosyaCd"),",")
	xUpdKigyoCd = Split(Request("hidKigyoCd"),",")
	xUpdMakerCd = Split(Request("hidMakerCd"),",")
	xUpdMakerPriCd = Split(Request("hidMakerPriCd"),",")
	xUpdComItemCd = Split(Request("hidComItemCd"),",")
	xUpdITFCd = Split(Request("hidITFCd"),",")
	xUpdFdbFlg = Split(Request("hidFdbFlg"),",")
	xUpdxIdx = Request("hidxIdx")
	xKigyoFlg = Split(Request("hidKigyoTorokuFlg"),",")
	
	objConn.BeginTrans
	
	'**業者食材単位で登録時**
	if xUpdKigyoCd(0) = "0" then
		
		xStr = "DELETE FROM M_FDB商品関連 "
		xStr = xStr & "WHERE 業者食材CD= '" & Trim(xUpdShokuzaiCd(xUpdxIdx)) & "' AND "
		xStr = xStr & "業者CD= " & Trim(xUpdGyosyaCd(xUpdxIdx)) & " AND "
		xStr = xStr & "企業CD IN (" & Request("hidKigyoCd") & ")" 
			
		objConn.execute xStr
		
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
			call csInsLog(0,xStr,0,err.number,err.Description,false)
			call asErrorHTML(SQL_NG)
			objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
			exit function
		else
			call csInsLog(0,xStr,1,err.number,err.Description,false)
		end if
				
		xStr = "INSERT INTO M_FDB商品関連 "
		xStr = xStr & "SELECT "
		xStr = xStr & Trim(xUpdGyosyaCd(xUpdxIdx)) & ","
		xStr = xStr & "0,'"
		xStr = xStr & Trim(xUpdShokuzaiCd(xUpdxIdx)) & "','"
		xStr = xStr & Trim(xUpdMakerCd(xUpdxIdx)) & "','"
		xStr = xStr & Trim(xUpdMakerPriCd(xUpdxIdx)) & "','"
		xStr = xStr & Trim(xUpdComItemCd(xUpdxIdx)) & "','"
		xStr = xStr & Trim(xUpdITFCd(xUpdxIdx)) & "',"
		xStr = xStr & Trim(xUpdFdbFlg(xUpdxIdx)) & ",'"
		xStr = xStr & Session("LogonID") & "','" & cfSetDatetime() & "' "
		xStr = xStr & "FROM M_FDB商品情報_商品基本他 "
	    xStr = xStr & "WHERE "
	    
	    if Trim(xUpdFdbFlg(xUpdxIdx)) = "1" then
			xStr = xStr & "M_FDB商品情報_商品基本他.業者CD = 0 " & " AND "
	    else
			xStr = xStr & "M_FDB商品情報_商品基本他.業者CD = " & Trim(xUpdGyosyaCd(xUpdxIdx)) & " AND "
	    end if

		xStr = xStr & "M_FDB商品情報_商品基本他.メーカーコード ='" & Trim(xUpdMakerCd(xUpdxIdx)) & "' AND "
		xStr = xStr & "M_FDB商品情報_商品基本他.メーカープライベートコード ='" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "' AND "
		xStr = xStr & "M_FDB商品情報_商品基本他.共通商品コード ='" & Trim(xUpdComItemCd(xUpdxIdx)) & "' "
		
		objConn.execute xStr
		
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
			call csInsLog(0,xStr,0,err.number,err.Description,false)
			objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
			call asErrorHTML(SQL_NG)
			exit function
		else
			call csInsLog(0,xStr,1,err.number,err.Description,false)
		end if
		
		xStr = "DELETE FROM M_FDB商品関連 "
		xStr = xStr & "WHERE 業者食材CD= '" & Trim(xUpdShokuzaiCd(xUpdxIdx)) & "' AND "
		xStr = xStr & "業者CD= " & Trim(xUpdGyosyaCd(xUpdxIdx)) & " AND "
		xStr = xStr & "メーカーコード= '" & Trim(xUpdMakerCd(xUpdxIdx)) & "' AND "
		xStr = xStr & "メーカープライベートコード= '" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "' AND "
		xStr = xStr & "共通商品コード= '" & Trim(xUpdComItemCd(xUpdxIdx)) & "' AND "
		xStr = xStr & "FDBFLG= " & Trim(xUpdFdbFlg(xUpdxIdx)) & " AND "
		xStr = xStr & "企業CD<> 0 "
			
		objConn.execute xStr
		
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
			call csInsLog(0,xStr,0,err.number,err.Description,false)
			asErrorHTML(SQL_NG)
			objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
			exit function
		else
			call csInsLog(0,xStr,1,err.number,err.Description,false)
		end if

	else
'add sta Rev 10.10.14
		If apintTransFlg = "2" Then
		'**企業食材単位/業者食材CDで登録時**　<<企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時>>
			For xIdx=0 To Ubound(xUpdGyosyaCd)
				'===== M_FDB商品関連の存在ﾁｪｯｸ =====
'				xStr = "SELECT * FROM M_FDB商品関連 "
'				xStr = xStr & " WHERE 業者CD= " & Trim(xUpdGyosyaCd(xIdx))
'				xStr = xStr & " AND 企業CD= " & Trim(xUpdKigyoCd(xUpdxIdx))
'				xStr = xStr & " AND 業者食材CD= '" & Trim(xUpdShokuzaiCd(xIdx)) & "'"
'				'検索データの取得
'				Select Case cfMkArraySearchData(xStr,xCount,agstrData,false)
'				Case SQL_NG
'					'Dbエラー時処理
'					Call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
'					Call asErrorHTML(SQL_NG)
'					Exit Function
'				End Select
'				
'				'M_FDB商品関連にﾃﾞｰﾀが存在する場合はDelete
'				If xCount > 0 Then
'					xStr = " DELETE FROM M_FDB商品関連"
'					xStr = xStr & " WHERE 業者CD= " & Trim(xUpdGyosyaCd(xIdx))
'					xStr = xStr & " AND 企業CD= " & Trim(xUpdKigyoCd(xUpdxIdx))
'					xStr = xStr & " AND 業者食材CD= '" & Trim(xUpdShokuzaiCd(xIdx)) & "'"
'					objConn.execute xStr				
'					If err<>0 Then
'						Call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
'						Call csInsLog(0,xStr,0,err.number,err.Description,false)
'						objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
'						Call asErrorHTML(SQL_NG)
'						Exit Function
'					Else
'						Call csInsLog(0,xStr,1,err.number,err.Description,false)
'					End If
'				End If
				
				'===== M_FDB商品関連_企業の存在ﾁｪｯｸ =====
				xStr = "SELECT * FROM M_FDB商品関連_企業 "
				xStr = xStr & " WHERE 業者CD= " & Trim(xUpdGyosyaCd(xIdx))
				xStr = xStr & " AND 企業CD= " & Trim(xUpdKigyoCd(xUpdxIdx))
				xStr = xStr & " AND 業者食材CD= '" & Trim(xUpdShokuzaiCd(xIdx)) & "'"	
				'検索データの取得
				Select Case cfMkArraySearchData(xStr,xCount,agstrData,false)
				Case SQL_NG
					'Dbエラー時処理
					Call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
					Call asErrorHTML(SQL_NG)
					Exit Function
				End Select
			    
			    If xCount = 0 then
					xStr = "INSERT INTO M_FDB商品関連_企業 "
					xStr = xStr & "SELECT "
					xStr = xStr & Trim(xUpdGyosyaCd(xIdx)) & ","
					xStr = xStr & Trim(xUpdKigyoCd(xUpdxIdx)) & ",'"
					xStr = xStr & Trim(xUpdShokuzaiCd(xIdx)) & "','"
					xStr = xStr & Trim(xUpdMakerCd(xUpdxIdx)) & "','"
					xStr = xStr & Trim(xUpdMakerPriCd(xUpdxIdx)) & "','"
					xStr = xStr & Trim(xUpdComItemCd(xUpdxIdx)) & "','"
					xStr = xStr & Trim(xUpdITFCd(xUpdxIdx)) & "',"
					'商品登録ﾃｰﾌﾞﾙの決定
					If Trim(xKigyoFlg(xUpdxIdx)) = "1" Then
						'企業登録商品の場合						
						xStr = xStr & "CASE WHEN M_FDB商品情報_商品基本他_企業.企業CD=0 THEN 1 ELSE 0 END, "
						xStr = xStr & "1, '"	'2010/11/15 add by doi
						xStr = xStr & Session("LogonID") & "','" & cfSetDatetime() & "' "
						xStr = xStr & "FROM M_FDB商品情報_商品基本他_企業 "
						xStr = xStr & "WHERE "
						If Trim(xUpdFdbFlg(xUpdxIdx)) = "1" Then
							xStr = xStr & "M_FDB商品情報_商品基本他_企業.企業CD = 0 " & " AND "
						Else
							xStr = xStr & "M_FDB商品情報_商品基本他_企業.企業CD = " & Trim(xUpdKigyoCd(xUpdxIdx)) & " AND "
						End If
						xStr = xStr & "M_FDB商品情報_商品基本他_企業.メーカーコード ='" & Trim(xUpdMakerCd(xUpdxIdx)) & "' AND "
						xStr = xStr & "M_FDB商品情報_商品基本他_企業.メーカープライベートコード ='" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "' AND "
						xStr = xStr & "M_FDB商品情報_商品基本他_企業.共通商品コード ='" & Trim(xUpdComItemCd(xUpdxIdx)) & "' "
					Else
						xStr = xStr & "CASE WHEN M_FDB商品情報_商品基本他.業者CD=0 THEN 1 ELSE 0 END, "
						xStr = xStr & "0, '"	'2010/11/15 add by doi
						xStr = xStr & Session("LogonID") & "','" & cfSetDatetime() & "' "
						xStr = xStr & "FROM M_FDB商品情報_商品基本他 "
						xStr = xStr & "WHERE "
						If Trim(xUpdFdbFlg(xUpdxIdx)) = "1" Then
							xStr = xStr & "M_FDB商品情報_商品基本他.業者CD = 0 " & " AND "
						Else
							xStr = xStr & "M_FDB商品情報_商品基本他.業者CD = " & Trim(xUpdGyosyaCd(xIdx)) & " AND "
						End If
						xStr = xStr & "M_FDB商品情報_商品基本他.メーカーコード ='" & Trim(xUpdMakerCd(xUpdxIdx)) & "' AND "
						xStr = xStr & "M_FDB商品情報_商品基本他.メーカープライベートコード ='" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "' AND "
						xStr = xStr & "M_FDB商品情報_商品基本他.共通商品コード ='" & Trim(xUpdComItemCd(xUpdxIdx)) & "' "
					End If						
				Else  
				    xStr = "UPDATE M_FDB商品関連_企業 SET "
				    xStr = xStr & "メーカーコード ='" & Trim(xUpdMakerCd(xUpdxIdx)) & "', "
					xStr = xStr & "メーカープライベートコード ='" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "', "
					xStr = xStr & "共通商品コード ='" & Trim(xUpdComItemCd(xUpdxIdx)) & "', "
					xStr = xStr & "ITFコード ='" & Trim(xUpdITFCd(xUpdxIdx)) & "',"
					xStr = xStr & "FDBFLG =" & Trim(xUpdFdbFlg(xUpdxIdx)) & ", "
                    If Trim(xKigyoFlg(xUpdxIdx)) = "1" Then
                        '企業登録商品の場合
					    xStr = xStr & "TBLFLG = 1, "
                    Else
                        '業者orメーカー登録商品の場合
					    xStr = xStr & "TBLFLG = 0, "
                    End If
					xStr = xStr & "ﾕｰｻﾞID='" & Session("LogonID") & "', "
					xStr = xStr & "更新日付='" & cfSetDatetime() & "' "
					xStr = xStr & "WHERE "
					xStr = xStr & "M_FDB商品関連_企業.企業CD = " & Trim(xUpdKigyoCd(xUpdxIdx)) & " AND "
					xStr = xStr & "M_FDB商品関連_企業.業者CD= " & Trim(xUpdGyosyaCd(xIdx)) & " AND "
					xStr = xStr & "M_FDB商品関連_企業.業者食材CD= '" & Trim(xUpdShokuzaiCd(xIdx)) & "' "
				End If
	    
				objConn.execute xStr				
				If err<>0 Then
					Call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
					Call csInsLog(0,xStr,0,err.number,err.Description,false)
					objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
					Call asErrorHTML(SQL_NG)
					Exit Function
				Else
					Call csInsLog(0,xStr,1,err.number,err.Description,false)
				End If
			Next	
		Else
'add end Rev 10.10.14

		'**業者食材単位/企業で登録時**
			for xIdx=0 to ubound(xUpdKigyoCd)
				
				xStr = "SELECT * FROM M_FDB商品関連 "
			    xStr = xStr & "WHERE "
			    xStr = xStr & "業者CD= " & Trim(xUpdGyosyaCd(xUpdxIdx)) & " AND "
			    xStr = xStr & "企業CD= 0 AND "
			    xStr = xStr & "業者食材CD= '" & Trim(xUpdShokuzaiCd(xUpdxIdx)) & "' AND "
			    xStr = xStr & "メーカーコード= '" & Trim(xUpdMakerCd(xUpdxIdx)) & "' AND "
				xStr = xStr & "メーカープライベートコード= '" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "' AND "
				xStr = xStr & "共通商品コード= '" & Trim(xUpdComItemCd(xUpdxIdx)) & "' AND "
				xStr = xStr & "ITFコード= '" & Trim(xUpdITFCd(xUpdxIdx)) & "' AND "
				xStr = xStr & "FDBFLG= " & Trim(xUpdFdbFlg(xUpdxIdx)) 
				
				'検索データの取得
				select case cfMkArraySearchData(xStr,xCount,agstrData,false)
				case SQL_NG
					'Dbエラー時処理
					call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
					call asErrorHTML(SQL_NG)
					exit function
				end select
						
				if xCount = 0 then
	
					xStr = "SELECT * FROM M_FDB商品関連 "
					xStr = xStr & "WHERE "
					xStr = xStr & "業者CD= " & Trim(xUpdGyosyaCd(xUpdxIdx)) & " AND "
					xStr = xStr & "企業CD= " & Trim(xUpdKigyoCd(xIdx)) & " AND "
					xStr = xStr & "業者食材CD= '" & Trim(xUpdShokuzaiCd(xUpdxIdx)) & "' "
								
					'検索データの取得
					select case cfMkArraySearchData(xStr,xCount,agstrData,false)
					case SQL_NG
						'Dbエラー時処理
						call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
						call asErrorHTML(SQL_NG)
						exit function
					end select
				    
				    if xCount = 0 then
					
						xStr = "INSERT INTO M_FDB商品関連 "
						xStr = xStr & "SELECT "
						xStr = xStr & Trim(xUpdGyosyaCd(xUpdxIdx)) & ","
						xStr = xStr & Trim(xUpdKigyoCd(xIdx)) & ",'"
						xStr = xStr & Trim(xUpdShokuzaiCd(xUpdxIdx)) & "','"
						xStr = xStr & Trim(xUpdMakerCd(xUpdxIdx)) & "','"
						xStr = xStr & Trim(xUpdMakerPriCd(xUpdxIdx)) & "','"
						xStr = xStr & Trim(xUpdComItemCd(xUpdxIdx)) & "','"
						xStr = xStr & Trim(xUpdITFCd(xUpdxIdx)) & "',"
						xStr = xStr & "CASE WHEN M_FDB商品情報_商品基本他.業者CD=0 THEN 1 ELSE 0 END, '"
						xStr = xStr & Session("LogonID") & "','" & cfSetDatetime() & "' "
						xStr = xStr & "FROM M_FDB商品情報_商品基本他 "
						xStr = xStr & "WHERE "
						if Trim(xUpdFdbFlg(xUpdxIdx)) = "1" then
							xStr = xStr & "M_FDB商品情報_商品基本他.業者CD = 0 " & " AND "
						else
							xStr = xStr & "M_FDB商品情報_商品基本他.業者CD = " & Trim(xUpdGyosyaCd(xUpdxIdx)) & " AND "
						end if
						xStr = xStr & "M_FDB商品情報_商品基本他.メーカーコード ='" & Trim(xUpdMakerCd(xUpdxIdx)) & "' AND "
						xStr = xStr & "M_FDB商品情報_商品基本他.メーカープライベートコード ='" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "' AND "
						xStr = xStr & "M_FDB商品情報_商品基本他.共通商品コード ='" & Trim(xUpdComItemCd(xUpdxIdx)) & "' "
			    
					else
					   
					    xStr = "UPDATE M_FDB商品関連 SET "
					    xStr = xStr & "メーカーコード ='" & Trim(xUpdMakerCd(xUpdxIdx)) & "', "
						xStr = xStr & "メーカープライベートコード ='" & Trim(xUpdMakerPriCd(xUpdxIdx)) & "', "
						xStr = xStr & "共通商品コード ='" & Trim(xUpdComItemCd(xUpdxIdx)) & "', "
						xStr = xStr & "ITFコード ='" & Trim(xUpdITFCd(xUpdxIdx)) & "',"
						xStr = xStr & "FDBFLG =" & Trim(xUpdFdbFlg(xUpdxIdx)) & ", "
						xStr = xStr & "ﾕｰｻﾞID='" & Session("LogonID") & "', "
						xStr = xStr & "更新日付='" & cfSetDatetime() & "' "
						xStr = xStr & "WHERE "
						xStr = xStr & "M_FDB商品関連.業者CD = " & Trim(xUpdGyosyaCd(xUpdxIdx)) & " AND "
						xStr = xStr & "企業CD= " & Trim(xUpdKigyoCd(xIdx)) & " AND "
						xStr = xStr & "業者食材CD= '" & Trim(xUpdShokuzaiCd(xUpdxIdx)) & "' "
					
					end if
		    
					objConn.execute xStr
										
					if err<>0 then
						call csOutputLogTxt(err.number, "afUpdate(meisaikanren.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
						call csInsLog(0,xStr,0,err.number,err.Description,false)
						objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
						call asErrorHTML(SQL_NG)
						exit function
					else
						call csInsLog(0,xStr,1,err.number,err.Description,false)
					end if
				
				end if
			next
		End If
	
	end if
	
	objConn.CommitTrans
	afUpdate = true
	
end function
%>

<%
Sub asEditHTML1()
'************************************************************************
'*  関数名      : Sub asEditHTML1() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        : 食材関連付ﾏｽﾀ/FDB商品ﾃﾞｰﾀ照会業者Login時
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2010/10/13 Rev 10.10.14 企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ　by 神田
'*              :                         表示件数を追加　by 神田
'*              : Rev 12.7.30 詳細ボタン押下時、更新モードにならないバグを修正 by 田坂
'*              : Rev 14. 9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xScrollHeight   'ｽｸﾛｰﾙ高さ
Dim titleKey
Dim xCount			'表示件数
'■Rev9.11.11	add-sta■
Dim	xYear
Dim	xMonth
Dim	xDate

Dim xintRowspan
Dim xstrTopposition
Dim xstrDataheight
if Clng(Session("WK_ComType")) = 2 then
	xintRowspan		= 4
	xstrTopposition	="92px"
	xstrDataheight	="78px"
else
	xintRowspan		= 3
	xstrTopposition	="69px"
	xstrDataheight	="70px"
end if
'■by seike		add-end■


	'ｽｸﾛｰﾙ高さ指定
	'if ubound(agstrTblData,2)>6 then
		xScrollHeight = "562"
	'else
	'	xScrollHeight = "table.height"
	'end if

'add sta Rev 10.10.14	
	'表示件数を取得
	titleKey = ""
	xCount = 0	
	For xIdx = 0 To Ubound(agstrTblData,2)
		If titleKey <> agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx) & agstrTblData(COL_KIGYOFLG,xIdx) Then
			xCount = xCount + 1
			titleKey = agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx) & agstrTblData(COL_KIGYOFLG,xIdx)
		End If
	Next
	titleKey = ""
'add end Rev 10.10.14

Dim xUserAgent
Dim xDivAllWidth
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xDivAllWidth = "640px"
    Else
        xDivAllWidth = "670px"
    End If

'HTML作成
%>
<body onload="ajStWindowChk();" onunload="ajAllWindowChk();" style="overflow-y:hidden">
	<DIV id="divAll" style="width:<%=xDivAllWidth%>; height:100%; overflow-y:hidden; overflow-x:auto;">
    <center>
    <form action="meisaikanren_check.asp" method=post name="frmMeisaiCheck" target="_self" onsubmit="return false" ></form>
	<form action="meisaikanren.asp" method="post" name="frmMeisai" target="_self" onsubmit="return false">

	<!--タイトル行-->
<%'add end Rev 10.10.14%>
	<div align="left">
		<strong>表示件数：<%=xCount%>件</strong><br>
	<%if Clng(Session("WK_ComType")) = 2 then%>
	<label>※【背景色】</label>
	<font class="tdData">　白：自社登録商品　</font>
	<font class="tdSelect">　赤：メーカー登録商品　</font>
	<font class="tdSyokuhin">　緑：食品標準成分表登録商品　</font>
	<%elseif Clng(Session("WK_ComType")) = 6 then%>
	<%else%>
	<label>※【背景色】</label>
	<font class="tdKigyoTouroku">　青：自社登録商品　</font>
	<font class="tdData">　白：仕入先登録商品　</font>
	<font class="tdSelect">　赤：メーカー登録商品　</font>
	<font class="tdSyokuhin">　緑：食品標準成分表登録商品　</font>
	<%end if%>
	</div>
<%'add end Rev 10.10.14%>
	<%'■Rev9.11.11	upd-sta■%>
	<TABLE align="center" width="638px" height="95%" border="0" cellspacing="0" cellpadding="0">
	<TR height="30px"><TD><DIV id="divTop" style="height:100%;">
	<table><tr><td height="3px"></td></tr></table>
	<table class="tblTitle" width="610px" align="left" style="table-layout: fixed">
	<%'■by Seike	add-end■%>
		<tr height="19px" class="tdCategory">
			<td width="150px" align="center" rowspan="<%=xintRowspan%>">画像</td>
			<td width="280px" align="left"   rowspan="<%=xintRowspan%>">①メーカー名<%If Clng(Session("WK_ComType")) = 3 Then Response.Write("[企業名称]") End If%><br>②商品名<%If Clng(Session("WK_ComType")) = 3 Then Response.Write("[企業食材名称]") End If%><br>③JICFS分類<%If Clng(Session("WK_ComType")) = 3 Then Response.Write("[企業食材コード]") End If%><br>④共通商品(JAN)</td>
			<td width="110px" align="left"   rowspan="<%=xintRowspan%>">⑤希望小売価格<br>⑥内容量(単位)<br>⑦発売日<br>⑧最新更新日付</td>
			<%'if apintTransFlg = "0" then%>
			<%if apintTransFlg = "0" Or apintTransFlg = "2" then%>
			<td width="70px" align="center">選択</td>
			<%else%>
			<td width="70px" align="center">規格書</td>
			<%end if%>
		</tr>
		<tr height="19px" class="tdCategory">
			<td width="70px" align="center">詳細</td>
		</tr>
		<%'■Rev9.11.11	add-sta■%>
		<tr height="19px" class="tdCategory">
			<td width="70px" align="center">変更履歴</td>
		</tr>
		<%if Clng(Session("WK_ComType")) = 2 then%>
		<tr height="19px" class="tdCategory">
			<td width="70px" align="center">公開設定</td>
		</tr>
		<%end if%>
		<%'■by Seike	add-end■%>
	</table>
	</div>
	</td>
	</tr>
	<tr>
	<td>
	<!--データ行-->
	<%'件数分Loop%>
	<DIV id="divMiddle" style="width:100%; height:100%; overflow:auto; overflow-x:hidden;">
    <table class="tblTitle" width="610px" align="left" style="table-layout: fixed">
	<%for xIdx = 0 to ubound(agstrTblData,2)%>
		<%'ｷｰ項目ごとで商品情報表示		add Rev 10.10.14%>
		<%If titleKey <> agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx) & agstrTblData(COL_KIGYOFLG,xIdx) Then%>

		<%if agstrTblData(COL_FDBFLG,xIdx)="1" then%>
			<%if agstrTblData(COL_KIGYOFLG,xIdx)="2" then%>
			<tr height="<%=xstrDataheight%>" class="tdSyokuhin">
			<% else %>
		    	<tr height="<%=xstrDataheight%>" class="tdSelect">
			<% End if %>
		<%'■Rev9.11.11	add-sta■%>
		<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="1" then%>
			<tr height="<%=xstrDataheight%>" class="tdKigyoTouroku">
		<%'■by Seike	add-end■%>
		<%'2014/07/10 Add Start%>
		<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="2" then%>
			<tr height="<%=xstrDataheight%>" class="tdSyokuhin">
		<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="3" then%>
			<tr height="<%=xstrDataheight%>" class="tdSyouhin">
		<%'2014/07/10 Add End%>
		<%else%>
		    <tr height="<%=xstrDataheight%>" class="tdData" >
		<%end if%>
				<td width="150px" align="center">
				<%if agstrTblData(COL_IMAGEFLG,xIdx)="1" then%>
<!--
				<img
				onload='if(this.height>this.width){this.style.height="64px"}else{this.style.width="100px"}'
				src="listfileout.asp?hidGyosyaCd=<%=agstrTblData(COL_IMGGYOUSYACD,xIdx)%>&hidMakerCd=<%=agstrTblData(COL_MAKERCD,xIdx)%>&hidMakerPriCd=<%=agstrTblData(COL_MAKERPRICD,xIdx)%>&hidComItemCd=<%=agstrTblData(COL_COMITEMCD,xIdx)%>&hidKigyoflg=<%=agstrTblData(COL_KIGYOFLG,xIdx)%>"></td>
-->
				<img height='64px' src="listfileout.asp?hidGyosyaCd=<%=agstrTblData(COL_IMGGYOUSYACD,xIdx)%>&hidMakerCd=<%=agstrTblData(COL_MAKERCD,xIdx)%>&hidMakerPriCd=<%=agstrTblData(COL_MAKERPRICD,xIdx)%>&hidComItemCd=<%=agstrTblData(COL_COMITEMCD,xIdx)%>&hidKigyoflg=<%=agstrTblData(COL_KIGYOFLG,xIdx)%>"></td>
				<%else%>
				</td>
				<%end if%>
				<td width="280px" align="left">①<%=agstrTblData(COL_MAKERNM,xIdx)%><br>②<%=agstrTblData(COL_ITEMNM,xIdx)%><br>③<%=agstrTblData(COL_JICFS,xIdx)%><br>④<%=agstrTblData(COL_COMITEMCD,xIdx)%></td>
				<td width="110px" align="left">⑤\<%=cfKanmaformat(agstrTblData(COL_PRICE,xIdx))%><br>⑥<%=cfKanmaformat(agstrTblData(COL_CONTENT,xIdx))%>&nbsp;<%=agstrTblData(COL_UNIT,xIdx)%><br>⑦<%=agstrTblData(COL_RELEASEDATE,xIdx)%><br>⑧<%=agstrTblData(COL_NEWDATE,xIdx)%></td>
				<td width="70px" align="center">
				<%'if apintTransFlg = "0" then%>
				<%if apintTransFlg = "0" Or apintTransFlg = "2" then%>
					<%if apintTransFlg = "0" And apstrKigyoCd = "0" And CStr(agstrTblData(COL_KIGYOSHOHINFLG,xIdx)) = "1" Then%>
				    <input type="button" name="btnSelect" value="選択" style="height:19px;width:65px" disabled>
					<%Else %>
					<input type="button" name="btnSelect" value="選択" style="height:19px;width:65px" onclick="ajAllWindowChk();frmMeisai.hidxIdx.value=<%=xIdx%>;afSelectBtn(<%=agstrTblData(COL_ITFCOUNT,xIdx)%>,<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>',<%=agstrTblData(COL_SELECTFLG,xIdx) %>);">
					<%End If %>
				<%elseif apintTransFlg = "1" then%>
					<%if apstrKigyoCd = "0" And CStr(agstrTblData(COL_KIGYOSHOHINFLG,xIdx)) = "1" Then%>
					<input type="button" name="btnSelect" value="選択" style="height:19px;width:65px" disabled>
					<%Else %>				
					<input type="button" name="btnSelect" value="選択" style="height:19px;width:65px" onclick="ajAllWindowChk();frmMeisai.hidxIdx.value=<%=xIdx%>;afFromSyokuzaiSelectBtn(<%=agstrTblData(COL_ITFCOUNT,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_ITEMNM,xIdx)%>','<%=agstrTblData(COL_ITEMKANA,xIdx)%>','<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>',<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SELECTFLG,xIdx) %>);">
					<%End If %>
				<%else %>
					<%'▼Rev 9.12.8	upd▼%>
					<%'■規格書に対しては全ての情報を送る(javascriptでfdb判断は有)■%>
					<%if CStr(agstrTblData(COL_KIGYOSHOHINFLG,xIdx)) = "1" then %>
					    <input type="button" name="btnStandard" value="規格書" <%=agstrTblData(COL_BUTTONDISABLED,xIdx)%> style="height:19px;width:65px" disabled>
                    <%else %>
					    <input type="button" name="btnStandard" value="規格書" <%=agstrTblData(COL_BUTTONDISABLED,xIdx)%> style="height:19px;width:65px" onclick="ajAllWindowChk();asStWindowOpen(<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=apstrKigyoCd%>','<%=agstrTblData(COL_ITFCD,xIdx)%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
                    <%end if %>
					<%'▲by Seike	end▲%>
				<%end if%>
					<%If (((CStr(agstrTblData(COL_FDBFLG,xIdx)) = "1") And (apstrComType <> "6")) Or (CInt(Request("hidKanrenFlg")) = "1")) Then %>
					<%'■閲覧モード■%>
						<%'利用者区分 = 仕入先時以外は閲覧モード%>
						<%If Clng(Session("WK_ComType")) = 2 Then%>
							<%if isnull(agstrTblData(COL_MAKERKANRENSIIRECD,xIdx)) = true then%>					
								<input type="button" name="btnDetale" value="詳細" style="height:19px;width:65px" onclick="ajAllWindowChk();asDetWindowOpen(2,<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_ITFCD,xIdx)%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>','','<%=agstrTblData(COL_GYOUSYACD,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
							<%else%>
								<input type="button" name="btnDetale" value="詳細" style="height:19px;width:65px" onclick="ajAllWindowChk();asDetWindowOpen(1,<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_ITFCD,xIdx)%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>','','<%=agstrTblData(COL_GYOUSYACD,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
							<%end if%>
						<%Else%>
							<input type="button" name="btnDetale" value="詳細" style="height:19px;width:65px" onclick="ajAllWindowChk();asDetWindowOpen(2,<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_ITFCD,xIdx)%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>','','<%=agstrTblData(COL_GYOUSYACD,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
						<%End If%>
					<%Else%>
					<input type="button" name="btnDetale" value="詳細" style="height:19px;width:65px" onclick="ajAllWindowChk();asDetWindowOpen(1,<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_ITFCD,xIdx)%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>','','<%=agstrTblData(COL_GYOUSYACD,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
					<%End If%>
					<%'■Rev9.11.11	add-sta■%>
					<%
					'最新更新日付を年、月、日に分ける。
						if Request("selDateH") <>"NOSELECT" then
							xYear  = Request("selDateH")
						else
							xYear=""
						end if
						if Request("selDateM") <>"NOSELECT" then
							xMonth = Request("selDateM")
						else
							xMonth=""
						end if
						if Request("selDateD") <>"NOSELECT" then
							xDate  = Request("selDateD")
						else
							xDate=""
						end if
					%>
						<input type="button" name="btnrireki" value="変更履歴" <%=agstrTblData(COL_BUTTONDISABLED,xIdx)%> style="height:19px;width:65px" onclick="ajAllWindowChk();asRirekiWindowOpen('<%=agstrTblData(COL_FDBFLG,xIdx)%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=xYear%>','<%=xMonth%>','<%=xDate%>','<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>','<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
						<%if Clng(Session("WK_ComType")) = 2 then%>
						    <%
						    if Clng(agstrTblData(COL_KIGYOSHOHINFLG,xIdx)) = 1 then 
						    %>
						        <input type="button" name="btnOpen" value="公開設定" style="height:19px;width:65px" disabled >
                            <%else %>
        						<input type="button" name="btnOpen" value="公開設定" style="height:19px;width:65px" onclick="ajAllWindowChk();asOpenWindowOpen('<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>','<%=agstrTblData(COL_FDBFLG,xIdx)%>','<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>');">
						    <%end if %>
						<%end if%>
					<%'■by Seike	add-end■%>
				</td>
			</tr>
			
			<%titleKey = agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx) & agstrTblData(COL_KIGYOFLG,xIdx)%>
		<%End If%>
					
		<!--隠し項目-->
			<%'▼Rev 9.11.11 upd▼%>
			<%'<input type="hidden" name="hidShokuzaiCd" value="<%=agstrTblData(COL_SYOKUZAICD,xIdx)%><%'">%>
			<%'<input type="hidden" name="hidShokuzaiNm" value="<%=agstrTblData(COL_SYOKUZAINM,xIdx)%><%'">%>
	        <%'<input type="hidden" name="hidGyosyaCd" value="<%=agstrTblData(COL_GYOUSYACD,xIdx)%><%'">%>
	        <%'<input type="hidden" name="hidGyosyaNm" value="<%=agstrTblData(COL_GYOUSYANM,xIdx)%><%'">%>
	        <%If apintTransFlg = "2" Then	'企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀの時は企業情報をﾙｰﾌﾟ%>
			<input type="hidden" name="hidKigyoCd" value="<%=apstrKigyoCd%>">
	        <%Else%>
	        <input type="hidden" name="hidShokuzaiCd" value="<%=Request("hidShokuzaiCd")%>">
			<input type="hidden" name="hidShokuzaiNm" value="<%=Request("hidShokuzaiNm")%>">
	        <input type="hidden" name="hidGyosyaCd" value="<%=Request("hidGyosyaCd")%>">
	        <input type="hidden" name="hidGyosyaNm" value="<%=Request("hidGyosyaNm")%>">
	        <%End If%>
	        <%'▲by Seike	end▲%>
			<input type="hidden" name="hidShokuzaiKana" value="<%=agstrTblData(COL_ITEMKANA,xIdx)%>">
	        <input type="hidden" name="hidMakerCd" value="<%=agstrTblData(COL_MAKERCD,xIdx)%>">
	        <input type="hidden" name="hidMakerPriCd" value="<%=agstrTblData(COL_MAKERPRICD,xIdx)%>">
			<input type="hidden" name="hidComItemCd" value="<%=agstrTblData(COL_COMITEMCD,xIdx)%>">
			<input type="hidden" name="hidFdbFlg" value="<%=agstrTblData(COL_FDBFLG,xIdx)%>">
			<input type="hidden" name="hidITFCount" value="<%=agstrTblData(COL_ITFCOUNT,xIdx)%>">
			<input type="hidden" name="hidITFCd" value="<%=agstrTblData(COL_ITFCD,xIdx)%>">
			<input type="hidden" name="hidItemNm" value="<%=agstrTblData(COL_ITEMNM,xIdx)%>">
			<input type="hidden" name="hidItemKana" value="<%=agstrTblData(COL_ITEMKANA,xIdx)%>">
			<input type="hidden" name="hidKigyoTorokuFlg" value="<%=agstrTblData(COL_KIGYOFLG,xIdx)%>">	<%'企業登録ﾌﾗｸﾞ%>

	<%next%>
    <!--引継項目-->
		<%If apintTransFlg = "2" Then	'企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀの時は業者情報はそのまま%>
		<input type="hidden" name="hidShokuzaiCd" value="<%=Request("hidShokuzaiCd")%>">
		<input type="hidden" name="hidShokuzaiNm" value="<%=Request("hidShokuzaiNm")%>">
		<input type="hidden" name="hidGyosyaCd" value="<%=Request("hidGyosyaCd")%>">
		<input type="hidden" name="hidGyosyaNm" value="<%=Request("hidGyosyaNm")%>">		
		<%Else%>
		<input type="hidden" name="hidKigyoCd" value="<%=apstrKigyoCd%>">
		<%End If%>
		<input type="hidden" name="hidxIdx" >
        <input type="hidden" name="hidUpFlg">
        <input type="hidden" name="hidComItemCount" value="<%=ubound(agstrTblData,2)%>">
        <input type="hidden" name="hidTransFlg" value="<%=apintTransFlg%>">
    </table>
    </div>
    </td>
    </tr>
	</div>
	</form>
	</center>
	</body>
	<script language="JavaScript">
	<!--
		<%if apintTransFlg <> "" then%>
			parent.fraCommand_k.afDisOffKensaku();
		<%end if%>    
	//-->
	</script>
	</html>
<%
end sub
%>

<%
Sub asEditHTML2()
'************************************************************************
'*  関数名      : Sub asEditHTML2() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : '**FDB商品ﾃﾞｰﾀ照会企業Login時**
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2010/10/14 Rev 10.10.14 表示件数を追加　by 神田
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx			  'ｲﾝﾃﾞｯｸｽ
Dim xJdx			  'ｲﾝﾃﾞｯｸｽ
Dim titleKey          'ﾀｲﾄﾙｷｰ
Dim xScrollHeight     'ｽｸﾛｰﾙ高さ
Dim xITFCD			'ITFコード
Dim xCount			'表示件数
'■Rev9.11.11	add-sta■
Dim	xYear
Dim	xMonth
Dim	xDate

Dim xintRowspan
Dim xstrTopposition
Dim xstrDataheight

if Clng(Session("WK_ComType")) = 2 then
	xintRowspan		= 4
	xstrTopposition	="92px"
	'xstrDataheight	="height=78px"
else
	xintRowspan		= 3
	xstrTopposition	="69px"
	'xstrDataheight	=""
end if

'■by seike		add-end■


	'ｽｸﾛｰﾙ高さ指定
	'if ubound(agstrTblData,2)>7 then
		xScrollHeight = "600"
	'else
	'	xScrollHeight = "table.height"
	'end if
	
	titleKey=""
'add sta Rev 10.10.14	
	'表示件数を取得
	xCount = 0	
	For xIdx = 0 To Ubound(agstrTblData,2)
		If titleKey <> agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx) Then
			xCount = xCount + 1
			titleKey = agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx)
		End If
	Next
	titleKey = ""
'add end Rev 10.10.14

Dim xUserAgent
Dim xDivAllWidth
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xDivAllWidth = "1010px"
    Else
        xDivAllWidth = "1050px"
    End If


'HTML作成
%>
<body onload="ajStWindowChk();" onunload="ajAllWindowChk();" style="overflow-y:hidden;">
<%'★☆★☆　DIV START　☆★☆★%>
<DIV id="divAll" style="width:<%=xDivAllWidth%>; height:100%; overflow-y:hidden; overflow-x:auto;">
    <center>
			<%'add end Rev 10.10.14%>
				<div align="left">
					<strong>表示件数：<%=xCount%>件</strong>
<!-- -->
			<%if Clng(Session("WK_ComType")) = 2 then%>
				　　※【背景色】　　　　　
					<font class="tdData">　白：自社登録商品　</font>
					<font class="tdSelect">　赤：メーカー登録商品　</font>
					<font class="tdSyokuhin">　緑：食品標準成分表登録商品　</font>
			<%elseif Clng(Session("WK_ComType")) = 6 then%>
			<%else%>
				　　※【背景色】　　　　
					<font class="tdKigyoTouroku">　青：自社登録商品　</font>
					<font class="tdData">　白：仕入先登録商品　</font>
					<font class="tdSelect">　赤：メーカー登録商品　</font>
					<font class="tdSyokuhin">　緑：食品標準成分表登録商品　</font>
					<font class="tdSyouhin">　ｸﾞﾚｰ：商品情報データ無　</font>
			<%end if%>
<!-- -->
				</div>
			<%'add end Rev 10.10.14%>
		<TABLE align="center" style="width:1010px; height:96%;" border="0" cellspacing="0" cellpadding="0">
			<TR height="67px">
				<TD>
					<%'★☆★☆　DIV タイトル部　☆★☆★%>
					<DIV id="divTop" style="height:100%">
					<table><tr><td height="3px"></td></tr></table>
						<%'■Rev9.11.11	upd-sta■%>
						<table class="tblTitle" width="975px" align="left" style="table-layout: fixed">
						<%'■by Seike	upd-end■%>
							<tr height="19px" class="tdCategory">
								<td width="140px" align="center" rowspan="<%=xintRowspan%>">画像</td>
								<td width="300px" align="left" rowspan="<%=xintRowspan%>">①メーカー名&nbsp;&nbsp;<%If Clng(Session("WK_ComType")) = 3 Then Response.Write("[企業名称]") End If%><br>②商品名&nbsp;&nbsp;<%If Clng(Session("WK_ComType")) = 3 Then Response.Write("[企業食材名称]") End If%><br>③JICFS分類<br>④共通商品(JAN)&nbsp;&nbsp;<%If Clng(Session("WK_ComType")) = 3 Then Response.Write("[企業食材コード]") End If%></td>
								<td width="100px" align="left" rowspan="<%=xintRowspan%>">⑤希望小売価格<br>⑥内容量(単位)<br>⑦発売日<br>⑧最新更新日付</td>
								<td width="100px" align="left" rowspan="<%=xintRowspan%>">業者食材コード</td>
								<td width="140px" align="left" rowspan="<%=xintRowspan%>">業者食材名称</td>
								<td width="130px" align="left" rowspan="<%=xintRowspan%>">仕入先名称</td>
								<td width="65px" align="center">規格書</td>
							</tr>
							<tr height="19px" class="tdCategory">
								<td width="65px" align="center">詳細</td>
							</tr>
							<%'■Rev9.11.11	add-sta■%>
							<tr height="19px" class="tdCategory">
								<td width="65px" align="center">変更履歴</td>
							</tr>
							<%if Clng(Session("WK_ComType")) = 2 then%>
							<tr height="19px" class="tdCategory">
								<td width="65px" align="center">公開設定</td>
							</tr>
							<%end if%>
							<%'■by Seike	add-end■%>
						</table>
					</div>
					<%'★☆★☆　DIV タイトル部　☆★☆★%>
				</td>
			</tr>
			<tr>
				<td>
					<%'件数分Loop%>
					<%'★☆★☆　DIV データ部　☆★☆★%>
					<DIV id="divMiddle" style="width:100%; height:100%; overflow-y:scroll; overflow-x:hidden;">
						<%'■Rev9.11.11	upd-sta■%>
						<table class="tblTitle" width="975px" align="left" style="table-layout: fixed">
							<form action="meisaikanren.asp" method="post" name="frmMeisai2" target="_self" onsubmit="return false">
							<%'■by Seike	upd-end■%>
							<%for xIdx = 0 to ubound(agstrTblData,2)%>
								<%if titleKey <> agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx) then%>
									<%if agstrTblData(COL_FDBFLG,xIdx)="1" then%>
										<%if agstrTblData(COL_KIGYOFLG,xIdx)="2" then%>
											<tr height="<%=xstrDataheight%>" class="tdSyokuhin">
										<% else %>
								<tr class="tdSelect">
										<% End if %>
								<%'■Rev9.11.11	add-sta■%>
									<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="1" then%>
								<tr class="tdKigyoTouroku">
								<%'■by Seike	add-end■%>
<%'2014/07/10 Add Start%>
								<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="2" then%>
									<tr height="<%=xstrDataheight%>" class="tdSyokuhin">
								<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="3" then%>
									<tr height="<%=xstrDataheight%>" class="tdSyouhin">
<%'2014/07/10 Add End%>
									<%else%>
								<tr class="tdData">
									<%end if%>
									<td width="140px" align="center" rowspan="<%=agstrTblData(COL_ROWCOUNT,xIdx)%>">
									<%if agstrTblData(COL_IMAGEFLG,xIdx)="1" then%>
<!--
										<img
										onload='if(this.height>this.width){this.style.height="64px"}else{this.style.width="100px"}'
										src="listfileout.asp?hidGyosyaCd=<%=agstrTblData(COL_IMGGYOUSYACD,xIdx)%>&hidMakerCd=<%=agstrTblData(COL_MAKERCD,xIdx)%>&hidMakerPriCd=<%=agstrTblData(COL_MAKERPRICD,xIdx)%>&hidComItemCd=<%=agstrTblData(COL_COMITEMCD,xIdx)%>&hidKigyoflg=<%=agstrTblData(COL_KIGYOFLG,xIdx)%>"></td>
-->
										<img height='64px' src="listfileout.asp?hidGyosyaCd=<%=agstrTblData(COL_IMGGYOUSYACD,xIdx)%>&hidMakerCd=<%=agstrTblData(COL_MAKERCD,xIdx)%>&hidMakerPriCd=<%=agstrTblData(COL_MAKERPRICD,xIdx)%>&hidComItemCd=<%=agstrTblData(COL_COMITEMCD,xIdx)%>&hidKigyoflg=<%=agstrTblData(COL_KIGYOFLG,xIdx)%>"></td>
									<%else%>
										</td>
									<%end if%>
									<td width="300px" align="left" rowspan="<%=agstrTblData(COL_ROWCOUNT,xIdx)%>" valign="top">①<%=agstrTblData(COL_MAKERNM,xIdx)%><br>②<%=agstrTblData(COL_ITEMNM,xIdx)%><br>③<%=agstrTblData(COL_JICFS,xIdx)%><br>④<%=agstrTblData(COL_COMITEMCD,xIdx)%></td>
									<td width="100px" align="left" rowspan="<%=agstrTblData(COL_ROWCOUNT,xIdx)%>" valign="top">⑤\<%=cfKanmaformat(agstrTblData(COL_PRICE,xIdx))%><br>⑥<%=cfKanmaformat(agstrTblData(COL_CONTENT,xIdx))%>&nbsp;<%=agstrTblData(COL_UNIT,xIdx)%><br>⑦<%=agstrTblData(COL_RELEASEDATE,xIdx)%><br>⑧<%=agstrTblData(COL_NEWDATE,xIdx)%></td>
									<td width="100px" align="left"><%=agstrTblData(COL_SYOKUZAICD,xIdx)%></td>
									<td width="140px" align="left"><%=agstrTblData(COL_SYOKUZAINM,xIdx)%></td>
									<td width="130px" align="left"><%=agstrTblData(COL_GYOUSYANM,xIdx)%></td>
									<td width="65px"  align="center" rowspan="<%=agstrTblData(COL_ROWCOUNT,xIdx)%>" valign="center">
									<%
									For xJdx = 0 To (CInt(agstrTblData(COL_ROWCOUNT,xIdx)) - 1)					
										If (Trim(agstrTblData(COL_ITFCD,xIdx + xJdx)) <> "") Then
											If xITFCD <> "" Then
												xITFCD = xITFCD & ","
											End If
											xITFCD = xITFCD & Trim(agstrTblData(COL_ITFCD,xIdx + xJdx))
										End If
									Next
									%>
										<%'■Rev9.11.11	upd-sta■%>
										<%'■規格書に対しては全ての情報を送る(javascriptでfdb判断は有)■%>
										<input type="button" name="btnStandard" value="規格書"  <%=agstrTblData(COL_BUTTONDISABLED,xIdx)%> style="height:20px;width:65px" onclick="ajAllWindowChk();asStWindowOpen(<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=apstrKigyoCd%>','<%=xITFCD%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
										<%'□■　企業登録かつ本部ログイン時は更新モード　■□%>
										<%if agstrTblData(COL_KIGYOFLG,xIdx)="1" and Clng(Session("WK_ComType")) = 3 then%>
										<input type="button" name="btnDetale" value="詳細" style="height:20px;width:65px" onclick="ajAllWindowChk();asDetWindowOpen(3,<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=xITFCD%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>','<%=agstrTblData(COL_SYOKUZAICD,xIdx)%>','<%=agstrTblData(COL_GYOUSYACD,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
										<%else%>
										<input type="button" name="btnDetale" value="詳細" style="height:20px;width:65px" onclick="ajAllWindowChk();asDetWindowOpen(<%=apintDisplyFlg%>,<%=agstrTblData(COL_FDBFLG,xIdx)%>,<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>,'<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=xITFCD%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>','<%=agstrTblData(COL_SYOKUZAICD,xIdx)%>','<%=agstrTblData(COL_GYOUSYACD,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
										<%end if%>
										<%
										'最新更新日付を年、月、日に分ける。
										if Request("selDateH") <>"NOSELECT" then
											xYear  = Request("selDateH")
										else
											xYear=""
										end if
										if Request("selDateM") <>"NOSELECT" then
											xMonth = Request("selDateM")
										else
											xMonth=""
										end if
										if Request("selDateD") <>"NOSELECT" then
											xDate  = Request("selDateD")
										else
											xDate=""
										end if
										%>
										<input type="button" name="btnrireki" value="変更履歴"  <%=agstrTblData(COL_BUTTONDISABLED,xIdx)%> style="height:20px;width:65px" onclick="ajAllWindowChk();asRirekiWindowOpen('<%=agstrTblData(COL_FDBFLG,xIdx)%>','<%=agstrTblData(COL_KIGYOFLG,xIdx)%>','<%=xYear%>','<%=xMonth%>','<%=xDate%>','<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>','<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>');" <%If agstrTblData(COL_KIGYOFLG,xIdx)="3" Then Response.Write(" disabled='true'") End If%>>
										<%if Clng(Session("WK_ComType")) = 2 then%>
										<input type="button" name="btnOpen" value="公開設定" style="height:19px;width:65px" onclick="ajAllWindowChk();asOpenWindowOpen('<%=agstrTblData(COL_SHOHINGYOUSYACD,xIdx)%>','<%=agstrTblData(COL_FDBFLG,xIdx)%>','<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>','<%=agstrTblData(COL_QUALITYFLG,xIdx)%>','<%=agstrTblData(COL_VALUEFLG,xIdx)%>');">
										<%end if%>
										<%'■by Seike	upd-end■%>
										<%xITFCD = ""%>
									<% titleKey = agstrTblData(COL_MAKERCD,xIdx) & agstrTblData(COL_MAKERPRICD,xIdx) & agstrTblData(COL_COMITEMCD,xIdx) & agstrTblData(COL_FDBFLG,xIdx) %>
									</td>
								</tr>
								<%else%>
								<%if agstrTblData(COL_FDBFLG,xIdx)="1" then%>
									<%if agstrTblData(COL_KIGYOFLG,xIdx)="2" then%>
									<tr height="<%=xstrDataheight%>" class="tdSyokuhin">
									<% else %>
									<tr class="tdSelect">
									<% End if %>
								<%'■Rev9.11.11	add-sta■%>
								<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="1" then%>
								<tr class="tdKigyoTouroku">
								<%elseif agstrTblData(COL_KIGYOFLG,xIdx)="3" then%>
								<tr height="<%=xstrDataheight%>" class="tdSyouhin">
								<%'■by Seike	add-end■%>
								<%else%>
								<tr class="tdData" >
								<%end if%>
									<td width="100px" align="left"><%=agstrTblData(COL_SYOKUZAICD,xIdx)%></td>
									<td width="140px" align="left"><%=agstrTblData(COL_SYOKUZAINM,xIdx)%></td>
									<td width="130px" align="left"><%=agstrTblData(COL_GYOUSYANM,xIdx)%></td>
								</tr>
								<%end if%>
								<!--隠し項目-->
								<%'▼Rev 9.11.11 upd▼%>
								<%'<input type="hidden" name="hidShokuzaiCd" value="<%=agstrTblData(COL_SYOKUZAICD,xIdx)%><%'">%>
								<%'<input type="hidden" name="hidShokuzaiNm" value="<%=agstrTblData(COL_SYOKUZAINM,xIdx)%><%'">%>
								<%'<input type="hidden" name="hidGyosyaCd" value="<%=agstrTblData(COL_GYOUSYACD,xIdx)%><%'">%>
								<%'<input type="hidden" name="hidGyosyaNm" value="<%=agstrTblData(COL_GYOUSYANM,xIdx)%><%'">%>
								<input type="hidden" name="hidShokuzaiCd" value="<%=Request("hidShokuzaiCd")%>">
								<input type="hidden" name="hidShokuzaiNm" value="<%=Request("hidShokuzaiNm")%>">
								<input type="hidden" name="hidGyosyaCd" value="<%=Request("hidGyosyaCd")%>">
								<input type="hidden" name="hidGyosyaNm" value="<%=Request("hidGyosyaNm")%>">
								<%'▲by Seike	end▲%>
								<input type="hidden" name="hidMakerCd" value="<%=agstrTblData(COL_MAKERCD,xIdx)%>">
								<input type="hidden" name="hidMakerPriCd" value="<%=agstrTblData(COL_MAKERPRICD,xIdx)%>">
								<input type="hidden" name="hidComItemCd" value="<%=agstrTblData(COL_COMITEMCD,xIdx)%>">
								<input type="hidden" name="hidFdbFlg" value="<%=agstrTblData(COL_FDBFLG,xIdx)%>">
							<%next%>
						<%'--引継項目--%>	
								<input type="hidden" name="hidKigyoCd" value="<%=apstrKigyoCd%>">
								<input type="hidden" name="hidxIdx">
								<input type="hidden" name="hidUpFlg">
							</form>
						</table>
					</div>
					<%'★☆★☆　DIV データ部　☆★☆★%>
				</td>
			</tr>
		</table>
	</center>
</div>
<%'★☆★☆　DIV END　☆★☆★%>
</body>
<script language="JavaScript">
<!--
    <%if apintTransFlg <> "" then%>
	parent.fraCommand_k.afDisOffKensaku();
    <%end if%>
//-->
</script>
</html>
<%
end sub
%>

<%
Sub asKanrenHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
'HTML作成
%>

<body onload="parent.fraCommand_k.asCloseWin();parent.close();parent.window.opener.parent.fraCommand.afKensaku();">
	<form action="meisai.asp?hidError=<%=agstrError%>" method="post" name="frmKanren" target="fraMeisai" onsubmit="return false">
	
	</form>
	</body>
	</html>

<%
end sub
%>

<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*  　　　　　: 2009/04/21 Rev 9.4.21  取得件数制御追加(case 2) by tamura
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
	case 2 
		xMsg = "検索結果が" & FDB_SEARCH_MAX & "件を超えています。<BR>絞り込み条件を変更し、再度検索してください。"
	case SQL_DATA_NONE 
		xMsg = "検索データはありませんでした"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body> 
	<table class="tblCommand" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
</body>
<script language="JavaScript">
<!--
	
	<%if apintTransFlg = "0" then%>
		parent.window.opener.parent.fraCommand.afDisOffKensaku();
		parent.fraCommand_k.afDisOffKensaku();
	<%elseif apintTransFlg = "1" then%>
		parent.fraCommand_k.afDisOffKensaku();
//add sta Rev 10.10.14
	<%elseif apintTransFlg = "2" then%>
		parent.fraCommand_k.afDisOffKensaku();
//add end Rev 10.10.14
	<%end if%>

//-->

</script>
</html>
<%
end sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名      : Sub asJavascript() 
'*  機能概要    : JavaScript関数呼び出し
'*  引数        : 
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : Rev19.2.13 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) ASP画面遷移をPHP新画面へ切替 by 藤本
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    
    call cfFormatNumber

%>

<script language="JavaScript">
<!--
//選択ボタン押下処理
function afSelectBtn(xITFCount,xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xSelectFlg)
{
    //食材関連マスタより遷移
    parent.fraCommand_k.afDisable();

    if (xSelectFlg == 0) {
        alert("この商品情報と関連付けは行えません");
        return false;
    }    
	if (xITFCount > 1) {
		asITFWindowOpen(xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd)
	}else{
		if (afUpdateMsg() == false){
			return false;
		}
	}
	
	return true;
}

//選択ボタン押下処理 (業者企業食材ﾏｽﾀより遷移)
function afFromSyokuzaiSelectBtn(xITFCount,xGyosyaCd,xShokuzaiNm,xShokuzaiKana,xMakerCD,xMakerPriCd,xComItemCd,xFdbFlg,xSelectFlg)
{
    if (xSelectFlg == 0) {
        alert("この商品情報と関連付けは行えません");
        return false;
    }
	//業者企業食材マスタより遷移
	if (xITFCount > 1) {
		parent.fraCommand_k.afDisable();
		asITFWindowOpen(xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd)
	}else{
		var xIdx = frmMeisai.hidxIdx.value
		if (frmMeisai.hidComItemCount.value > 0){
			xITFCd = frmMeisai.hidITFCd[xIdx].value
		}else{
			xITFCd = frmMeisai.hidITFCd.value
		}
		afReturnSyokuzaiNm(xShokuzaiNm,xShokuzaiKana,xMakerCD,xMakerPriCd,xComItemCd,xFdbFlg,xITFCd)
	}
}



function afUpdateMsg()
{
	if (confirm("関連付けしますか？")){
		//2重クリック防止
		frmMeisai.hidUpFlg.value=1;
		frmMeisai.submit();
		return true;
	}else{
	    parent.fraCommand_k.afDisOffKensaku();
		return false;}

}

//業者企業食材ﾏｽﾀに食材名を返却
function afReturnSyokuzaiNm(xShokuzaiNm,xShokuzaiKana,xMakerCD,xMakerPriCd,xComItemCd,xFdbflg,xITFCd)
{
    parent.opener.document.inputForm.txtShohinName.value= xShokuzaiNm;
    parent.opener.document.inputForm.hidShohinName.value= xShokuzaiNm;
    //業者食材名称と業者食材カナ名称が空白だったらFDB商品名称をｾｯﾄ
    if (parent.opener.document.inputForm.shiiresakiShokuzaiName.value==''){
        parent.opener.document.inputForm.shiiresakiShokuzaiName.value=xShokuzaiNm;
    }
    if (parent.opener.document.inputForm.shiiresakiShokuzaiKana.value==''){
        parent.opener.document.inputForm.shiiresakiShokuzaiKana.value=xShokuzaiKana;
    }
    parent.opener.asSetKigyoShokuzaiName();
    parent.opener.asSetKigyoShokuzaiKanaName();
    parent.opener.document.inputForm.hidMakerCd.value = xMakerCD;
	parent.opener.document.inputForm.hidMakerPCd.value = xMakerPriCd;
	parent.opener.document.inputForm.hidCoShohin.value = xComItemCd;
	parent.opener.document.inputForm.hidFDBFLG.value = xFdbflg;
	parent.opener.document.inputForm.hidITFCode.value = xITFCd;
	parent.close();
}

//規格書画面ｳｲﾝﾄﾞｳを開く
var apStSubWin;
function asStWindowOpen(xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xKigyoCd,xITFCd,xKigyoRegistFlg,xflgSecretHin,xflgSecretKak)
{
var url
var option
var xPrm
var xTraderCd
	ajStWindowChk();
	
	//FDB商品のときは0,それ以外のときは登録業者CDをTraderCdに渡す
	if (xFdbFlg=='1'){
		xTraderCd = 0;
	}else{
		xTraderCd = xGyosyaCd;
	}
	//Rev9.11.11 hidKigyoRegistFlg add
	xPrm ="hidTraderCd=" + xTraderCd + "&hidMakerCd=" + xMakerCD + "&hidMakerPrivateCd=" + xMakerPriCd + 
	      "&hidCommonItemCd=" + xComItemCd  + "&hidKigyoCd=" + xKigyoCd + "&hidITFCode=" + xITFCd + 
	      "&hidKigyoRegistFlg=" + xKigyoRegistFlg + "&hidflgSecretHin=" + xflgSecretHin + "&hidflgSecretKak=" + xflgSecretKak
	url = '../fmf070/default.asp?' + xPrm

	option = 'top=0,left=0,width=400,height=70,' 
	option = option + 'toolbar=no,menubar=no,scrollbar=no,directories=no'
	option = option + 'status=no,location=no,resizable=no'
	
	apStSubWin = window.open(url,'ProWin',option)
}

//規格書画面ｳｲﾝﾄﾞｳを閉じる
function ajStWindowChk()
{
	if (apStSubWin==null){
		return true;	}
	if (apStSubWin.closed){
		return true;
	}else{
		apStSubWin.close();}
}

//詳細画面ｳｲﾝﾄﾞｳを開く
var apDetWin;
var apDisplyFlg;
function asDetWindowOpen(xDisplyFlg,xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xITFCode,xOwnRegistflg,xflgSecretHin,xflgSecretKak,xGShokuzaiCd,xGcd)
{
var url
var option
var xNewGyosyaCd

   	//FDB商品のときは0,それ以外のときは登録業者CDを業者CDに渡す
	if (xFdbFlg=='1'){
		xNewGyosyaCd = 0;
	}else{
		xNewGyosyaCd = xGyosyaCd;
	}

	ajDetWindowChk();
	//表示ﾌﾗｸﾞ(xDisplyFlg)1;更新ﾓｰﾄﾞ 2;閲覧ﾓｰﾄﾞ 3;更新ﾓｰﾄﾞ(fmf025)
	url = ''
	if (xDisplyFlg < 3) {
		url = url + '../fmf020/default.asp'
		url = url + "?OwnRegistFlg=" + xOwnRegistflg
		url = url + "&GyosyaCd=" + xNewGyosyaCd
		url = url + "&HyojiFlg=" + xDisplyFlg
	} else {
		url = url + '../fmf025/default.asp?'
		url = url + "?OwnRegistFlg=" + xOwnRegistflg
		url = url + "&GyosyaCd=" + xNewGyosyaCd
		url = url + "&HyojiFlg=" + '1'
	}
	url = url + "&MakerCd=" + xMakerCD
	url = url + "&MakerPrvCd=" + xMakerPriCd
	url = url + "&CmGoodsCd=" + xComItemCd
	url = url + "&hidITFCode=" + xITFCode
	url = url + "&hidflgSecretHin=" + xflgSecretHin
	url = url + "&hidflgSecretKak=" + xflgSecretKak
	url = url + "&GSyokuzaiCd=" + xGShokuzaiCd
	url = url + "&Gcd=" + xGcd

	option = 'top=0,left=0,width=1050,height=650,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	
	apDetWin = window.open(url,'DetWin',option)
}
//詳細画面ｳｲﾝﾄﾞｳを閉じる
function ajDetWindowChk()
{
	if (apDetWin==null){
		return true;	}
	if (apDetWin.closed){
		return true;
	}else{
		apDetWin.close();}
}
//■Rev9.11.11	add-sta■
//商品情報履歴ｳｲﾝﾄﾞｳを開く
var apRirekiWin;
function asRirekiWindowOpen(xFdbFlg,xRegistOwnFlg,xYear,xMonth,xDate,xGyosyaCd,xMakerCd,xMakerPrvCd,xComItemCd,xflgSecretHin,xflgSecretKak)
{
var url
var option
var xPrm
var xNewGyosyaCd

   	//FDB商品のときは0,それ以外のときは登録業者CDを業者CDに渡す
	if (xFdbFlg=='1'){
		xNewGyosyaCd = 0;
	}else{
		xNewGyosyaCd = xGyosyaCd;
	}
	apRirekiSubWin();
	//引数
	xPrm ="OwnRegistFlg=" + xRegistOwnFlg + "&SelYear=" + xYear + "&SelMonth=" + xMonth + "&SelDate=" + xDate + "&GyosyaCd=" + xNewGyosyaCd + "&MakerCd=" + xMakerCd + "&MakerPrvCd=" + xMakerPrvCd + "&ComItemCd=" + xComItemCd + "&hidflgSecretHin=" + xflgSecretHin + "&hidflgSecretKak=" + xflgSecretKak
	//引数をURLに貼り付け
	url = '../fmf110/default.asp?' + xPrm
	option = 'top=0,left=0,width=1100,height=650,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	apRirekiWin = window.open(url,'RirekiWin',option)
}
function apRirekiSubWin()
{
	if (apRirekiWin==null){
		return true;	}
	if (apRirekiWin.closed){
		return true;
	}else{
		apRirekiWin.close();}
}
//商品情報公開設定画面ｳｲﾝﾄﾞｳを開く
var apOpenSubWin;
function asOpenWindowOpen(xGyosyaCd,xFdbFlg,xMakerCD,xMakerPriCd,xComItemCd,xflgSecretHin,xflgSecretKak)
{
var url
var option
var xPrm
	
	//FDB商品のときは0,それ以外のときは登録業者CDをTraderCdに渡す
	if (xFdbFlg=='1'){
		xTraderCd = 0;
	}else{
		xTraderCd = xGyosyaCd;
	}
	
	ajOpenWindowChk();
	
	xPrm ="hidGyosyaCd=" + xTraderCd + "&hidMakerCd=" + xMakerCD + "&hidMakerPrivateCd=" + xMakerPriCd + 
	      "&hidCommonItemCd=" + xComItemCd  + "&hidflgSecretHin=" + xflgSecretHin + "&hidflgSecretKak=" + xflgSecretKak
	url = 'popopen.asp?' + xPrm

	option = 'top=0,left=0,width=520,height=450,' 
	option = option + 'toolbar=no,menubar=no,scrollbar=no,directories=no'
	option = option + 'status=no,location=no,resizable=no'

	apOpenSubWin = window.open(url,'OpenWin',option)
}

//商品情報公開設定画面ｳｲﾝﾄﾞｳを閉じる
function ajOpenWindowChk()
{
	if (apOpenSubWin==null){
		return true;	}
	if (apOpenSubWin.closed){
		return true;
	}else{
		apOpenSubWin.close();}
}
//■by seike	add-end■
//ITF選択画面ｳｲﾝﾄﾞｳを開く
var apITFSubWin;
function asITFWindowOpen(xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd)
{
var url
var option
var xPrm
var xTraderCd

	ajStWindowChk();
	
	//FDB商品のときは0,それ以外のときは登録業者CDをTraderCdに渡す
	if (xFdbFlg=='1'){
		xTraderCd = 0;
	}else{
		xTraderCd = xGyosyaCd;
	}

	xPrm ="hidTraderCd=" + xTraderCd + "&hidMakerCd=" + xMakerCD + "&hidMakerPrivateCd=" + xMakerPriCd + 
	      "&hidCommonItemCd=" + xComItemCd
	
	url = 'selectitf/default.asp?' + xPrm

	option = 'top=0,left=0,width=500,height=110,' 
	option = option + 'toolbar=no,menubar=no,scrollbar=no,directories=no'
	option = option + 'status=no,location=no,resizable=no'
	
	apITFSubWin = window.open(url,'ITFWin',option)
}
//ITF選択画面ｳｲﾝﾄﾞｳを閉じる
function ajITFWindowChk()
{
	if (apITFSubWin==null){
		return true;	}
	if (apITFSubWin.closed){
		return true;
	}else{
		apITFSubWin.close();}
}
//ITF選択画面決定ボタン押下時
function ajITFDecision(xITFCd)
{
	var xIdx = frmMeisai.hidxIdx.value

//	if (frmMeisai.hidTransFlg.value == 0){
	if (frmMeisai.hidTransFlg.value == 0 || frmMeisai.hidTransFlg.value == 2){
    //食材関連マスタより遷移
		if (frmMeisai.hidComItemCount.value > 0){
			frmMeisai.hidITFCd[xIdx].value = xITFCd
		}else{
			frmMeisai.hidITFCd.value = xITFCd
		}
		ajITFWindowChk()
	
		if (afUpdateMsg() == false){
			return false;
		}
	}else{
	//業者企業食材マスタより遷移
		var xShokuzaiNm
		var xShokuzaiKana
		var xMakerCD
		var xMakerPriCd
		var xComItemCd
		var xFdbflg
				
		if (frmMeisai.hidComItemCount.value > 0){
			xShokuzaiNm = frmMeisai.hidItemNm[xIdx].value
			xShokuzaiKana = frmMeisai.hidItemKana[xIdx].value
			xMakerCD = frmMeisai.hidMakerCd[xIdx].value
			xMakerPriCd = frmMeisai.hidMakerPriCd[xIdx].value
			xComItemCd = frmMeisai.hidComItemCd[xIdx].value
			xFdbflg = frmMeisai.hidFdbFlg[xIdx].value
		}else{
			xShokuzaiNm = frmMeisai.hidItemNm.value
			xShokuzaiKana = frmMeisai.hidItemKana.value
			xMakerCD = frmMeisai.hidMakerCd.value
			xMakerPriCd = frmMeisai.hidMakerPriCd.value
			xComItemCd = frmMeisai.hidComItemCd.value
			xFdbflg = frmMeisai.hidFdbFlg.value
		}
		afReturnSyokuzaiNm(xShokuzaiNm,xShokuzaiKana,xMakerCD,xMakerPriCd,xComItemCd,xFdbflg,xITFCd)
	}
}

//'▼Rev 9.11.11	add▼
function ajAllWindowChk(){
	ajStWindowChk();
	ajITFWindowChk();
	ajDetWindowChk();
	apRirekiSubWin();
	ajOpenWindowChk();
}
//'▲by Seike		end▲

//-->
</script>

<%
end sub
%>