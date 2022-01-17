<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面表示
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : Rev 9.10.30 取得条件変更  by Seike
'*              : 2009/10/30 Rev 10.7.22 取得条件変更  by 土井
'*              : 2010/08/30 Rev 10.8.30 企業依頼食材：存在する業者食材の場合、企業依頼として表示しない
'*              :                        企業依頼食材(一覧ピンク行)の説明文言追加 by M.Iiduka
'*              : 2010/12/22 Rev 10.12.22 関連表示でASPIT使用期間を考慮  by 土井
'*              : Rev 11.12.26 業者食材名称に"#"が含まれる場合にエラーとなるバグ修正 by 鈴木
'*              : 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : 2014/06/24 Rev 14.6.24 カレンダー追加 by 樋野
'*              : Rev 14. 9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev 19.2.13 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) ASP画面遷移をPHP新画面へ切替 by 藤本
'*              : Rev 22.1.14  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type"  Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<%

Dim apintRcdNum				'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
Dim agstrTblData()			'検索結果ﾃﾞｰﾀ
Dim agblnResultFlg			'検索結果ﾌﾗｸﾞ
Dim agintUpFlg              '更新ﾌﾗｸﾞ
Dim agstrTitle()            'ﾀｲﾄﾙ行Disabled制御格納
Dim agstrSessionID          'SESSIONID
Dim agstrDateTime           '引継日時
Dim aplngGyosyaCd           '引継業者CD
Dim apstrGyosyaNm           '引継業者名称
Dim aplngKigyoCd			'引継企業CD
Dim aplngShokuzaiCdFrom     '引継業者食材ｺｰﾄﾞFrom
Dim aplngShokuzaiCdTo       '引継業者食材ｺｰﾄﾞTo
Dim apstrShokuzaiNm         '引継業者食材名称
Dim aplngDate               '引継業者食材更新
Dim apintFdbumu             '引継関連商品有無
Dim apintIrai               '引継商品関連付け依頼
Dim apintKigyoFlg           '引継企業ﾌﾗｸﾞ
Dim apintErrorpFlg          'ｴﾗｰｽｷｯﾌﾟﾌﾗｸﾞ
Dim apintSkipFlg            'ｽｷｯﾌﾟﾌﾗｸﾞ
Dim xSelShokuzaiCd          '選択業者食材ｺｰﾄﾞ
Dim xSelShokuzaiNm          '選択業者食材名称
Dim aplngSelectKigyoCd      '選択企業CD
Dim xSelectIndex            '選択INDEX

Dim apintSettei	            '引継検索条件
Dim aglngTotalData			'検索ﾃﾞｰﾀ総数
Dim apintHyojiKensu			'明細部に表示件数

Dim apstrSiiresakiData()	'仕入先ﾃﾞｰﾀ

Const COL_SYOKUZAICD     = 0
Const COL_SYOKUZAINM     = 1
Const COL_KIGYOCD        = 2
Const COL_KIGYONM        = 3
Const COL_SELECT         = 4
Const COL_MAKERCD        = 5
Const COL_MAKERPRICD     = 6
Const COL_COMITEMCD      = 7
Const COL_FDBFLG         = 8
Const COL_KANRENIRAI     = 9
Const COL_ALLMAKERCD     = 10
Const COL_ALLMAKERPRICD  = 11
Const COL_ALLCOMITEMCD   = 12
Const COL_ALLFDBFLG      = 13
Const COL_ALLSELECT      = 14
Const COL_NEWFLG	     = 15
Const COL_KIGYO_ITFCD    = 16
Const COL_ZENKIGYO_ITFCD = 17

	'ﾒｲﾝ
	call Main
	
Sub Main()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisai.asp)" & err.Description, "Error","fmf030")
		exit sub
	end if
	
	'更新ﾌﾗｸﾞ
	agintUpFlg=Request("hidUpFlg")
	
	'ｾｯｼｮﾝID/現在日時
	if agintUpFlg <> "" then
		agstrSessionID=request("hidSessionID")
		agstrDateTime=request("hidDateTime")
	else
		agstrSessionID = session.SessionID		
		agstrDateTime  = cfSetDatetime	
	end if
	
	'業者CD
	aplngGyosyaCd = Session("Wk_ComCD")
	'業者名称
	apstrGyosyaNm = Session("wk_ComName")
	'表示件数				
	apintHyojiKensu = Request("selKensu")
	'検索開始レコード位置設定
	apintRcdNum = clng(Request("hidRcdNumber"))
	
	'企業ｺｰド
	if InStr(Request("selKigyo"), "NOSELECT") > 0 then
	    redim aplngKigyoCd(0)
	    aplngKigyoCd(0) = "NOSELECT"
	else
		aplngKigyoCd = Split(Request("selKigyo"),", ")
	end if
	
	'業者食材ｺｰドFrom
	aplngShokuzaiCdFrom = Request("txtShokuzaiCdFrom")	
	'業者食材ｺｰドTo
	aplngShokuzaiCdTo = Request("txtShokuzaiCdTo")	
	'業者食材名称
	apstrShokuzaiNm = Request("txtShokuzaiNm")
	
	'業者食材更新
	if Request("selDateY") <> "99" and Request("selDateY") <> "" then
		aplngDate = format(Request("selDateY") & "/" & Request("selDateM") & "/" & Request("selDateD"),"yyyy/mm/dd")
	end if
	
	'FDB関連商品有無
	apintFdbumu = Request("rdoFdbumu")	
	'FDB商品関連付け依頼
	apintIrai = Request("rdoIrai")
	
	'ｴﾗｰ時Javascriptを書出さない
	apintErrorpFlg=false
	 
	select case agintUpFlg
	'**前／次ﾍﾟｰｼﾞﾎﾞﾀﾝ押下時（更新無）**
    case "0"
		'明細表示
		call asMeisaiHTML
	
	'**前／次ﾍﾟｰｼﾞﾎﾞﾀﾝ押下時（更新有)**
	case "1"
		'ﾃﾞｰﾀ更新
		if not(afUpdate) then exit sub
		'明細表示
		call asMeisaiHTML

	'**FDB登録依頼表ﾎﾞﾀﾝ押下時**
	case "2"
		'ﾃﾞｰﾀ更新
		if not(afUpdate) then exit sub
		'選択ﾁｪｯｸ
		call afSelectCheck
		'明細表示
		call asMeisaiHTML
		
	'**FDB登録依頼CSVﾎﾞﾀﾝ押下時**
	case "3"	
		'ﾃﾞｰﾀ更新
		if not(afUpdate) then exit sub
		'選択ﾁｪｯｸ
		call afSelectCheck
		'明細表示
		call asMeisaiHTML
		
	'**関連付け依頼確認ﾎﾞﾀﾝ押下時**
	case "4"	
		'ﾃﾞｰﾀ更新
		if not(afUpdate) then exit sub
		'選択ﾁｪｯｸ
		call afSelectCheck
		if apintSkipFlg = false then
			'確認済に更新
			if not(afUpdateMail) then exit sub
		end if
		'明細表示
		call asMeisaiHTML
	
	'**FDB関連付けﾎﾞﾀﾝ押下時**
	case "5"
		'ﾃﾞｰﾀ更新
		if not(afUpdate) then exit sub
		'選択ﾁｪｯｸ
		call afSelectCheck
		'明細表示
		call asMeisaiHTML
	
	'**FDB関連付け削除ﾎﾞﾀﾝ押下時**
	case "6"
		'ﾃﾞｰﾀ削除
		if not(afDelete) then exit sub
		'明細表示
		call asMeisaiHTML

   	'**初期表示**
	case else
	    'ﾜｰｸﾃｰﾌﾞﾙ作成
        call afInsdate
		'明細表示
		call asMeisaiHTML
	end select
	
	'ｴﾗｰ時Javascriptを書出さない
	if apintErrorpFlg=false then
		'javascript書出
		call asJavascript()
	end if
	
	'DB接続解除
	call cfCloseDatabase

end sub
%>

<%
Sub afInsdate()
'************************************************************************
'*  関数名　　: Sub afInsdate() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル(WM_FDB商品業者食材情報)の作成
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴  : 2009/01/20 Rev 8.12.15 新規作成  by 北原
'*  　　　　　: 2009/10/30 Rev 9.10.30 所得条件の追加 by Seike
'*  　　　　　: 2010/08/30 Rev 10.8.30 企業依頼食材：存在する業者食材の場合、企業依頼として表示しない by M.Iiduka
'*			　: 2012/02/10 Rev 12.2.10 検索条件にASPIT使用期間を追加 by 酒匂
'*  　　　　　: 2014/06/24 Rev 14.6.24 食の安心情報参照 by 樋野
'************************************************************************
Dim xIdx
Dim xCnt
on error resume next

	objConn.BeginTrans
	
	'SQL文作成
	xStr = "INSERT INTO WM_FDB商品業者食材情報 "
	xStr = xStr & "SELECT '" & agstrSessionID & "','"
	xStr = xStr &  agstrDateTime & "', "
	xStr = xStr & "M_業者企業食材.業者食材CD, "
	xStr = xStr & "M_業者企業食材.業者食材名称, "
	xStr = xStr & aplngGyosyaCd & ",'"
	xStr = xStr & apstrGyosyaNm & "', "
	xStr = xStr & "M_業者企業食材.規格, "
	xStr = xStr & "M_業者企業食材.企業CD, "
	xStr = xStr & "M_企業.企業略称, "
	xStr = xStr & "CASE WHEN M_FDB商品関連.業者食材CD IS NULL THEN '' ELSE M_FDB商品関連.メーカーコード END, "
	xStr = xStr & "CASE WHEN M_FDB商品関連.業者食材CD IS NULL THEN '' ELSE M_FDB商品関連.メーカープライベートコード END, "
	xStr = xStr & "CASE WHEN M_FDB商品関連.業者食材CD IS NULL THEN '' ELSE M_FDB商品関連.共通商品コード END, "
	xStr = xStr & "CASE WHEN M_FDB商品情報_商品基本他.業者CD=0 THEN 1 ELSE 0 END, "
	xStr = xStr & "M_FDB商品情報_商品基本他.商品名・長, "
	xStr = xStr & "0,"
	xStr = xStr & "CASE WHEN FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ IS NULL THEN 0 ELSE 1 END, "
	xStr = xStr & "CASE WHEN 全企業FDB商品関連.業者食材CD IS NULL THEN '' ELSE 全企業FDB商品関連.メーカーコード END, "
	xStr = xStr & "CASE WHEN 全企業FDB商品関連.業者食材CD IS NULL THEN '' ELSE 全企業FDB商品関連.メーカープライベートコード END, "
	xStr = xStr & "CASE WHEN 全企業FDB商品関連.業者食材CD IS NULL THEN '' ELSE 全企業FDB商品関連.共通商品コード END, "
	xStr = xStr & "CASE WHEN FDB商品情報.業者CD=0 THEN 1 ELSE 0 END, "
	xStr = xStr & "CASE WHEN 同一業者食材CD.業者食材CD IS NULL THEN '0' ELSE '9' END, "
	
	xStr = xStr & "0 AS 新規ﾌﾗｸﾞ, "
	xStr = xStr & "0 AS KeyCD "
	
	xStr = xStr & "FROM M_業者企業食材 "
	xStr = xStr & "INNER JOIN M_企業選択 ON "
	xStr = xStr & "M_業者企業食材.業者CD=M_企業選択.仕入先CD AND "
	xStr = xStr & "M_業者企業食材.企業CD=M_企業選択.企業CD "
	'Sta Rev 10.7.22 商品情報ﾏｽﾀに関連商品が登録されていない場合、関連無しとする　by doi
	'xStr = xStr & "LEFT JOIN M_FDB商品関連 ON "
	'xStr = xStr & "M_業者企業食材.業者食材CD=M_FDB商品関連.業者食材CD AND "
	'xStr = xStr & "M_業者企業食材.業者CD=M_FDB商品関連.業者CD AND "	
	'xStr = xStr & "M_業者企業食材.企業CD=M_FDB商品関連.企業CD "
	'xStr = xStr & "LEFT JOIN M_FDB商品関連 全企業FDB商品関連 ON "
	'xStr = xStr & "M_業者企業食材.業者食材CD=全企業FDB商品関連.業者食材CD AND "	
	'xStr = xStr & "M_業者企業食材.業者CD=全企業FDB商品関連.業者CD AND "	
	'xStr = xStr & "全企業FDB商品関連.企業CD=0 "
	xStr = xStr & "LEFT JOIN ("
	xStr = xStr & "SELECT M_FDB商品関連.* "
	xStr = xStr & "FROM M_FDB商品情報_商品基本他 INNER JOIN M_FDB商品関連 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品関連.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品関連.共通商品コード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END )) "	
	'Rev 10.12.22 ASPIT使用期間を考慮　Start
	xStr = xStr & "LEFT JOIN M_FDBASPIT使用期間 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD) "
	xStr = xStr & "WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日,'0000/00/00') <= '" & format(Now, "yyyy/mm/dd") & "' "
	xStr = xStr & "AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日,'9999/99/99') >= '" & format(DateAdd("yyyy",-1,now()), "yyyy/mm/dd") & "' "
	'Rev 10.12.22 End
	xStr = xStr & ") M_FDB商品関連 ON "
	xStr = xStr & "M_業者企業食材.業者食材CD=M_FDB商品関連.業者食材CD AND "
	xStr = xStr & "M_業者企業食材.業者CD=M_FDB商品関連.業者CD AND "	
	xStr = xStr & "M_業者企業食材.企業CD=M_FDB商品関連.企業CD "
	xStr = xStr & "LEFT JOIN ("
	xStr = xStr & "SELECT M_FDB商品関連.* "
	xStr = xStr & "FROM M_FDB商品情報_商品基本他 INNER JOIN M_FDB商品関連 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品関連.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品関連.共通商品コード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END )) "	
	'Rev 10.12.22 ASPIT使用期間を考慮　Start
	xStr = xStr & "LEFT JOIN M_FDBASPIT使用期間 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD) "
	xStr = xStr & "WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日,'0000/00/00') <= '" & format(Now, "yyyy/mm/dd") & "' "
	xStr = xStr & "AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日,'9999/99/99') >= '" & format(DateAdd("yyyy",-1,now()), "yyyy/mm/dd") & "' "
	'Rev 10.12.22 End
	xStr = xStr & ") 全企業FDB商品関連 ON "
	xStr = xStr & "M_業者企業食材.業者食材CD=全企業FDB商品関連.業者食材CD AND "	
	xStr = xStr & "M_業者企業食材.業者CD=全企業FDB商品関連.業者CD AND "	
	xStr = xStr & "全企業FDB商品関連.企業CD=0 "
	'end Rev 10.7.22
	xStr = xStr & "LEFT JOIN "
	xStr = xStr & "(SELECT DISTINCT 企業CD,業者CD,業者名称,業者食材CD,送信ﾌﾗｸﾞ "
	xStr = xStr & "FROM FD_ﾒｰﾙ送信ﾘｽﾄ "
	xStr = xStr & "WHERE 送信ﾌﾗｸﾞ=1 ) FD_ﾒｰﾙ送信ﾘｽﾄ ON "
	xStr = xStr & "M_業者企業食材.業者食材CD=FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD AND "	
	xStr = xStr & "M_業者企業食材.業者CD=FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD AND "	
	xStr = xStr & "M_業者企業食材.企業CD=FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD "
	xStr = xStr & "LEFT JOIN M_企業 ON "
	xStr = xStr & "M_業者企業食材.企業CD=M_企業.企業CD "
	xStr = xStr & "LEFT JOIN M_企業修正 ON "
	xStr = xStr & "M_業者企業食材.企業CD=M_企業修正.企業CD "
	xStr = xStr & "LEFT JOIN M_FDB商品情報_商品基本他 ON "
	xStr = xStr & "M_FDB商品情報_商品基本他.業者CD= ( CASE WHEN M_FDB商品関連.FDBFLG=1 THEN 0 ELSE M_FDB商品関連.業者CD END ) AND "
	xStr = xStr & "M_FDB商品関連.メーカーコード=M_FDB商品情報_商品基本他.メーカーコード AND "
	xStr = xStr & "M_FDB商品関連.メーカープライベートコード=M_FDB商品情報_商品基本他.メーカープライベートコード AND "
	xStr = xStr & "M_FDB商品関連.共通商品コード=M_FDB商品情報_商品基本他.共通商品コード "
	xStr = xStr & "LEFT JOIN M_FDB商品情報_商品基本他 FDB商品情報 ON "
	xStr = xStr & "FDB商品情報.業者CD= ( CASE WHEN 全企業FDB商品関連.FDBFLG=1 THEN 0 ELSE 全企業FDB商品関連.業者CD END ) AND "
	xStr = xStr & "全企業FDB商品関連.メーカーコード=FDB商品情報.メーカーコード AND "
	xStr = xStr & "全企業FDB商品関連.メーカープライベートコード=FDB商品情報.メーカープライベートコード AND "
	xStr = xStr & "全企業FDB商品関連.共通商品コード=FDB商品情報.共通商品コード "
	xStr = xStr & "LEFT JOIN ( "
	xStr = xStr & "SELECT M_業者企業食材.業者CD,M_業者企業食材.業者食材CD FROM M_業者企業食材 "
	xStr = xStr & "INNER JOIN M_業者企業食材 同一業者食材CD ON "
	xStr = xStr & "M_業者企業食材.業者CD=同一業者食材CD.業者CD AND "
	xStr = xStr & "M_業者企業食材.業者食材CD=同一業者食材CD.業者食材CD AND "
	xStr = xStr & "M_業者企業食材.業者食材名称<>同一業者食材CD.業者食材名称 "
	xStr = xStr & "GROUP BY M_業者企業食材.業者CD,M_業者企業食材.業者食材CD "
	xStr = xStr & ") 同一業者食材CD ON "
	xStr = xStr & "M_業者企業食材.業者食材CD=同一業者食材CD.業者食材CD AND "
	xStr = xStr & "M_業者企業食材.業者CD=同一業者食材CD.業者CD "
	
	xStr = xStr & " WHERE M_業者企業食材.業者CD = " & aplngGyosyaCd
	
	'企業コード
	if aplngKigyoCd(0) <> "NOSELECT" then 
		for xIdx = 0 to ubound(aplngKigyoCd,1)
		    if ubound(aplngKigyoCd,1) = 0 then
				xStr = xStr & " AND M_業者企業食材.企業CD = " & aplngKigyoCd(xIdx)
				exit for
		    end if
			select case xIdx
			case 0
				xStr = xStr & " AND (M_業者企業食材.企業CD = " & aplngKigyoCd(xIdx)
			case ubound(aplngKigyoCd,1)
				xStr = xStr & " OR M_業者企業食材.企業CD = " & aplngKigyoCd(xIdx) & ") "
			case else
				xStr = xStr & " OR M_業者企業食材.企業CD = " & aplngKigyoCd(xIdx) 
			end select
		next
	end if
	
	'業者食材コードFrom
	if aplngShokuzaiCdFrom <> "" then
		xStr = xStr & " AND M_業者企業食材.業者食材CD >='" & aplngShokuzaiCdFrom & "' "
	end if
	'業者食材コードTo
	if aplngShokuzaiCdTo <> "" then
		xStr = xStr & " AND M_業者企業食材.業者食材CD <='" & aplngShokuzaiCdTo & "' "
	end if
	'業者食材名称
	if apstrShokuzaiNm <> "" then
		xStr = xStr & " AND M_業者企業食材.業者食材名称 Like '%" & apstrShokuzaiNm & "%' "
	end if
	'業者食材更新
	if aplngDate <> "" then
		xStr = xStr & " AND ( M_業者企業食材.修正日付 >= '" & aplngDate & "' "
		xStr = xStr & " OR    M_業者企業食材.登録日付 >= '" & aplngDate & "' ) "
	end if
	'FDB関連商品有無
	select case apintFdbumu
	case "0"
		xStr = xStr & " AND ( M_FDB商品関連.業者食材CD IS NULL AND 全企業FDB商品関連.業者食材CD IS NULL ) "
	case "1"
		xStr = xStr & " AND ( M_FDB商品関連.業者食材CD IS NOT NULL OR 全企業FDB商品関連.業者食材CD IS NOT NULL ) "
	end select
	'商品関連付け依頼
	select case apintIrai
	case "0"
		xStr = xStr & " AND FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ IS NULL "
	case "1"
		xStr = xStr & " AND FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ = 1 "
	end select
	'■Rev9.10.30	add-sta■
	'商品情報管理区分
	xStr = xStr & " AND M_業者企業食材.商品情報管理区分 = 0 "
	'■by Seike		add-end■
	'食の安心情報
	xStr = xStr & " AND M_企業修正.食の安心情報サービス使用区分 = 1 "	

	'<新規食材情報>
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT '" & agstrSessionID & "','"
	xStr = xStr &  agstrDateTime & "', "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD, "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材名称, "
	xStr = xStr & aplngGyosyaCd & ",'"
	xStr = xStr & apstrGyosyaNm & "', "
	xStr = xStr & "'', "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD, "
	xStr = xStr & "M_企業.企業略称, "
	xStr = xStr & "'', "
	xStr = xStr & "'', "
	xStr = xStr & "'', "
	xStr = xStr & "0 AS FDBFLG, "
	xStr = xStr & "'', "
	xStr = xStr & "0, "
	xStr = xStr & "(CASE WHEN FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ = 1 THEN 1 ELSE 0 END), "
	xStr = xStr & "'', "
	xStr = xStr & "'', "
	xStr = xStr & "'', "
	xStr = xStr & "0 AS FDBFLG, "
	xStr = xStr & "0, "
	xStr = xStr & "1 AS 新規ﾌﾗｸﾞ, "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.KeyCD "
	
	xStr = xStr & "FROM FD_ﾒｰﾙ送信ﾘｽﾄ "
	xStr = xStr & "LEFT JOIN M_企業 ON "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = M_企業.企業CD "
	xStr = xStr & "LEFT JOIN M_FDB商品関連 ON "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = M_FDB商品関連.企業CD AND "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD = M_FDB商品関連.業者CD AND "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD = M_FDB商品関連.業者食材CD "
	xStr = xStr & "LEFT JOIN M_FDB商品関連 全企業FDB商品関連 ON "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = 全企業FDB商品関連.企業CD AND "
	xStr = xStr & "全企業FDB商品関連.企業CD = 0 AND "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD = 全企業FDB商品関連.業者CD AND "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD = 全企業FDB商品関連.業者食材CD "
	xStr = xStr & "LEFT JOIN M_業者企業食材 ON "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = M_業者企業食材.企業CD AND "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD = M_業者企業食材.業者CD AND "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD = M_業者企業食材.業者食材CD AND "
	xStr = xStr & "FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材名称 = M_業者企業食材.業者食材名称 "

	xStr = xStr & " WHERE FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD = " & aplngGyosyaCd
	xStr = xStr & " AND FD_ﾒｰﾙ送信ﾘｽﾄ.新規ﾌﾗｸﾞ = 1 "
	xStr = xStr & " AND M_業者企業食材.業者食材CD IS NULL "

	'企業コード
	if aplngKigyoCd(0) <> "NOSELECT" then 
		for xIdx = 0 to ubound(aplngKigyoCd,1)
		    if ubound(aplngKigyoCd,1) = 0 then
				xStr = xStr & " AND FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = " & aplngKigyoCd(xIdx)
				exit for
		    end if
			select case xIdx
			case 0
				xStr = xStr & " AND (FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = " & aplngKigyoCd(xIdx)
			case ubound(aplngKigyoCd,1)
				xStr = xStr & " OR FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = " & aplngKigyoCd(xIdx) & ") "
			case else
				xStr = xStr & " OR FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD = " & aplngKigyoCd(xIdx) 
			end select
		next
	end if
	
	'FDB関連商品有無
	select case apintFdbumu
	case "0"
		xStr = xStr & " AND ( M_FDB商品関連.業者食材CD IS NULL AND 全企業FDB商品関連.業者食材CD IS NULL ) "
	case "1"
		xStr = xStr & " AND ( M_FDB商品関連.業者食材CD IS NOT NULL OR 全企業FDB商品関連.業者食材CD IS NOT NULL ) "
	end select
	'商品関連付け依頼
	select case apintIrai
	case "0"
		xStr = xStr & " AND FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ <> 1 "
	case "1"
		xStr = xStr & " AND FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ = 1 "
	end select
	
	'[表示順]
	xStr = xStr & " ORDER BY 新規ﾌﾗｸﾞ DESC,業者食材CD,企業CD"
 'response.Write(xStr)   
    objConn.execute xStr ,xCnt

	If err<>0 Then
		call csOutputLogTxt(err.number, "afInsdate(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		call asErrorHTML(SQL_NG)
		objConn.RollbackTrans 'ロールバック
		exit sub
	end if
			
	objConn.CommitTrans
		
end sub
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: 選択ﾌﾗｸﾞ/全企業選択ﾌﾗｸﾞの更新
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim xIdx			    '添字
Dim xUpdShokuzaiCd	    '業者食材CD
Dim xUpdShokuzaiNm	    '業者食材名称
Dim xUpdKigyoCd	        '企業CD
Dim xUpdSelect          '選択
Dim xUpdAllSelect       '全企業選択
Dim titleKey            'CDｷｰ
on error resume next

	afUpdate=false
	
	titleKey=""    
    xUpdShokuzaiCd = Split(Request("hidShokuzaiCd"),",")
    xUpdShokuzaiNm = Split(Request("hidShokuzaiNm"),",")
	xUpdKigyoCd = Split(Request("hidKigyoCd"),",")
	xUpdSelect = Split(Request("hidSelect"),",")
	xUpdAllSelect = Split(Request("hidAllSelect"),",")

	objConn.BeginTrans
	
	for xIdx=0 to ubound(xUpdKigyoCd)
					
		'**選択ﾌﾗｸﾞの更新**
		xStr = "UPDATE WM_FDB商品業者食材情報 SET "
		xStr = xStr & "選択ﾌﾗｸﾞ=" & Trim(xUpdSelect(xIdx)) & " "
		xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
		xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
		xStr = xStr & "業者食材CD='" & Trim(xUpdShokuzaiCd(xIdx)) & "' AND "
		xStr = xStr & "業者食材名称='" & Trim(xUpdShokuzaiNm(xIdx)) & "' AND "
		xStr = xStr & "業者CD=" & aplngGyosyaCd & " AND "
		xStr = xStr & "企業CD=" & Trim(xUpdKigyoCd(xIdx))
		
		objConn.execute xStr
						
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
			call asErrorHTML(SQL_NG)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
		
		'**全選択ﾌﾗｸﾞの更新**
		if trim(xUpdShokuzaiCd(xIdx)) <> titleKey then
		
			xStr = "UPDATE WM_FDB商品業者食材情報 SET "
			xStr = xStr & "全企業選択ﾌﾗｸﾞ=" & Trim(xUpdAllSelect(xIdx)) & " "
			xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
			xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
			xStr = xStr & "業者食材CD='" & Trim(xUpdShokuzaiCd(xIdx)) & "' AND "
			xStr = xStr & "業者CD=" & aplngGyosyaCd 
		
			objConn.execute xStr
							
			if err<>0 then
				call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
				call asErrorHTML(SQL_NG)
				objConn.RollbackTrans 'ロールバック
				exit function
			end if
			titleKey=trim(xUpdShokuzaiCd(xIdx))
		end if
				
	next
	
	objConn.CommitTrans

	afUpdate=true
	
end function
%>

<%
function afSelectCheck()
'************************************************************************
'*  関数名　　: function afSelectCheck()
'*  版数　　　: 001
'*  機能概要　: 選択ﾌﾗｸﾞの存在ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: apintSkipFlg=true;次の処理を行なわない false;次の処理続行
'*  備考　　　: 
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim aplngKigyoCnt
Dim apstrKigyoData()
Dim xIdx
Dim xWhere
   
    afSelectCheck=false
    apintSkipFlg = false
    
    xSelShokuzaiCd = Split(Request("hidShokuzaiCd"),",")
    xSelShokuzaiNm = Split(Request("hidShokuzaiNm"),",")
    xSelectIndex = Trim(Request("hidIndex"))
    
    '関連付けのﾁｪｯｸの場合は業者食材/業者食材名称まで絞込む
	if agintUpFlg = "5" then 
	    xWhere = "AND "
		xWhere = xWhere & "業者食材CD='" & Trim(xSelShokuzaiCd(xSelectIndex)) & "' AND "
		xWhere = xWhere & "業者食材名称='" & Trim(xSelShokuzaiNm(xSelectIndex)) & "' "
	end if
							
	'**選択ﾌﾗｸﾞの存在ﾁｪｯｸ**
	xStr = "SELECT CASE WHEN 企業CD IS NOT NULL THEN 企業CD END AS 企業CD "
	xStr = xStr & "FROM WM_FDB商品業者食材情報 "
	xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
	xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
	xStr = xStr & "選択ﾌﾗｸﾞ= 1 "
	xStr = xStr & xWhere
	xStr = xStr & "UNION "
	xStr = xStr & "SELECT CASE WHEN 企業CD IS NOT NULL THEN 0 END AS 企業CD "
	xStr = xStr & "FROM WM_FDB商品業者食材情報 "
	xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
	xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
	xStr = xStr & "全企業選択ﾌﾗｸﾞ= 1 "
	xStr = xStr & xWhere
	
	select case cfMkArraySearchData(xStr,aplngKigyoCnt,apstrKigyoData,false)
	case SQL_NG
	'エラー
	    apintSkipFlg = true
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "afSelectCheck(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	    apintSkipFlg = true
		exit function
	end select
												
	if aplngKigyoCnt > 0 then
		afSelectCheck=true
		'関連付けのﾁｪｯｸの場合選択企業を格納する
		if agintUpFlg = "5" then
			for xIdx = 0 to ubound(apstrKigyoData,2)
				aplngSelectKigyoCd=aplngSelectKigyoCd & apstrKigyoData(0,xIdx) & ","
			next
			if right(aplngSelectKigyoCd,1) = "," then
				aplngSelectKigyoCd=Mid(aplngSelectKigyoCd,1,int(len(aplngSelectKigyoCd))-1)
			end if
			call asFdbWindowJavascript
		end if
	end if
	
end function
%>

<%
function afUpdateMail()
'************************************************************************
'*  関数名　　: function afUpdateMail()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: FD_ﾒｰﾙ送信ﾘｽﾄの送信ﾌﾗｸﾞ更新
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim xIdx			    '添字
Dim xUpdShokuzaiCd	    '業者食材CD
Dim xUpdShokuzaiNm	    '業者食材名称
Dim xUpdKigyoCd	        '企業CD
Dim xUpdIndex           '選択INDEX

on error resume next

	afUpdateMail=false
   
    xUpdShokuzaiCd = Split(Request("hidShokuzaiCd"),",")
    xUpdShokuzaiNm = Split(Request("hidShokuzaiNm"),",")
	xUpdKigyoCd = Split(Request("hidKigyoCd"),",")
    xUpdIndex = Split(Request("hidSelect"),",")
    
	objConn.BeginTrans
	
	for xIdx=0 to ubound(xUpdKigyoCd)
	
	    if Trim(xUpdIndex(xIdx)) = "1" then
					
			'**FD_ﾒｰﾙ送信ﾘｽﾄ送信ﾌﾗｸﾞの更新**
			xStr = "UPDATE FD_ﾒｰﾙ送信ﾘｽﾄ SET "
			xStr = xStr & "送信ﾌﾗｸﾞ= 2 ,"
			xStr = xStr & "新規ﾌﾗｸﾞ= 0 ,"
			xStr = xStr & "確認ﾕｰｻﾞID= '" & Session("LogonID") & "', "
			xStr = xStr & "確認日時='" & cfSetDatetime() & "' "
			xStr = xStr & "WHERE 業者食材CD='" & Trim(xUpdShokuzaiCd(xIdx)) & "' AND "
			xStr = xStr & "業者食材名称='" & Trim(xUpdShokuzaiNm(xIdx)) & "' AND "
			xStr = xStr & "業者CD=" & aplngGyosyaCd & " AND "
			xStr = xStr & "企業CD=" & Trim(xUpdKigyoCd(xIdx)) & " AND "
			xStr = xStr & "送信ﾌﾗｸﾞ= 1 " 
				
			objConn.execute xStr
								
			if err<>0 then
				call csOutputLogTxt(err.number, "afUpdateMail(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
				call asErrorHTML(SQL_NG)
				objConn.RollbackTrans 'ロールバック
				exit function
			end if
			
			'**WM_FDB商品業者食材情報新規食材の削除**
			xStr = "DELETE FROM WM_FDB商品業者食材情報 "
			xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
			xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
			xStr = xStr & "業者食材CD='" & Trim(xUpdShokuzaiCd(xIdx)) & "' AND "
			xStr = xStr & "業者食材名称='" & Trim(xUpdShokuzaiNm(xIdx)) & "' AND "
			xStr = xStr & "業者CD=" & aplngGyosyaCd & " AND "
			xStr = xStr & "企業CD=" & Trim(xUpdKigyoCd(xIdx)) & " AND "
			xStr = xStr & "関連依頼= 1 AND " 
			xStr = xStr & "新規ﾌﾗｸﾞ= 1 " 
				
			objConn.execute xStr			
								
			if err<>0 then
				call csOutputLogTxt(err.number, "afUpdateMail(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
				call asErrorHTML(SQL_NG)
				objConn.RollbackTrans 'ロールバック
				exit function
			end if
			
			'**WM_FDB商品業者食材情報送信ﾌﾗｸﾞの更新**
			xStr = "UPDATE WM_FDB商品業者食材情報 SET "
			xStr = xStr & "関連依頼= 0 "
			xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
			xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
			xStr = xStr & "業者食材CD='" & Trim(xUpdShokuzaiCd(xIdx)) & "' AND "
			xStr = xStr & "業者食材名称='" & Trim(xUpdShokuzaiNm(xIdx)) & "' AND "
			xStr = xStr & "業者CD=" & aplngGyosyaCd & " AND "
			xStr = xStr & "企業CD=" & Trim(xUpdKigyoCd(xIdx)) & " AND "
			xStr = xStr & "関連依頼= 1 " 
				
			objConn.execute xStr			
								
			if err<>0 then
				call csOutputLogTxt(err.number, "afUpdateMail(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
				call asErrorHTML(SQL_NG)
				objConn.RollbackTrans 'ロールバック
				exit function
			end if
			
		
		end if
	next
								
	objConn.CommitTrans

	afUpdateMail=true
	
end function
%>

<%
function afDelete()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 削除処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: FDB商品関連付けの削除
'*  更新履歴  :2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim xDelShokuzaiCd	    '業者食材CD
Dim xDelKigyoCd	        '企業CD
Dim xDelFdbFlg	        'FdbFlg
Dim xDelIndex	        '添字
on error resume next

	afDelete=false
	
    xDelShokuzaiCd = Split(Request("hidShokuzaiCd"),",")
	xDelKigyoCd = Trim(Request("hidDelKigyoCd"))
	xDelFdbFlg = Trim(Request("hidDelFdbFlg")) 
	xDelIndex = Trim(Request("hidIndex"))

	objConn.BeginTrans
					
	'**M_FDB商品関連の削除**
	xStr = "DELETE FROM M_FDB商品関連 "
	xStr = xStr & "WHERE 業者食材CD='" & Trim(xDelShokuzaiCd(xDelIndex)) & "' AND " 
	xStr = xStr & "業者CD=" & aplngGyosyaCd & " AND " 
	xStr = xStr & "企業CD=" & xDelKigyoCd & " AND "
	xStr = xStr & "FDBFLG=" & xDelFdbFlg
	
	objConn.execute xStr
						
	if err<>0 then
		call csOutputLogTxt(err.number, "afDelete(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		call csInsLog(0,xStr,0,err.number,err.Description,false)
		call asErrorHTML(SQL_NG)
		objConn.RollbackTrans 'ロールバック
		exit function
	else
		call csInsLog(0,xStr,1,err.number,err.Description,false)
	end if
	
	'**WM_FDB商品業者食材情報のFDB商品関連の更新**
	if xDelKigyoCd <> "0" then
		xStr = "UPDATE WM_FDB商品業者食材情報 SET "
		xStr = xStr & "メーカーコード=''," 
		xStr = xStr & "メーカープライベートコード=''," 
		xStr = xStr & "共通商品コード='', "
		xStr = xStr & "FDB商品名称='', "
		xStr = xStr & "FDBFLG=0 " 
		xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
		xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
		xStr = xStr & "業者食材CD='" & Trim(xDelShokuzaiCd(xDelIndex)) & "' AND "
		xStr = xStr & "業者CD=" & aplngGyosyaCd & " AND "
		xStr = xStr & "企業CD=" & xDelKigyoCd
	else
		xStr = "UPDATE WM_FDB商品業者食材情報 SET "
		xStr = xStr & "全企業メーカーコード=''," 
		xStr = xStr & "全企業メーカープライベートコード=''," 
		xStr = xStr & "全企業共通商品コード='', "
		xStr = xStr & "FDB商品名称='', "
		xStr = xStr & "全企業FDBFLG=0 "
		xStr = xStr & "WHERE SESSIONID='" & agstrSessionID & "' AND "
		xStr = xStr & "作成日時='" & agstrDateTime & "' AND "
		xStr = xStr & "業者食材CD='" & Trim(xDelShokuzaiCd(xDelIndex)) & "' AND "
		xStr = xStr & "業者CD=" & aplngGyosyaCd
	end if
	
	objConn.execute xStr
						
	if err<>0 then
		call csOutputLogTxt(err.number, "afDelete(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		call asErrorHTML(SQL_NG)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
						
	objConn.CommitTrans

	afDelete=true
	
end function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML()
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************

	'SQL文作成
	xStr = "SELECT WM_FDB商品業者食材情報.業者食材CD,WM_FDB商品業者食材情報.業者食材名称,WM_FDB商品業者食材情報.企業CD, "
	xStr = xStr & "WM_FDB商品業者食材情報.企業名称,WM_FDB商品業者食材情報.選択ﾌﾗｸﾞ,"
	xStr = xStr & "WM_FDB商品業者食材情報.メーカーコード,WM_FDB商品業者食材情報.メーカープライベートコード,WM_FDB商品業者食材情報.共通商品コード,WM_FDB商品業者食材情報.FDBFLG, "
	xStr = xStr & "関連依頼, 全企業メーカーコード,全企業メーカープライベートコード,全企業共通商品コード,"
	xStr = xStr & "全企業FDBFLG,全企業選択ﾌﾗｸﾞ,新規ﾌﾗｸﾞ, "
	xStr = xStr & "ISNULL(企業_FDB商品関連.ITFコード,0) AS 企業ITFコード, "
	xStr = xStr & "ISNULL(全企業_FDB商品関連.ITFコード,0) AS 全企業ITFコード "
	xStr = xStr & "FROM WM_FDB商品業者食材情報 "
	'ITFコード抽出
	xStr = xStr & "LEFT JOIN M_FDB商品関連 企業_FDB商品関連 "
	xStr = xStr & "ON 企業_FDB商品関連.業者CD = " & aplngGyosyaCd & " "
	xStr = xStr & "AND 企業_FDB商品関連.企業CD = WM_FDB商品業者食材情報.企業CD "
	xStr = xStr & "AND 企業_FDB商品関連.業者食材CD = WM_FDB商品業者食材情報.業者食材CD "
	xStr = xStr & "AND 企業_FDB商品関連.メーカーコード = WM_FDB商品業者食材情報.メーカーコード "
	xStr = xStr & "AND 企業_FDB商品関連.メーカープライベートコード = WM_FDB商品業者食材情報.メーカープライベートコード "
	xStr = xStr & "AND 企業_FDB商品関連.共通商品コード = WM_FDB商品業者食材情報.共通商品コード "
	'全企業のITFコード抽出
	xStr = xStr & "LEFT JOIN M_FDB商品関連 全企業_FDB商品関連 "
	xStr = xStr & "ON 全企業_FDB商品関連.業者CD = " & aplngGyosyaCd & " "
	xStr = xStr & "AND 全企業_FDB商品関連.企業CD = 0 "
	xStr = xStr & "AND 全企業_FDB商品関連.業者食材CD = WM_FDB商品業者食材情報.業者食材CD "
	xStr = xStr & "AND 全企業_FDB商品関連.メーカーコード = WM_FDB商品業者食材情報.全企業メーカーコード "
	xStr = xStr & "AND 全企業_FDB商品関連.メーカープライベートコード = WM_FDB商品業者食材情報.全企業メーカープライベートコード "
	xStr = xStr & "AND 全企業_FDB商品関連.共通商品コード = WM_FDB商品業者食材情報.全企業共通商品コード "
	
	xStr = xStr & "WHERE SESSIONID = '" & agstrSessionID & "' AND 作成日時 = '" & agstrDateTime & "' "
	
	'[表示順]
	xStr = xStr & " ORDER BY 新規ﾌﾗｸﾞ DESC,WM_FDB商品業者食材情報.業者食材CD,WM_FDB商品業者食材情報.業者食材名称,WM_FDB商品業者食材情報.企業CD"
		
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),apintHyojiKensu,apintRcdNum,aglngTotalData,agstrTblData,false)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		apintErrorpFlg = true
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		apintErrorpFlg = true
		exit sub
	case else
	end select
				
	'HTML文作成
	call asEditHTML	

end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2009/10/30 Rev 9.10.30 説明文HTMLの追加  by Seike
'*              : 2010/08/30 Rev 10.8.30 企業依頼食材(一覧ピンク行)の説明文言追加 by M.Iiduka
'*              : Rev 14. 9.12 企業公開商品の抽出条件修正 by 末永
'*              : Rev19.2.13 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) ASP画面遷移をPHP新画面へ切替 by 藤本
'*              : Rev 22.1.14  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim titleKey
'食材マスタ遷移時に必要な処理モードを指定
Const SHORI_MODE_INSERT = "10"

	'改ページボタン表示判別
	select case agblnResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
	xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	end select

'HTML作成
%>

<%if apintSkipFlg =true then %>
<body onload="frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;ajFdbWindowChk();ajSiireWindowChk();ajCrwWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();alert('1つ以上選択チェックボックスにチェックを入れてください');" onunload="ajFdbWindowChk();ajSiireWindowChk();ajCrwWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%elseif agintUpFlg ="2" then 'ﾌﾟﾚﾋﾞｭｰ画面の呼出%>
<body onload="ajSiireWindowChk();asWindowOpen();ajShokuzaiInsWindowChk();" onunload="ajFdbWindowChk();ajSiireWindowChk();ajCrwWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%elseif agintUpFlg ="3" then 'ﾀﾞｳﾝﾛｰﾄﾞ画面の呼出%>
<body onload="frmIchiran.submit();ajShokuzaiInsWindowChk();" onunload="ajFdbWindowChk();ajSiireWindowChk();ajCrwWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%elseif agintUpFlg ="5" then '関連付け画面の呼出%>
<body onload="asFdbWindowOpen();ajShokuzaiInsWindowChk();" onunload="ajFdbWindowChk();ajSiireWindowChk();ajCrwWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%else%>
<body onload="frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;ajFdbWindowChk();ajSiireWindowChk();ajCrwWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();" onunload="ajFdbWindowChk();ajSiireWindowChk();ajCrwWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%end if%>
    <center>
    <%'新規作成用%>
    <form name="frmOpenShinki" target="WindowRegistFMF030" method="post" action="../../common/to_php.asp">
        <input type="hidden" id="shoriMode" name="shoriMode" value="<% = SHORI_MODE_INSERT %>">
        <input type="hidden" id="selectedKigyoCode" name="selectedKigyoCode" value="" />
        <input type="hidden" id="defaultShokuzaiCode" name="defaultShokuzaiCode" value="" />
        <input type="hidden" id="defaultShokuzaiName" name="defaultShokuzaiName" value="" />
        <input type="hidden" name="ActionPrefix" value="food/master" />
        <input type="hidden" name="ActionTarget" value="tmf210" />
    </form>
    <%if agintUpFlg ="3" then 'ﾀﾞｳﾝﾛｰﾄﾞ画面の呼出%>
	<form action="download.asp" target="_self" method="post" name="frmIchiran" onsubmit="return false" onunload="alert();frmIchiran.submit();">
	<%else%>
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
	<%end if%>  
	<table align="center">
	<tr height="21px">
		<td nowrap align="right" width="250px"><%=xButtonBack%></td>
		<td nowrap width="260px">
		<table align="center" class="tblTitle" width="100%">
		<tr height="21px" class="tdHead font01">
		<td nowrap align="center" width="100%" border="1" >
			件数：
			<strong><% = aglngTotalData %></strong>
			件（
			<select name="selPage" style="width: 45px" onchange="MovePage(this.value,<%=ubound(agstrTblData,2)+1%>);">
			<%for xIdx=1 to (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)
				if xIdx = clng(apintRcdNum)/clng(apintHyojiKensu)+1 then
					%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
				else
					%><option value="<%=xIdx%>"><%=xIdx%></option><%
				end if
			next%></select>
			/ <% = (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu) %>ページ）
			</td></tr></table></td>
			<input type="hidden" name="hidOldKensu">
		<td nowrap align="left" width="80px"><%=xButtonNext%></td>
		<td width="80px"><table align="right"><tr><td width='50px' height='18px' class="tblList tdNewShokuzai">&nbsp;</td></tr></table></td>
		<td nowrap align="right">「企業依頼食材」：業者食材を登録してください。</td>
	</tr>
	</table>
	<table class="tblTitle" align="center">
	<tr height="25px" class="tdHead font01">
		<td nowrap width="100px" align="center">業者食材コード</td>
		<td nowrap width="250px" align="center">業者食材名称</td>
		<td nowrap width="250px" align="center">企業名称</td>
		<td nowrap width="60px" align="center">選択</td>
		<td nowrap width="100px" align="center">現関連商品情報</td>
		<td nowrap width="60px" align="center">関連</td>
		<td nowrap width="60px" align="center">依頼</td>
		<td nowrap width="60px" align="center">削除</td></tr>

<%'件数分Loop%>
<%for xIdx = 0 to ubound(agstrTblData,2)%>

    <!--タイトル行(業者食材コード+業者食材名称が異なればタイトル行の表示)-->
<%if agstrTblData(COL_SYOKUZAICD,xIdx)+agstrTblData(COL_SYOKUZAINM,xIdx)<>titleKey then%>
	<%if agstrTblData(COL_NEWFLG,xIdx)="0" then%>
	<tr height="25px" class="tblList tdCategory">
	<!--業者食材コード-->
		<td nowrap align="left">
			<% = agstrTblData(COL_SYOKUZAICD,xIdx) %>
		</td>
	<!--業者食材名称/企業名称-->
		<td nowrap align="left" colspan="2">
			<% = agstrTblData(COL_SYOKUZAINM,xIdx) %>
		</td>
	<!--選択(同一業者食材コードが存在すればdisabled制御を行う)-->
		<td nowrap align="center">
		<%if agstrTblData(COL_ALLSELECT,xIdx)="1" then %>
			<input type="checkbox" name="chkAllSelect" value="1" onclick="asjAllSetSelect(<%=cint(xIdx)%>,<%=ubound(agstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;" checked>
		<%elseif agstrTblData(COL_ALLSELECT,xIdx)="0" then %>
			<input type="checkbox" name="chkAllSelect" value="0" onclick="asjAllSetSelect(<%=cint(xIdx)%>,<%=ubound(agstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;">
		<%else%>
			<input type="checkbox" name="chkAllSelect" value="9" disabled>
		<%end if%>
		</td>
	<!--FDB商品-->	
		<td nowrap align="center">
			<input type="button" name="btnFdb" value="関連付け" style="width:70px" onclick="asFdbCall(<%=cint(xIdx)%>,<%=ubound(agstrTblData,2)%>);">
		</td>
	<!--関連-->
		<td nowrap align="center">
		<%if agstrTblData(COL_ALLMAKERCD,xIdx)<>"" then %>
			<a href="javascript:asDetWindowOpen(2,'<%=agstrTblData(COL_ALLFDBFLG,xIdx)%>','<%=aplngGyosyaCd%>','<%=agstrTblData(COL_ALLMAKERCD,xIdx)%>','<%=agstrTblData(COL_ALLMAKERPRICD,xIdx)%>','<%=agstrTblData(COL_ALLCOMITEMCD,xIdx)%>','<%=agstrTblData(COL_ZENKIGYO_ITFCD,xIdx)%>')">有</a>
		<%end if%>
		</td>
	<!--依頼-->
        <td></td>
	<!--削除-->
		<td nowrap align="center">
		<%if agstrTblData(COL_ALLMAKERCD,xIdx)<>"" then %>
			<input type="button" name="btnFdbDelete" value="削除" style="width:50px" onclick="afFdbDel(<%=xIdx%>,0,<%=agstrTblData(COL_ALLFDBFLG,xIdx)%>);">
		<%end if%>
		</td>
	</tr>
	<%else%>
	<input type="hidden" name="chkAllSelect" value="0">
	<%end if%>
<%else%>
		<input type="hidden" name="chkAllSelect" value="0">
<%end if%>
    
    <!--データ行-->
	<%if agstrTblData(COL_NEWFLG,xIdx)="0" then%>
    <tr height="25px" class="tblList">
	<!--業者食材コード/業者食材名称-->
		<td nowrap align="left" colspan="2">
			<% titleKey = agstrTblData(COL_SYOKUZAICD,xIdx) & agstrTblData(COL_SYOKUZAINM,xIdx) %>
		</td>
	<!--企業名称-->	
		<td nowrap align="left">
			<% = cfSetSpace(agstrTblData(COL_KIGYONM,xIdx)) %>
		</td>
	<!--選択-->	
		<td nowrap align="center">
		<%if agstrTblData(COL_SELECT,xIdx)="1" then %>
			<input type="checkbox" name="chkSelect" value="1" onclick="asjSetSelect(<%=cint(xIdx)%>,<%=ubound(agstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;" checked>
		<%else%>
			<input type="checkbox" name="chkSelect" value="0" onclick="asjSetSelect(<%=cint(xIdx)%>,<%=ubound(agstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;">
		<%end if%>
		</td>
	<!--FDB商品-->	
		<td></td>
	<!--FDB関連-->	
		<td nowrap align="center">
		<%if agstrTblData(COL_MAKERCD,xIdx)<>"" then %>
		    <a href="javascript:asDetWindowOpen(2,'<%=agstrTblData(COL_FDBFLG,xIdx)%>','<%=aplngGyosyaCd%>','<%=agstrTblData(COL_MAKERCD,xIdx)%>','<%=agstrTblData(COL_MAKERPRICD,xIdx)%>','<%=agstrTblData(COL_COMITEMCD,xIdx)%>','<%=agstrTblData(COL_KIGYO_ITFCD,xIdx)%>')">有</a>
		<%end if%>
		</td>
	<!--依頼-->	
		<td nowrap align="center">
		<%if agstrTblData(COL_KANRENIRAI,xIdx)="1" then %>
			有
		<%end if%>
		</td>
	<!--削除-->	
		<td nowrap align="center">
		<%if agstrTblData(COL_MAKERCD,xIdx)<>"" then %>
			<input type="button" name="btnFdbDelete" value="削除" style="width:50px" onclick="afFdbDel(<%=xIdx%>,<% =agstrTblData(COL_KIGYOCD,xIdx)%>,<%=agstrTblData(COL_FDBFLG,xIdx)%>);">
		<%end if%>
		</td>
	</tr>
	<%else%>
	<tr height="25px" class="tblList tdNewShokuzai">
	<!--業者食材コード-->
		<td nowrap align="left">
			<% = agstrTblData(COL_SYOKUZAICD,xIdx) %>
			<% titleKey = agstrTblData(COL_SYOKUZAICD,xIdx) & agstrTblData(COL_SYOKUZAINM,xIdx) %>
		</td>
	<!--業者食材名称/企業名称-->
		<td nowrap align="left">
			<% = agstrTblData(COL_SYOKUZAINM,xIdx) %>
		</td>
		<td nowrap align="left">
			<% = agstrTblData(COL_KIGYONM,xIdx) %>
		</td>
	<!--選択(同一業者食材コードが存在すればdisabled制御を行う)-->
		<td nowrap align="center">
		<%if agstrTblData(COL_SELECT,xIdx)="1" then %>
			<input type="checkbox" name="chkSelect" value="1" onclick="asjSetSelect(<%=cint(xIdx)%>,<%=ubound(agstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;" checked>
		<%else%>
			<input type="checkbox" name="chkSelect" value="0" onclick="asjSetSelect(<%=cint(xIdx)%>,<%=ubound(agstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;">
		<%end if%>
		</td>
	<!--FDB商品-->	
		<td nowrap align="center">
			<input type="button" name="btnInsSyokuzai" value="食材登録" style="width:70px" onclick="asInsSyokuzaiCall(<%=cint(xIdx)%>);">
		</td>
	<!--関連-->
		<td nowrap align="center">
		<%if agstrTblData(COL_ALLMAKERCD,xIdx)<>"" then %>
			<a href="javascript:asDetWindowOpen(2,'<%=agstrTblData(COL_ALLFDBFLG,xIdx)%>','<%=aplngGyosyaCd%>','<%=agstrTblData(COL_ALLMAKERCD,xIdx)%>','<%=agstrTblData(COL_ALLMAKERPRICD,xIdx)%>','<%=agstrTblData(COL_ALLCOMITEMCD,xIdx)%>','<%=agstrTblData(COL_KIGYO_ITFCD,xIdx)%>')">有</a>
		<%end if%>
		</td>
	<!--依頼-->
		<td nowrap align="center">
		<%if agstrTblData(COL_KANRENIRAI,xIdx)="1" then %>
			有
		<%end if%>
		</td>
	<!--削除-->
		<td nowrap align="center">
		</td>
	</tr>
	<%end if%>
	<!--隠し項目-->	
		<input type="hidden" name="hidShokuzaiCd" value="<%=agstrTblData(COL_SYOKUZAICD,xIdx)%>">
		<input type="hidden" name="hidShokuzaiNm" value="<%=agstrTblData(COL_SYOKUZAINM,xIdx)%>">
		<input type="hidden" name="hidShokuzaiKey" value="<%=agstrTblData(COL_SYOKUZAICD,xIdx)+agstrTblData(COL_SYOKUZAINM,xIdx)%>">
		<input type="hidden" name="hidKigyoCd" value="<%=agstrTblData(COL_KIGYOCD,xIdx)%>">
		<input type="hidden" name="hidFdbumu" value="<%=agstrTblData(COL_MAKERCD,xIdx)%>">
		<input type="hidden" name="hidSelect" value="<%=agstrTblData(COL_SELECT,xIdx)%>">
		<input type="hidden" name="hidAllFdbumu" value="<%=agstrTblData(COL_ALLMAKERCD,xIdx)%>">
		<input type="hidden" name="hidAllSelect" value="<%=agstrTblData(COL_ALLSELECT,xIdx)%>">
<%next%>
<%'■Rev9.10.30	add-sta■%>
<tr>
	<td colspan="8">
		<input type="checkbox" name="Setumeichk" disabled>
		<label><% = "	：	業者食材CDが同じで業者食材名称が異なる食材が存在する場合、業者食材CD単位での関連付け設定は行えません。"%></label>
	</td>
</tr>
<%'■by seike	add-end■%>
	<!--引継項目-->	
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">	
		<input type="hidden" name="hidUpFlg" value="0">
		<input type="hidden" name="selKensu" value="<%=apintHyojiKensu%>">			
		<input type="hidden" name="hidKensakuHoukou">				
		<input type="hidden" name="hidRcdNumber" value="<%=apintRcdNum%>">
		<input type="hidden" name="hidDispKensu" value="<%=ubound(agstrTblData,2)+1%>">
		<input type="hidden" name="hidUpdPhase" value="0">
		<input type="hidden" name="hidSelectKigyoCd" value="<%=aplngSelectKigyoCd%>">
		<input type="hidden" name="hidIndex">
		<input type="hidden" name="hidDelKigyoCd">
		<input type="hidden" name="hidDelFdbFlg">
        <input type="hidden" name="hidSkipFlg" value="<%=apintSkipFlg%>">
    </table>
	</form>
	</center>
	</body>
	<script language="JavaScript">
	<!--

		parent.fraCommand.afDisOffKensaku();
        
	//-->
	</script>
	</html>

<%
end sub
%>

<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pNum エラーの種類
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2014/06/24 Rev 14.6.24 食材名称変換(&⇒＆) by 樋野
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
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
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif"
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");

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
'*              : Rev 22.1.14  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    
    call cfFormatNumber
    call csGetCookie	 'クッキー取得関数の呼び出し

%>

<script language="JavaScript">
<!--

<%  call csFuncIsNumeric2
    call csFuncToHankaku
    call csFuncChkDate()   %>
    
    history.forward();

//ページボタン押下時
function MovePage(xNum)
{
var xNumber;
    frmIchiran.action='meisai.asp'
    frmIchiran.target='fraMeisai'
	xNumber=frmIchiran.hidRcdNumber.value;
	frmIchiran.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
	if(afNextUpdateMsg(1,<%=ubound(agstrTblData,2)+1%>)==false){
		frmIchiran.selPage.value=frmIchiran.hidOldKensu.value;
		frmIchiran.hidRcdNumber.value=xNumber;
		return true;
	}
	parent.fraCommand.afDisable();
}

//ページボタン押下時の更新フラグのセット
function afNextUpdateMsg(jFlg,jCnt)
{
    frmIchiran.action='meisai.asp'
    frmIchiran.target='fraMeisai'
	frmIchiran.hidKensakuHoukou.value=jFlg;
	if(frmIchiran.hidUpdPhase.value==1){
		frmIchiran.hidUpFlg.value=1;}
	//２重クリック防止
	parent.fraCommand.afDisable();
	frmIchiran.submit();
	return;
}

//仕入先入力ｳｲﾝﾄﾞｳを開く
var apSiireSubWin;
function asWindowOpen()
{
var url
var option
var xPrm

	ajSiireWindowChk();

	xPrm ="hidSessionID=" + '<%=agstrSessionID%>' + "&hidDateTime=" + '<%=agstrDateTime%>' + "&hidGyosyaCd=" + <%=aplngGyosyaCd%> 
	
	url = 'pop.asp?' + xPrm
	option = 'width=700,height=270,' 
	option = option + 'toolbar=no,menubar=no,scrollbar=no,directories=no'
	option = option + 'status=no,location=no,resizable=no'
	
	apSiireSubWin = window.open(url,'SiireWin',option)
}
	
//仕入先入力ｳｲﾝﾄﾞｳを閉じる
function ajSiireWindowChk()
{
	if (apSiireSubWin==null){
		return true;	}
	if (apSiireSubWin.closed){
		return true;
	}else{
		apSiireSubWin.close();}
}

//帳票出力ｳｲﾝﾄﾞｳを開く
var apSubWin;
function asCrwWindowOpen()
{
var url
var option
var xPrm

	xPrm ='hidSessionID=<%=agstrSessionID%>&hidDateTime=<%=agstrDateTime%>&hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime'); 
	
	url = 'crw.asp?' + xPrm
	option = 'width=1010,height=685,' 
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,directories=no'
	option = option + 'status=no,location=no,resizable=yes'
	
	apSubWin = window.open(url,'CrwWin',option)
}
	
//帳票出力ｳｲﾝﾄﾞｳを閉じる
function ajCrwWindowChk()
{
	if (apSubWin==null){
		return true;	}
	if (apSubWin.closed){
		return true;
	}else{
		apSubWin.close();}
}

var apShokuzaiInsWin;
//食材登録押下時
function asInsSyokuzaiCall(vIdx){
	
	var apWindowRegistFMF030;
	var option;
	
	ajShokuzaiInsWindowChk();
	ajFdbWindowChk();
	ajSiireWindowChk();
	ajCrwWindowChk();
	ajDetWindowChk();

	if (apWindowRegistFMF030 != null && !apWindowRegistFMF030.closed) {
		apWindowRegistFMF030.close();
	}
	apWindowRegistFMF030
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowRegistFMF030"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=no,resizable=yes,width=1250,height=550");

	frmOpenShinki.defaultShokuzaiCode.value = document.getElementsByName("hidShokuzaiCd")[vIdx].value;
	frmOpenShinki.defaultShokuzaiName.value = document.getElementsByName("hidShokuzaiNm")[vIdx].value;
	frmOpenShinki.selectedKigyoCode.value = document.getElementsByName("hidKigyoCd")[vIdx].value;
	
    <%
    '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
    '★ PHP遷移時の文字コード対応のため
    '★ 中間ページ、common/to_php.aspを経由してPHPへ遷移する
    '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
    %>
	frmOpenShinki.submit();
}

//食材登録ｳｲﾝﾄﾞｳを閉じる
function ajShokuzaiInsWindowChk()
{
	if (apShokuzaiInsWin==null){
		return true;	}
	if (apShokuzaiInsWin.closed){
		return true;
	}else{
		apShokuzaiInsWin.close();}
}

//FDB関連関数の呼出
function asFdbCall(xIdx,xRow){
    
    ajShokuzaiInsWindowChk();
    
    frmIchiran.action='meisai.asp'
    frmIchiran.target='fraMeisai'
	frmIchiran.hidUpFlg.value=5;
	frmIchiran.hidIndex.value=xIdx;
	frmIchiran.hidKensakuHoukou.value=0;
	parent.fraCommand.afDisable();
	frmIchiran.submit();
}
	
//FDB関連付ｳｲﾝﾄﾞｳを閉じる
var apFdbWin;
function ajFdbWindowChk()
{
	if (apFdbWin==null){
		return true;	}
	if (apFdbWin.closed){
		return true;
	}else{
		apFdbWin.close();}
}

//詳細画面ｳｲﾝﾄﾞｳを開く
var apDetWin;
var apDisplyFlg;
function asDetWindowOpen(xDisplyFlg,xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xITFCode)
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

	ajDetWindowChk();
	
	//表示ﾌﾗｸﾞ(apDisplyFlg)1;更新ﾓｰﾄﾞ 2;閲覧ﾓｰﾄﾞ
	xPrm ="GyosyaCd=" + xNewGyosyaCd + "&HyojiFlg=" + xDisplyFlg + "&MakerCd=" + xMakerCD + "&MakerPrvCd=" + xMakerPriCd + "&CmGoodsCd=" + xComItemCd + "&hidITFCode=" + xITFCode
	url = '../fmf020/default.asp?' + xPrm

	option = 'width=1010,height=650,' 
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

//ﾀｲﾄﾙ行選択値ｾｯﾄ(ﾃﾞｰﾀ数複数行/1行)
function asjAllSetSelect(xIdx,xRow){
	if (xRow!=0){
	    if (frmIchiran.chkAllSelect[xIdx].checked==true){
			frmIchiran.hidAllSelect[xIdx].value="1";
	    }else{
			frmIchiran.hidAllSelect[xIdx].value="0"; 
	    }
	}else{
	    if (frmIchiran.chkAllSelect.checked==true){
			frmIchiran.hidAllSelect.value="1";
	    }else{
			frmIchiran.hidAllSelect.value="0";
	    }
	}
}

//ﾃﾞｰﾀ行選択値ｾｯﾄ(ﾃﾞｰﾀ数複数行/1行)
function asjSetSelect(xIdx,xRow){
	if (xRow!=0){
		if (frmIchiran.chkSelect[xIdx].checked==true){
			frmIchiran.hidSelect[xIdx].value="1";
		}else{
			frmIchiran.hidSelect[xIdx].value="0";
		}
	}else{
		if (frmIchiran.chkSelect.checked==true){
			frmIchiran.hidSelect.value="1";
		}else{
			frmIchiran.hidSelect.value="0";
		}
	}
}

//FDB関連削除ﾎﾞﾀﾝ押下時
function afFdbDel(xIdx,xKigyoCd,xFdbFlg)
{
    if (confirm("関連付けを削除しますか？")){
        frmIchiran.action='meisai.asp'
		frmIchiran.target='fraMeisai'
		frmIchiran.hidUpFlg.value=6;
		frmIchiran.hidIndex.value=xIdx;
		frmIchiran.hidDelKigyoCd.value=xKigyoCd;
		frmIchiran.hidDelFdbFlg.value=xFdbFlg;
		frmIchiran.hidKensakuHoukou.value=0;
		parent.fraCommand.afDisable();
		frmIchiran.submit();
    }
}
//-->
</script>

<%
end sub
%>

<%
Sub asFdbWindowJavascript()
'************************************************************************
'*  関数名      : Sub asFdbWindowJavascript() 
'*  機能概要    : JavaScript関数呼び出し
'*  引数        : 
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xUserAgent
Dim xWidth
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xWidth = "1010"
    Else
        xWidth = "1050"
    End If
%>

<script language="JavaScript">
<!--
//FDB関連付ｳｲﾝﾄﾞｳを開く
function asFdbWindowOpen()
{
var url
var option
var xPrm
var xSkzNm

	ajFdbWindowChk();

	cfReplaceFunc('<%=xSelShokuzaiNm(xSelectIndex)%>');
	
    //ｳｨﾝﾄﾞｳOpen
	xPrm ="hidGyosyaCd=" + '<%=aplngGyosyaCd%>'
	     +"&hidGyosyaNm=" + '<%=Server.URLEncode(apstrGyosyaNm)%>'
	     +"&hidShokuzaiCd=" + '<%=Server.URLEncode(Trim(xSelShokuzaiCd(xSelectIndex)))%>'
	     +"&hidShokuzaiNm=" + '<%=Server.URLEncode(Trim(xSelShokuzaiNm(xSelectIndex)))%>'
	     +"&hidSelectKigyoCd=" + '<%=aplngSelectKigyoCd%>'
	     +"&hidTransFlg=0"
	
	url = 'defaultkanren.asp?' + xPrm
	
	option = 'width=<%=xWidth%>,height=685,'
	option = option + 'status=yes,location=no,resizable=yes,scrollbar=no'
	apSubWin = window.open(url,'FdbdWin',option)
	apSubWin.moveTo(0,0);
}

//変換します「&  →  ＆」
function cfReplaceFunc(txtBox) {
    var xValue
    xValue = txtBox;
    //&  →  ＆
    while (xValue.search("[&]") != -1) {
       xValue = xValue.replace("&", "＆");
    }

    txtBox.value = xValue;
    return true;
}

//-->
</script>

<%
end sub
%>
