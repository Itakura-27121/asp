<!-- Rev12.11.6 common_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'■定数宣言

'●●検索条件●●●●●

'明細区分
Const P_CON_MEISAI_KUBUN_MITUMORI = 1	'見積一覧
Const P_CON_MEISAI_KUBUN_SHOHIN   = 2	'商品一覧
'出力単位
Const P_CON_OUTPUT_TANNI_NOTHING   = 1	'なし
Const P_CON_OUTPUT_TANNI_TANTOU    = 2	'担当者別
Const P_CON_OUTPUT_TANNI_TOKUISAKI = 3	'得意先別
Const P_CON_OUTPUT_TANNI_GYOTAI    = 4	'業態別
'出力順
Const P_CON_OUTPUT_ORDER_DATE   = 1	'提出日
Const P_CON_OUTPUT_ORDER_PRICE  = 2	'納価
Const P_CON_OUTPUT_ORDER_PROFIT = 3	'限界利益

'検索区分(コード)
Const P_CON_SEARCH_KUBUN_CODE_SINGLE  = 1	'値指定
Const P_CON_SEARCH_KUBUN_CODE_MULTI   = 2	'複数指定
Const P_CON_SEARCH_KUBUN_CODE_FORWARD = 3	'前方一致
Const P_CON_SEARCH_KUBUN_CODE_RANGE   = 4	'範囲指定
'検索区分(テキスト)
Const P_CON_SEARCH_KUBUN_TEXT_AND  = 1	'AND
Const P_CON_SEARCH_KUBUN_TEXT_OR   = 2	'OR
Const P_CON_SEARCH_KUBUN_TEXT_NONE = 3	'含まない


'●●各種定数●●●●●

'コード検索複数指定可能件数
Const P_CON_MAX_JYOKEN_MULTI = 500
'表示可能最大明細数
Const P_CON_MAX_MEISAI_COUNT = 1000
%>
