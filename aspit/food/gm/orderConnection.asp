<!-- Revision 14.10.23 orderConnection.asp -->
<%
	'データベース接続先情報(G_CON_DBCONNECTION_STANDARD:通常用接続、G_CON_DBCONNECTION_FOR_ORDER:受発注用接続)
	'旧系プログラムでサーバー二重化対応をするプログラムID一覧
	'・gmf110（仕入先マスタ）
	agintDefaultDBConnection = G_CON_DBCONNECTION_FOR_ORDER
%>
