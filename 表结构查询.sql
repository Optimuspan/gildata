select distinct a.TableName,b.TableName,c.*
from INTERFACEDB.dbo.Table_Catalog a
left join INTERFACEDB.dbo.Table_Description b on a.TableName=b.TableChiName
left join INTERFACEDB..Table_NameInfo c on a.TableID=c.TableID
where a.TableName in (
    '非标违约正文表',
    '非标违约进展情况表',
    '非标违约当事人表',
    '非标违约最新情况表',
    '类型编码表',
    '中国ETF申购赎回清单',
    '中国ETF申购赎回成份',
    '中国共同基金财务指标(报告期)',
    '中国共同基金定期报告披露日期',
    '中国共同基金公允价值变动收益(报告期)',
    '中国共同基金利润表',
    '中国共同基金资产负债表',
    '中国基金公司管理层成员',
    '中国基金公司简介',
    '中国基金公司利润表',
    '中国基金公司十大股东',
    '中国基金公司现金流量表',
    '中国基金公司资产负债表'
)
order by b.TableName asc,c.ColumnNumber asc



