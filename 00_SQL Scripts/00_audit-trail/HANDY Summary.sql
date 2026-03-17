SELECT 'ACCOUNTING'                                 AS data_source
     , date_format(ais.invoice_created_at, '%Y-%m') AS month
     , ais.item_type
     , ais.invoice_type
     , COUNT(ais.id)                                AS count
     , -1 * SUM(ais.price)                          AS price
     , SUM(ais.discount)                            AS discount
FROM accounting_import_service ais
WHERE ais.bill_to_code = '<BILL_TO_CODE>'  -- replace with your HANDY bill_to_code
  AND ais.invoice_created_at < date_format(curdate(), '%Y-%m-%d')
GROUP BY ais.item_type, ais.invoice_type, date_format(ais.invoice_created_at, '%Y-%m')
ORDER BY month, ais.invoice_type DESC;
