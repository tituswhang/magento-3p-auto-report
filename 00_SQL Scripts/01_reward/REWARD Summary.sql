SELECT 'REWARD'                                        AS data_source
     , date_format(rgls.created_at, '%Y-%m') AS month
     , rgls.reward_type                                AS item_type
     , IF(rgls.transaction_type = 'USED', 'INV', 'CM') AS invoice_type
     , COUNT(rgls.id)                                  AS count
     , SUM(rgls.amount)                           AS price
     , NULL                                            AS discount
FROM reward_general_ledger_service        rgls
     INNER JOIN reward_calculation_line   rcl ON rgls.sales_order_item_id = rcl.item_id
     INNER JOIN reward_calculation_header rch ON rcl.header_id = rch.header_id
WHERE rgls.transaction_type IN ('USED', 'REFUNDED')
  AND rgls.created_at < date_format(curdate(), '%Y-%m-%d')
GROUP BY rgls.reward_type, rgls.transaction_type, date_format(rgls.created_at, '%Y-%m')
ORDER BY month, rgls.reward_type, rgls.transaction_type DESC;