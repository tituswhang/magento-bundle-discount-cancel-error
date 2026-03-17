SELECT so.increment_id, so.created_at, soi.item_id, soi.sku, max(qty_invoiced) AS qty_invoiced, max(qty_refunded) AS qty_refunded, max(qty_canceled) AS qty_canceled, group_concat(DISTINCT soi.item_id) AS item_ids, max(sosh.created_at) AS main_created_at, group_concat(DISTINCT sosh.comment SEPARATOR ' | ') AS comments, max(sosh_sub.created_at) AS sub_created_at, group_concat(DISTINCT sosh_sub.comment SEPARATOR ' | ') AS sub_comments
FROM sales_order so
     INNER JOIN sales_order_status_history sosh ON so.entity_id = sosh.parent_id AND sosh.comment RLIKE 'Skipping Item CANCEL/REFUND due to bundle discount'
     INNER JOIN sales_order_status_history sosh_sub ON so.entity_id = sosh_sub.parent_id AND REGEXP_SUBSTR(sosh.comment, '[^][]+') = REGEXP_SUBSTR(sosh_sub.comment, '[^][]+') AND sosh_sub.comment RLIKE '.OBS" item requested for cancellation by admin|.EOS" item requested for cancellation by admin|.PM" item requested for cancellation by admin'
     INNER JOIN sales_order_item soi ON REGEXP_SUBSTR(sosh.comment, '[^][]+') = soi.item_id AND qty_invoiced > 0 AND qty_refunded = 0
WHERE so.created_at > '2025-12-01'
#   AND soi.qty_refunded = 0
#   AND so.increment_id = '1117181030'
GROUP BY so.increment_id, so.created_at, soi.item_id, soi.sku
ORDER BY so.created_at, so.increment_id;
