CREATE TABLE IF NOT EXISTS purchases (
    lastsignTrafficSource VARCHAR(255) NOT NULL,
    purchaseID BIGINT NOT NULL PRIMARY KEY,
    purchaseRevenue DECIMAL(15, 2) NOT NULL,
    purchaseDateTime DATETIME NOT NULL
);

CREATE TABLE IF NOT EXISTS products (
    productsPurchaseID BIGINT NOT NULL,
    productsID BIGINT NOT NULL,
    productsPrice DECIMAL(15, 2) NOT NULL,
    INDEX idx_products_purchase_id (productsPurchaseID),
    INDEX idx_products_product_id (productsID)
);

-- 1. Количество товарных позиций, купленных в понедельник, по источникам.
SELECT
    p.lastsignTrafficSource AS traffic_source,
    COUNT(*) AS items_count
FROM purchases AS p
JOIN products AS pr
    ON pr.productsPurchaseID = p.purchaseID
WHERE DAYOFWEEK(p.purchaseDateTime) = 2
GROUP BY p.lastsignTrafficSource
ORDER BY items_count DESC, traffic_source;

-- 2. Товары с максимальным числом покупок в каждый день.
-- Если в один день максимум разделят несколько productID, запрос вернёт их все.
WITH daily_product_counts AS (
    SELECT
        DATE(p.purchaseDateTime) AS purchase_date,
        pr.productsID,
        COUNT(*) AS purchase_count
    FROM purchases AS p
    JOIN products AS pr
        ON pr.productsPurchaseID = p.purchaseID
    GROUP BY DATE(p.purchaseDateTime), pr.productsID
),
ranked_products AS (
    SELECT
        purchase_date,
        productsID,
        RANK() OVER (
            PARTITION BY purchase_date
            ORDER BY purchase_count DESC
        ) AS product_rank
    FROM daily_product_counts
)
SELECT DISTINCT
    rp.purchase_date,
    rp.productsID AS product_id,
    pr.productsPrice AS product_price
FROM ranked_products AS rp
JOIN purchases AS p
    ON DATE(p.purchaseDateTime) = rp.purchase_date
JOIN products AS pr
    ON pr.productsPurchaseID = p.purchaseID
    AND pr.productsID = rp.productsID
WHERE rp.product_rank = 1
ORDER BY rp.purchase_date, product_id, product_price;

-- 3. Словарь уникальных сочетаний товара и цены с ценовой категорией.
SELECT DISTINCT
    pr.productsID AS product_id,
    pr.productsPrice AS product_price,
    CASE
        WHEN pr.productsPrice <= 4000 THEN 'до 4000 включительно'
        WHEN pr.productsPrice <= 7000 THEN '> 4000 и <= 7000'
        ELSE '> 7000'
    END AS price_category
FROM products AS pr
ORDER BY product_id, product_price;

-- 4. Пять товаров с самой давней последней покупкой.
-- При совпадении времени последней покупки выбирается больший.
WITH ranked_appearances AS (
    SELECT
        pr.productsID,
        pr.productsPurchaseID,
        p.purchaseDateTime,
        ROW_NUMBER() OVER (
            PARTITION BY pr.productsID
            ORDER BY p.purchaseDateTime DESC, p.purchaseID DESC
        ) AS appearance_rank
    FROM products AS pr
    JOIN purchases AS p
        ON p.purchaseID = pr.productsPurchaseID
)
SELECT
    productsID AS product_id,
    DATE(purchaseDateTime) AS last_purchase_date,
    productsPurchaseID AS purchase_id
FROM ranked_appearances
WHERE appearance_rank = 1
ORDER BY purchaseDateTime, productsID
LIMIT 5;

-- 5. Средний интервал между покупками товара 293316 по источникам, в днях.
-- Для каждого источника добавляется искусственное событие в 00:00 последнего календарного дня предыдущего месяца перед первой найденной покупкой товара.
WITH product_purchases AS (
    SELECT DISTINCT
        p.purchaseID,
        p.lastsignTrafficSource,
        p.purchaseDateTime
    FROM purchases AS p
    JOIN products AS pr
        ON pr.productsPurchaseID = p.purchaseID
    WHERE pr.productsID = 293316
),
purchase_events AS (
    SELECT
        lastsignTrafficSource,
        purchaseID,
        purchaseDateTime AS event_time,
        0 AS is_seed
    FROM product_purchases

    UNION ALL

    SELECT
        lastsignTrafficSource,
        NULL AS purchaseID,
        CAST(
            LAST_DAY(
                DATE_SUB(DATE(MIN(purchaseDateTime)), INTERVAL 1 MONTH)
            ) AS DATETIME
        ) AS event_time,
        1 AS is_seed
    FROM product_purchases
    GROUP BY lastsignTrafficSource
),
event_intervals AS (
    SELECT
        lastsignTrafficSource,
        is_seed,
        TIMESTAMPDIFF(
            SECOND,
            LAG(event_time) OVER (
                PARTITION BY lastsignTrafficSource
                ORDER BY event_time, is_seed DESC, purchaseID
            ),
            event_time
        ) AS interval_seconds
    FROM purchase_events
)
SELECT
    lastsignTrafficSource AS traffic_source,
    ROUND(AVG(interval_seconds) / 86400, 2) AS average_interval_days
FROM event_intervals
WHERE is_seed = 0
GROUP BY lastsignTrafficSource
ORDER BY traffic_source;
