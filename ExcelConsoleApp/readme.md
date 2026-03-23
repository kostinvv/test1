### Задание по SQL
Вывести тз таблицы Customers все записи где City  = London
``` sql
SELECT 
    CustomerID, 
    CustomerName, 
    ContactName, 
    Address, 
    City, 
    PostalCode, 
    Country 
FROM Customers
WHERE City = 'London';
```
Получить сумму по полю Price из таблицы Products
``` sql
SELECT SUM(Price) AS 'Сумма' FROM Products;
```
Используя таблицы Orders, OrderDetails и Products вывести номер заказа и наименование продукта
``` sql
SELECT
    Orders.OrderID,
    Products.ProductName
FROM Orders
    JOIN OrderDetails ON OrderDetails.OrderID = Orders.OrderID
    JOIN Products On OrderDetails.ProductID = Products.ProductID;
```

Код создания таблиц второго блока 
``` sql
-- Справочник товаров
CREATE TABLE Items (
    ItemNumber  INTEGER     NOT NULL PRIMARY KEY,
    Article     TEXT        NOT NULL,
    Description TEXT        NOT NULL,
    Brand       TEXT        NOT NULL
);

INSERT INTO Items (ItemNumber, Article, Description, Brand)
VALUES
    (1, 'Article_01', 'Штаны',    'Супер'),
    (2, 'Article_02', 'Кофта',    'Супер'),
    (3, 'Article_03', 'Куртка',   'Ромашка'),
    (4, 'Article_04', 'Перчатки', 'Ромашка'),
    (5, 'Article_05', 'Штаны',    'Ромашка');


-- Складские операции
CREATE TABLE Operations (
    RegisteringDate   TEXT    NOT NULL,
    ItemNumber        INTEGER NOT NULL,
    CustomerNo        TEXT    NOT NULL,
    Project           TEXT    NOT NULL,
    LocationCode      TEXT    NOT NULL,
    UnitOfMeasureCode TEXT    NOT NULL,
    Quantity          REAL    NOT NULL,
    FOREIGN KEY (ItemNumber) REFERENCES Items(ItemNumber)
);

INSERT INTO Operations (RegisteringDate, ItemNumber, CustomerNo, Project, LocationCode, UnitOfMeasureCode, Quantity)
VALUES
    ('2023-12-01', 1, 'К13530', 'TEST1', 'SLOBODA1', 'ШТ', 4),
    ('2023-10-12', 4, 'К13550', 'TEST1', 'SLOBODA2', 'ШТ', 5),
    ('2023-10-30', 3, 'К13530', 'TEST2', 'SLOBODA1', 'ШТ', 7),
    ('2023-12-02', 1, 'К13530', 'TEST2', 'SLOBODA2', 'ШТ', 8),
    ('2023-12-02', 5, 'К13530', 'TEST2', 'SLOBODA2', 'ШТ', 3),
    ('2023-12-05', 3, 'К13530', 'TEST2', 'SLOBODA2', 'ШТ', 18);
```

Получить все записи из таблицы Operations у которых Registering Date находится в промежутке между 1 октября 2023 и 31 октября 2023
``` sql
SELECT
    RegisteringDate,
    ItemNumber,
    CustomerNo,
    Project,
    LocationCode,
    UnitOfMeasureCode,
    Quantity
FROM Operations op
WHERE op.RegisteringDate BETWEEN '2023-10-01' AND '2023-10-31';
```
Используя таблицы Operations и Items вывести список операций и Article c Brand для каждого товара
``` sql 
SELECT
    op.RegisteringDate,
    op.ItemNumber,
    op.CustomerNo,
    op.Project,
    op.LocationCode,
    op.UnitOfMeasureCode,
    op.Quantity,
    i.Article,
    i.Brand
FROM Operations op
JOIN Items i ON op.ItemNumber = i.ItemNumber;
```

Используя таблицы Operations и Items найти все товары по которым не было ни одной операции
``` sql
SELECT i.ItemNumber, i.Article, i.Description, i.Brand FROM Items i
LEFT JOIN Operations op ON op.ItemNumber = i.ItemNumber
WHERE op.ItemNumber IS NULL;
```

Отсортировать строки в таблице Operations по полю Quantity по возрастанию
``` sql
SELECT
    RegisteringDate,
    ItemNumber,
    CustomerNo,
    Project,
    LocationCode,
    UnitOfMeasureCode,
    Quantity
FROM Operations op
ORDER BY Quantity ASC;
```

Получить список уникальных ItemNumber из таблицы Operations для Registering Date более 1.12.23
``` sql
SELECT RegisteringDate, ItemNumber FROM Operations
WHERE RegisteringDate >= '2023-12-01'
GROUP BY ItemNumber
HAVING COUNT(ItemNumber) = 1
```

Вывести из таблицы Operations и Items поля Article и Quantity с суммой по полю Quantity
``` sql
SELECT i.Article, SUM(op.Quantity) FROM Operations op
JOIN Items i ON op.ItemNumber = i.ItemNumber
GROUP BY i.Article;
```

### ExcelConsoleApp

Запуск консольного приложения:
``` 
dotnet run -- /path/file.xlsx
```