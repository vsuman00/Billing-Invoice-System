CREATE TABLE Users (
    UserID AUTOINCREMENT CONSTRAINT PK_Users PRIMARY KEY,
    Username TEXT(50) NOT NULL,
    UserPassword TEXT(50) NOT NULL
);

CREATE TABLE Customers (
    CustomerID AUTOINCREMENT CONSTRAINT PK_Customers PRIMARY KEY,
    CustomerName TEXT(100) NOT NULL,
    Phone TEXT(20),
    Email TEXT(100),
    Address MEMO
);

CREATE TABLE Products (
    ProductID AUTOINCREMENT CONSTRAINT PK_Products PRIMARY KEY,
    ProductName TEXT(100) NOT NULL,
    Price CURRENCY NOT NULL,
    TaxPercent DOUBLE NOT NULL,
    StockQty INTEGER NOT NULL
);

CREATE TABLE Invoices (
    InvoiceID AUTOINCREMENT CONSTRAINT PK_Invoices PRIMARY KEY,
    InvoiceNo TEXT(30) NOT NULL,
    CustomerID LONG NOT NULL,
    InvoiceDate DATETIME NOT NULL,
    SubTotal CURRENCY NOT NULL,
    TaxAmount CURRENCY NOT NULL,
    DiscountAmount CURRENCY NOT NULL,
    GrandTotal CURRENCY NOT NULL
);

CREATE TABLE InvoiceItems (
    ItemID AUTOINCREMENT CONSTRAINT PK_InvoiceItems PRIMARY KEY,
    InvoiceID LONG NOT NULL,
    ProductID LONG NOT NULL,
    Quantity INTEGER NOT NULL,
    Price CURRENCY NOT NULL,
    TaxPercent DOUBLE NOT NULL,
    LineTotal CURRENCY NOT NULL
);

CREATE INDEX IX_Customers_Name ON Customers (CustomerName);
CREATE INDEX IX_Products_Name ON Products (ProductName);
CREATE INDEX IX_Invoices_No ON Invoices (InvoiceNo);
CREATE INDEX IX_Invoices_Date ON Invoices (InvoiceDate);

INSERT INTO Users (Username, UserPassword) VALUES ('admin', 'admin123');
INSERT INTO Customers (CustomerName, Phone, Email, Address) VALUES ('Walk-in Customer', '', '', '');
INSERT INTO Products (ProductName, Price, TaxPercent, StockQty) VALUES ('Sample Product', 100, 18, 50);
