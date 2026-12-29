USE LibraryDB;
GO

-- 1. Търсене по няколко критерия едновременно (Заглавие, Жанр, Държава на автора) + JOIN + Сортировка
DECLARE @TitleSearch VARCHAR(100) = '%';
DECLARE @GenreSearch VARCHAR(100) = 'Classic Literature';
DECLARE @CountrySearch VARCHAR(100) = '%';

SELECT b.Book_ID, b.Title, a.First_Name + ' ' + a.Last_Name AS Author, c.Country_Name, g.Genre_Name, p.Name AS Publisher, b.Publication_Year, b.Available_Copies
FROM Books b
INNER JOIN Authors a ON b.Author_ID = a.Author_ID
INNER JOIN Countries c ON a.Country_ID = c.Country_ID
INNER JOIN Genres g ON b.Genre_ID = g.Genre_ID
INNER JOIN Publishers p ON b.Publisher_ID = p.Publisher_ID
WHERE b.Title LIKE @TitleSearch 
  AND g.Genre_Name LIKE @GenreSearch 
  AND c.Country_Name LIKE @CountrySearch
ORDER BY b.Title ASC;

-- 2. Търсене в диапазон от дати (Заемания за определен период) + JOIN
DECLARE @StartDate DATE = '2026-09-01';
DECLARE @EndDate DATE = '2026-10-31';

SELECT l.Loan_ID, r.Full_Name AS Reader, b.Title AS Book, lib.First_Name + ' ' + lib.Last_Name AS Librarian, l.Loan_Date, ld.Return_Date
FROM Loans l
INNER JOIN Readers r ON l.Reader_ID = r.Reader_ID
INNER JOIN Librarians lib ON l.Librarian_ID = lib.Librarian_ID
INNER JOIN Loan_Details ld ON l.Loan_ID = ld.Loan_ID
INNER JOIN Books b ON ld.Book_ID = b.Book_ID
WHERE l.Loan_Date BETWEEN @StartDate AND @EndDate
ORDER BY l.Loan_Date DESC;

-- 3. GROUP BY + HAVING: Брой заглавия и общо налични бройки по жанрове (с филтър за минимална наличност)
DECLARE @MinCopies INT = 2;

SELECT g.Genre_Name, COUNT(b.Book_ID) AS Total_Titles, SUM(b.Available_Copies) AS Total_Copies
FROM Genres g
LEFT JOIN Books b ON g.Genre_ID = b.Genre_ID
GROUP BY g.Genre_Name
HAVING SUM(ISNULL(b.Available_Copies, 0)) >= @MinCopies
ORDER BY Total_Copies DESC;

-- 4. Вложена заявка (Subquery): Книги, които НИКОГА не са били заемани
SELECT b.Book_ID, b.Title, a.First_Name + ' ' + a.Last_Name AS Author, b.Publication_Year
FROM Books b
INNER JOIN Authors a ON b.Author_ID = a.Author_ID
WHERE b.Book_ID NOT IN (SELECT DISTINCT Book_ID FROM Loan_Details)
ORDER BY b.Publication_Year ASC;

-- 5. Вложена заявка (Subquery) със сравнение: Библиотекари със заплата над средната за библиотеката
SELECT lib.Librarian_ID, lib.First_Name + ' ' + lib.Last_Name AS Librarian, pos.Position_Name, pos.Base_Salary
FROM Librarians lib
INNER JOIN Positions pos ON lib.Position_ID = pos.Position_ID
WHERE pos.Base_Salary > (SELECT AVG(Base_Salary) FROM Positions)
ORDER BY pos.Base_Salary DESC;

-- 6. GROUP BY по регион (използва колоната Region от Countries): Брой автори и книги по континенти/региони
DECLARE @RegionFilter VARCHAR(50) = '%';

SELECT c.Region, COUNT(DISTINCT a.Author_ID) AS Authors_Count, COUNT(b.Book_ID) AS Books_Count
FROM Countries c
INNER JOIN Authors a ON c.Country_ID = a.Country_ID
LEFT JOIN Books b ON a.Author_ID = b.Author_ID
WHERE c.Region LIKE @RegionFilter
GROUP BY c.Region
ORDER BY Books_Count DESC;

-- 7. Активни заемания (Невърнати книги с Return_Date IS NULL) по име на читател
DECLARE @ReaderName VARCHAR(100) = '%';

SELECT r.Full_Name AS Reader, r.Personal_ID_Phone, b.Title AS Borrowed_Book, l.Loan_Date, DATEDIFF(DAY, l.Loan_Date, GETDATE()) AS Days_Borrowed
FROM Loan_Details ld
INNER JOIN Loans l ON ld.Loan_ID = l.Loan_ID
INNER JOIN Readers r ON l.Reader_ID = r.Reader_ID
INNER JOIN Books b ON ld.Book_ID = b.Book_ID
WHERE ld.Return_Date IS NULL 
  AND r.Full_Name LIKE @ReaderName
ORDER BY Days_Borrowed DESC;

-- 8. Най-активни читатели (GROUP BY + множествен JOIN): Класация по брой заети книги
SELECT r.Reader_ID, r.Full_Name, r.Registration_Date, COUNT(ld.Book_ID) AS Total_Books_Borrowed
FROM Readers r
INNER JOIN Loans l ON r.Reader_ID = l.Reader_ID
INNER JOIN Loan_Details ld ON l.Loan_ID = ld.Loan_ID
GROUP BY r.Reader_ID, r.Full_Name, r.Registration_Date
ORDER BY Total_Books_Borrowed DESC, r.Full_Name ASC;
GO