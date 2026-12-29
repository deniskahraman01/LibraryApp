using Microsoft.Data.SqlClient;
using System.Data;

namespace LibraryApp
{
    public partial class Form1 : Form
    {
        private int _selectedBookId = -1;
        private int _selectedAuthorId = -1;
        private int _selectedCountryId = -1;
        private int _selectedGenreId = -1;
        private int _selectedPublisherId = -1;
        private int _selectedReaderId = -1;
        private int _selectedLibrarianId = -1;
        private int _selectedPositionId = -1;
        private int _selectedLoanId = -1;
        private int _selectedLoanBookId = -1;
        private bool _isSelectedLoanReturned = false;

        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            // Настройка на лимитите за числовите полета
            nudYear.Minimum = 1000;
            nudYear.Maximum = DateTime.Now.Year;
            nudYear.Value = DateTime.Now.Year;

            nudCopies.Minimum = 0;
            nudCopies.Maximum = 10000;
            nudCopies.Value = 1;

            // Настройка на ComboBox-овете да не позволяват свободен текст
            cmbAuthor.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbGenre.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbPublisher.DropDownStyle = ComboBoxStyle.DropDownList;

            // Настройка на таблицата Books
            dgvBooks.ReadOnly = true;
            dgvBooks.AllowUserToAddRows = false;
            dgvBooks.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvBooks.MultiSelect = false;
            dgvBooks.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

            LoadBookComboBoxes();
            LoadBooks();

            // Настройки за таба Authors & Countries
            cmbAuthorCountry.DropDownStyle = ComboBoxStyle.DropDownList;

            ConfigureGrid(dgvAuthors);
            ConfigureGrid(dgvCountries);

            LoadCountries();
            LoadAuthors();
            // Настройки за таба Genres & Publishers
            ConfigureGrid(dgvGenres);
            ConfigureGrid(dgvPublishers);

            LoadGenres();
            LoadPublishers();

            // Настройки за таба Readers
            dtpRegistrationDate.Format = DateTimePickerFormat.Short;
            dtpRegistrationDate.Value = DateTime.Today;

            ConfigureGrid(dgvReaders);
            LoadReaders();

            // Настройки за таба Staff & Positions
            cmbLibrarianPosition.DropDownStyle = ComboBoxStyle.DropDownList;

            nudBaseSalary.DecimalPlaces = 2;
            nudBaseSalary.Minimum = 0;
            nudBaseSalary.Maximum = 100000;
            nudBaseSalary.Increment = 50;
            nudBaseSalary.Value = 1500;

            ConfigureGrid(dgvLibrarians);
            ConfigureGrid(dgvPositions);

            LoadPositions();
            LoadLibrarians();

            // Настройки за таба Loans
            cmbLoanReader.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbLoanLibrarian.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbLoanBook.DropDownStyle = ComboBoxStyle.DropDownList;

            ConfigureGrid(dgvLoans);
            LoadLoanComboBoxes();
            LoadLoans();

            // Настройки за таба Reports
            cmbReportType.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbReportParam.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbReportParam2.DropDownStyle = ComboBoxStyle.DropDownList;

            lblReportParam.AutoSize = true;
            lblReportParam2.AutoSize = true;
            lblReportParam3.AutoSize = true;

            ConfigureGrid(dgvReports);
            InitializeReportsTab();
        }

        private void LoadBookComboBoxes()
        {
            // Автори
            DataTable dtAuthors = DatabaseHelper.ExecuteQuery(
                "SELECT Author_ID, First_Name + ' ' + Last_Name AS FullName FROM Authors ORDER BY First_Name, Last_Name");
            cmbAuthor.DisplayMember = "FullName";
            cmbAuthor.ValueMember = "Author_ID";
            cmbAuthor.DataSource = dtAuthors;

            // Жанрове
            DataTable dtGenres = DatabaseHelper.ExecuteQuery(
                "SELECT Genre_ID, Genre_Name FROM Genres ORDER BY Genre_Name");
            cmbGenre.DisplayMember = "Genre_Name";
            cmbGenre.ValueMember = "Genre_ID";
            cmbGenre.DataSource = dtGenres;

            // Издателства
            DataTable dtPublishers = DatabaseHelper.ExecuteQuery(
                "SELECT Publisher_ID, Name FROM Publishers ORDER BY Name");
            cmbPublisher.DisplayMember = "Name";
            cmbPublisher.ValueMember = "Publisher_ID";
            cmbPublisher.DataSource = dtPublishers;
        }

        private void LoadBooks()
        {
            string query = @"
                SELECT 
                    b.Book_ID,
                    b.Title,
                    a.First_Name + ' ' + a.Last_Name AS Author,
                    g.Genre_Name AS Genre,
                    p.Name AS Publisher,
                    b.Publication_Year,
                    b.Available_Copies,
                    b.Author_ID,
                    b.Genre_ID,
                    b.Publisher_ID
                FROM Books b
                INNER JOIN Authors a ON b.Author_ID = a.Author_ID
                INNER JOIN Genres g ON b.Genre_ID = g.Genre_ID
                INNER JOIN Publishers p ON b.Publisher_ID = p.Publisher_ID
                ORDER BY b.Book_ID DESC";

            dgvBooks.DataSource = DatabaseHelper.ExecuteQuery(query);

            // Скриваме суровите външни ключове
            if (dgvBooks.Columns.Contains("Author_ID")) dgvBooks.Columns["Author_ID"]!.Visible = false;
            if (dgvBooks.Columns.Contains("Genre_ID")) dgvBooks.Columns["Genre_ID"]!.Visible = false;
            if (dgvBooks.Columns.Contains("Publisher_ID")) dgvBooks.Columns["Publisher_ID"]!.Visible = false;
        }

        private void ClearBookFields()
        {
            _selectedBookId = -1;
            txtTitle.Clear();
            nudYear.Value = DateTime.Now.Year;
            nudCopies.Value = 1;
            if (cmbAuthor.Items.Count > 0) cmbAuthor.SelectedIndex = 0;
            if (cmbGenre.Items.Count > 0) cmbGenre.SelectedIndex = 0;
            if (cmbPublisher.Items.Count > 0) cmbPublisher.SelectedIndex = 0;
            dgvBooks.ClearSelection();
        }

        private void dgvBooks_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvBooks.Rows[e.RowIndex];
            _selectedBookId = Convert.ToInt32(row.Cells["Book_ID"].Value);
            txtTitle.Text = row.Cells["Title"].Value?.ToString() ?? string.Empty;

            int year = Convert.ToInt32(row.Cells["Publication_Year"].Value);
            nudYear.Value = Math.Clamp(year, nudYear.Minimum, nudYear.Maximum);

            int copies = Convert.ToInt32(row.Cells["Available_Copies"].Value);
            nudCopies.Value = Math.Clamp(copies, nudCopies.Minimum, nudCopies.Maximum);

            cmbAuthor.SelectedValue = row.Cells["Author_ID"].Value;
            cmbGenre.SelectedValue = row.Cells["Genre_ID"].Value;
            cmbPublisher.SelectedValue = row.Cells["Publisher_ID"].Value;
        }

        private void btnAddBook_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtTitle.Text))
            {
                MessageBox.Show("Please enter a book title.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (cmbAuthor.SelectedValue == null || cmbGenre.SelectedValue == null || cmbPublisher.SelectedValue == null)
            {
                MessageBox.Show("Please select an author, genre, and publisher.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
                    new SqlParameter("@Title", txtTitle.Text.Trim()),
                    new SqlParameter("@Publication_Year", (int)nudYear.Value),
                    new SqlParameter("@Available_Copies", (int)nudCopies.Value),
                    new SqlParameter("@Author_ID", Convert.ToInt32(cmbAuthor.SelectedValue)),
                    new SqlParameter("@Genre_ID", Convert.ToInt32(cmbGenre.SelectedValue)),
                    new SqlParameter("@Publisher_ID", Convert.ToInt32(cmbPublisher.SelectedValue))
                };

                DatabaseHelper.ExecuteStoredProcedureNonQuery("sp_AddBook", parameters);

                LoadBooks();
                ClearBookFields();
                MessageBox.Show("Book added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdateBook_Click(object sender, EventArgs e)
        {
            if (_selectedBookId == -1)
            {
                MessageBox.Show("Please select a book from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtTitle.Text))
            {
                MessageBox.Show("Please enter a book title.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                string query = @"
                    UPDATE Books
                    SET Title = @Title,
                        Publication_Year = @Year,
                        Available_Copies = @Copies,
                        Author_ID = @AuthorID,
                        Genre_ID = @GenreID,
                        Publisher_ID = @PublisherID
                    WHERE Book_ID = @BookID";

                SqlParameter[] parameters =
                {
                    new SqlParameter("@Title", txtTitle.Text.Trim()),
                    new SqlParameter("@Year", (int)nudYear.Value),
                    new SqlParameter("@Copies", (int)nudCopies.Value),
                    new SqlParameter("@AuthorID", Convert.ToInt32(cmbAuthor.SelectedValue)),
                    new SqlParameter("@GenreID", Convert.ToInt32(cmbGenre.SelectedValue)),
                    new SqlParameter("@PublisherID", Convert.ToInt32(cmbPublisher.SelectedValue)),
                    new SqlParameter("@BookID", _selectedBookId)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                LoadBooks();
                ClearBookFields();
                MessageBox.Show("Book updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeleteBook_Click(object sender, EventArgs e)
        {
            if (_selectedBookId == -1)
            {
                MessageBox.Show("Please select a book from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete the selected book?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@BookID", _selectedBookId) };
                DatabaseHelper.ExecuteNonQuery("DELETE FROM Books WHERE Book_ID = @BookID", parameters);

                LoadBooks();
                ClearBookFields();
                MessageBox.Show("Book deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                {
                    MessageBox.Show("Cannot delete this book because it is referenced in loan records.",
                        "Delete Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                else
                {
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }


        // Общ помощен метод за настройка на таблици (ще го ползваме и за следващите табове)
        private void ConfigureGrid(DataGridView dgv)
        {
            dgv.ReadOnly = true;
            dgv.AllowUserToAddRows = false;
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.MultiSelect = false;
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        }

        // ==================== COUNTRIES ====================

        private void LoadCountries()
        {
            string query = "SELECT Country_ID, Country_Name, Region FROM Countries ORDER BY Country_Name ASC";
            DataTable dt = DatabaseHelper.ExecuteQuery(query);
            dgvCountries.DataSource = dt;

            // Използваме dt.Copy(), за да не се синхронизира изборът в таблицата с падащия списък
            DataTable dtCombo = dt.Copy();
            cmbAuthorCountry.DisplayMember = "Country_Name";
            cmbAuthorCountry.ValueMember = "Country_ID";
            cmbAuthorCountry.DataSource = dtCombo;
        }

        private void ClearCountryFields()
        {
            _selectedCountryId = -1;
            txtCountryName.Clear();
            txtRegion.Clear();
            dgvCountries.ClearSelection();
        }

        private void dgvCountries_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvCountries.Rows[e.RowIndex];
            _selectedCountryId = Convert.ToInt32(row.Cells["Country_ID"].Value);
            txtCountryName.Text = row.Cells["Country_Name"].Value?.ToString() ?? string.Empty;
            txtRegion.Text = row.Cells["Region"].Value?.ToString() ?? string.Empty;
        }

        private void btnAddCountry_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtCountryName.Text) || string.IsNullOrWhiteSpace(txtRegion.Text))
            {
                MessageBox.Show("Please enter both country name and region.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtCountryName.Text.Trim()),
            new SqlParameter("@Region", txtRegion.Text.Trim())
        };

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO Countries (Country_Name, Region) VALUES (@Name, @Region)", parameters);

                LoadCountries();
                ClearCountryFields();
                MessageBox.Show("Country added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("This country already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdateCountry_Click(object sender, EventArgs e)
        {
            if (_selectedCountryId == -1)
            {
                MessageBox.Show("Please select a country from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtCountryName.Text) || string.IsNullOrWhiteSpace(txtRegion.Text))
            {
                MessageBox.Show("Please enter both country name and region.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtCountryName.Text.Trim()),
            new SqlParameter("@Region", txtRegion.Text.Trim()),
            new SqlParameter("@ID", _selectedCountryId)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "UPDATE Countries SET Country_Name = @Name, Region = @Region WHERE Country_ID = @ID", parameters);

                LoadCountries();
                LoadAuthors(); // Обновяваме и имената на държавите в таблицата Authors
                ClearCountryFields();
                MessageBox.Show("Country updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("Another country with this name already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeleteCountry_Click(object sender, EventArgs e)
        {
            if (_selectedCountryId == -1)
            {
                MessageBox.Show("Please select a country from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete the selected country?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@ID", _selectedCountryId) };
                DatabaseHelper.ExecuteNonQuery("DELETE FROM Countries WHERE Country_ID = @ID", parameters);

                LoadCountries();
                ClearCountryFields();
                MessageBox.Show("Country deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                    MessageBox.Show("Cannot delete this country because it is assigned to one or more authors.",
                        "Delete Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnClearCountry_Click(object sender, EventArgs e)
        {
            ClearCountryFields();
        }

        // ==================== AUTHORS ====================

        private void LoadAuthors()
        {
            string query = @"
        SELECT 
            a.Author_ID,
            a.First_Name,
            a.Last_Name,
            c.Country_Name AS Country,
            a.Country_ID
        FROM Authors a
        INNER JOIN Countries c ON a.Country_ID = c.Country_ID
        ORDER BY a.Author_ID DESC";

            dgvAuthors.DataSource = DatabaseHelper.ExecuteQuery(query);

            if (dgvAuthors.Columns.Contains("Country_ID"))
                dgvAuthors.Columns["Country_ID"]!.Visible = false;
        }

        private void ClearAuthorFields()
        {
            _selectedAuthorId = -1;
            txtAuthorFirstName.Clear();
            txtAuthorLastName.Clear();
            if (cmbAuthorCountry.Items.Count > 0) cmbAuthorCountry.SelectedIndex = 0;
            dgvAuthors.ClearSelection();
        }

        private void dgvAuthors_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvAuthors.Rows[e.RowIndex];
            _selectedAuthorId = Convert.ToInt32(row.Cells["Author_ID"].Value);
            txtAuthorFirstName.Text = row.Cells["First_Name"].Value?.ToString() ?? string.Empty;
            txtAuthorLastName.Text = row.Cells["Last_Name"].Value?.ToString() ?? string.Empty;
            cmbAuthorCountry.SelectedValue = row.Cells["Country_ID"].Value;
        }

        private void btnAddAuthor_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtAuthorFirstName.Text) || string.IsNullOrWhiteSpace(txtAuthorLastName.Text))
            {
                MessageBox.Show("Please enter both first and last name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (cmbAuthorCountry.SelectedValue == null)
            {
                MessageBox.Show("Please select a country.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@FirstName", txtAuthorFirstName.Text.Trim()),
            new SqlParameter("@LastName", txtAuthorLastName.Text.Trim()),
            new SqlParameter("@CountryID", Convert.ToInt32(cmbAuthorCountry.SelectedValue))
        };

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO Authors (First_Name, Last_Name, Country_ID) VALUES (@FirstName, @LastName, @CountryID)",
                    parameters);

                LoadAuthors();
                LoadBookComboBoxes(); // Новият автор веднага се появява в таба Books
                ClearAuthorFields();
                MessageBox.Show("Author added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdateAuthor_Click(object sender, EventArgs e)
        {
            if (_selectedAuthorId == -1)
            {
                MessageBox.Show("Please select an author from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtAuthorFirstName.Text) || string.IsNullOrWhiteSpace(txtAuthorLastName.Text))
            {
                MessageBox.Show("Please enter both first and last name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (cmbAuthorCountry.SelectedValue == null)
            {
                MessageBox.Show("Please select a country.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@FirstName", txtAuthorFirstName.Text.Trim()),
            new SqlParameter("@LastName", txtAuthorLastName.Text.Trim()),
            new SqlParameter("@CountryID", Convert.ToInt32(cmbAuthorCountry.SelectedValue)),
            new SqlParameter("@ID", _selectedAuthorId)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "UPDATE Authors SET First_Name = @FirstName, Last_Name = @LastName, Country_ID = @CountryID WHERE Author_ID = @ID",
                    parameters);

                LoadAuthors();
                LoadBookComboBoxes();
                LoadBooks(); // Обновява името на автора и в таблицата Books
                ClearAuthorFields();
                MessageBox.Show("Author updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeleteAuthor_Click(object sender, EventArgs e)
        {
            if (_selectedAuthorId == -1)
            {
                MessageBox.Show("Please select an author from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete the selected author?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@ID", _selectedAuthorId) };
                DatabaseHelper.ExecuteNonQuery("DELETE FROM Authors WHERE Author_ID = @ID", parameters);

                LoadAuthors();
                LoadBookComboBoxes();
                ClearAuthorFields();
                MessageBox.Show("Author deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                    MessageBox.Show("Cannot delete this author because they have books in the database.",
                        "Delete Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnClearBook_Click(object sender, EventArgs e)
        {
            ClearBookFields();
        }
        private void btnClearAuthor_Click(object sender, EventArgs e)
        {
            ClearAuthorFields();
        }

        // ==================== GENRES ====================

        private void LoadGenres()
        {
            string query = "SELECT Genre_ID, Genre_Name, Description FROM Genres ORDER BY Genre_Name ASC";
            dgvGenres.DataSource = DatabaseHelper.ExecuteQuery(query);
        }

        private void ClearGenreFields()
        {
            _selectedGenreId = -1;
            txtGenreName.Clear();
            txtGenreDescription.Clear();
            dgvGenres.ClearSelection();
        }

        private void dgvGenres_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvGenres.Rows[e.RowIndex];
            _selectedGenreId = Convert.ToInt32(row.Cells["Genre_ID"].Value);
            txtGenreName.Text = row.Cells["Genre_Name"].Value?.ToString() ?? string.Empty;
            txtGenreDescription.Text = row.Cells["Description"].Value?.ToString() ?? string.Empty;
        }

        private void btnAddGenre_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtGenreName.Text))
            {
                MessageBox.Show("Please enter a genre name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtGenreName.Text.Trim()),
            new SqlParameter("@Description", txtGenreDescription.Text.Trim())
        };

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO Genres (Genre_Name, Description) VALUES (@Name, @Description)", parameters);

                LoadGenres();
                LoadBookComboBoxes(); // Новият жанр веднага се появява в таба Books
                ClearGenreFields();
                MessageBox.Show("Genre added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("This genre already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdateGenre_Click(object sender, EventArgs e)
        {
            if (_selectedGenreId == -1)
            {
                MessageBox.Show("Please select a genre from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtGenreName.Text))
            {
                MessageBox.Show("Please enter a genre name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtGenreName.Text.Trim()),
            new SqlParameter("@Description", txtGenreDescription.Text.Trim()),
            new SqlParameter("@ID", _selectedGenreId)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "UPDATE Genres SET Genre_Name = @Name, Description = @Description WHERE Genre_ID = @ID", parameters);

                LoadGenres();
                LoadBookComboBoxes();
                LoadBooks(); // Обновява името на жанра и в таблицата Books
                ClearGenreFields();
                MessageBox.Show("Genre updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("Another genre with this name already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeleteGenre_Click(object sender, EventArgs e)
        {
            if (_selectedGenreId == -1)
            {
                MessageBox.Show("Please select a genre from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete the selected genre?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@ID", _selectedGenreId) };
                DatabaseHelper.ExecuteNonQuery("DELETE FROM Genres WHERE Genre_ID = @ID", parameters);

                LoadGenres();
                LoadBookComboBoxes();
                ClearGenreFields();
                MessageBox.Show("Genre deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                    MessageBox.Show("Cannot delete this genre because it is assigned to one or more books.",
                        "Delete Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnClearGenre_Click(object sender, EventArgs e)
        {
            ClearGenreFields();
        }

        // ==================== PUBLISHERS ====================

        private void LoadPublishers()
        {
            string query = "SELECT Publisher_ID, Name, Address, Phone FROM Publishers ORDER BY Name ASC";
            dgvPublishers.DataSource = DatabaseHelper.ExecuteQuery(query);
        }

        private void ClearPublisherFields()
        {
            _selectedPublisherId = -1;
            txtPublisherName.Clear();
            txtPublisherAddress.Clear();
            txtPublisherPhone.Clear();
            dgvPublishers.ClearSelection();
        }

        private void dgvPublishers_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvPublishers.Rows[e.RowIndex];
            _selectedPublisherId = Convert.ToInt32(row.Cells["Publisher_ID"].Value);
            txtPublisherName.Text = row.Cells["Name"].Value?.ToString() ?? string.Empty;
            txtPublisherAddress.Text = row.Cells["Address"].Value?.ToString() ?? string.Empty;
            txtPublisherPhone.Text = row.Cells["Phone"].Value?.ToString() ?? string.Empty;
        }

        private void btnAddPublisher_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtPublisherName.Text))
            {
                MessageBox.Show("Please enter a publisher name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtPublisherName.Text.Trim()),
            new SqlParameter("@Address", txtPublisherAddress.Text.Trim()),
            new SqlParameter("@Phone", txtPublisherPhone.Text.Trim())
        };

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO Publishers (Name, Address, Phone) VALUES (@Name, @Address, @Phone)", parameters);

                LoadPublishers();
                LoadBookComboBoxes(); // Новото издателство веднага се появява в таба Books
                ClearPublisherFields();
                MessageBox.Show("Publisher added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("This publisher already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdatePublisher_Click(object sender, EventArgs e)
        {
            if (_selectedPublisherId == -1)
            {
                MessageBox.Show("Please select a publisher from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtPublisherName.Text))
            {
                MessageBox.Show("Please enter a publisher name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtPublisherName.Text.Trim()),
            new SqlParameter("@Address", txtPublisherAddress.Text.Trim()),
            new SqlParameter("@Phone", txtPublisherPhone.Text.Trim()),
            new SqlParameter("@ID", _selectedPublisherId)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "UPDATE Publishers SET Name = @Name, Address = @Address, Phone = @Phone WHERE Publisher_ID = @ID",
                    parameters);

                LoadPublishers();
                LoadBookComboBoxes();
                LoadBooks(); // Обновява името на издателството и в таблицата Books
                ClearPublisherFields();
                MessageBox.Show("Publisher updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("Another publisher with this name already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeletePublisher_Click(object sender, EventArgs e)
        {
            if (_selectedPublisherId == -1)
            {
                MessageBox.Show("Please select a publisher from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete the selected publisher?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@ID", _selectedPublisherId) };
                DatabaseHelper.ExecuteNonQuery("DELETE FROM Publishers WHERE Publisher_ID = @ID", parameters);

                LoadPublishers();
                LoadBookComboBoxes();
                ClearPublisherFields();
                MessageBox.Show("Publisher deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                    MessageBox.Show("Cannot delete this publisher because it is assigned to one or more books.",
                        "Delete Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ==================== READERS ====================

        private void LoadReaders()
        {
            string query = @"
        SELECT 
            Reader_ID,
            Full_Name,
            Personal_ID_Phone,
            Registration_Date
        FROM Readers
        ORDER BY Reader_ID DESC";

            dgvReaders.DataSource = DatabaseHelper.ExecuteQuery(query);
        }

        private void ClearReaderFields()
        {
            _selectedReaderId = -1;
            txtReaderName.Clear();
            txtReaderPhone.Clear();
            dtpRegistrationDate.Value = DateTime.Today;
            dgvReaders.ClearSelection();
        }

        private void dgvReaders_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvReaders.Rows[e.RowIndex];
            _selectedReaderId = Convert.ToInt32(row.Cells["Reader_ID"].Value);
            txtReaderName.Text = row.Cells["Full_Name"].Value?.ToString() ?? string.Empty;
            txtReaderPhone.Text = row.Cells["Personal_ID_Phone"].Value?.ToString() ?? string.Empty;

            if (row.Cells["Registration_Date"].Value != DBNull.Value && row.Cells["Registration_Date"].Value != null)
                dtpRegistrationDate.Value = Convert.ToDateTime(row.Cells["Registration_Date"].Value);
        }

        private void btnAddReader_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtReaderName.Text) || string.IsNullOrWhiteSpace(txtReaderPhone.Text))
            {
                MessageBox.Show("Please enter both full name and phone/ID.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@FullName", txtReaderName.Text.Trim()),
            new SqlParameter("@Phone", txtReaderPhone.Text.Trim()),
            new SqlParameter("@RegDate", dtpRegistrationDate.Value.Date)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO Readers (Full_Name, Personal_ID_Phone, Registration_Date) VALUES (@FullName, @Phone, @RegDate)",
                    parameters);

                LoadReaders();
                ClearReaderFields();
                MessageBox.Show("Reader added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("A reader with this phone/ID already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdateReader_Click(object sender, EventArgs e)
        {
            if (_selectedReaderId == -1)
            {
                MessageBox.Show("Please select a reader from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtReaderName.Text) || string.IsNullOrWhiteSpace(txtReaderPhone.Text))
            {
                MessageBox.Show("Please enter both full name and phone/ID.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@FullName", txtReaderName.Text.Trim()),
            new SqlParameter("@Phone", txtReaderPhone.Text.Trim()),
            new SqlParameter("@RegDate", dtpRegistrationDate.Value.Date),
            new SqlParameter("@ID", _selectedReaderId)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "UPDATE Readers SET Full_Name = @FullName, Personal_ID_Phone = @Phone, Registration_Date = @RegDate WHERE Reader_ID = @ID",
                    parameters);

                LoadReaders();
                ClearReaderFields();
                MessageBox.Show("Reader updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("Another reader with this phone/ID already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeleteReader_Click(object sender, EventArgs e)
        {
            if (_selectedReaderId == -1)
            {
                MessageBox.Show("Please select a reader from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete this reader?\n(All returned loan history for this reader will also be removed.)",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@Reader_ID", _selectedReaderId) };

                // Извикваме съхранената процедура sp_DeleteReader (блокира изтриването при невърнати книги)
                DatabaseHelper.ExecuteStoredProcedureNonQuery("sp_DeleteReader", parameters);

                LoadReaders();
                ClearReaderFields();
                MessageBox.Show("Reader deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnClearReader_Click(object sender, EventArgs e)
        {
            ClearReaderFields();
        }

        private void btnClearPublisher_Click(object sender, EventArgs e)
        {
            ClearPublisherFields();
        }

        // ==================== POSITIONS ====================

        private void LoadPositions()
        {
            string query = "SELECT Position_ID, Position_Name, Base_Salary FROM Positions ORDER BY Base_Salary ASC";
            DataTable dt = DatabaseHelper.ExecuteQuery(query);
            dgvPositions.DataSource = dt;

            if (dgvPositions.Columns.Contains("Base_Salary"))
                dgvPositions.Columns["Base_Salary"]!.DefaultCellStyle.Format = "N2";

            // dt.Copy(), за да не се мести изборът в ComboBox-а при кликване в таблицата Positions
            DataTable dtCombo = dt.Copy();
            cmbLibrarianPosition.DisplayMember = "Position_Name";
            cmbLibrarianPosition.ValueMember = "Position_ID";
            cmbLibrarianPosition.DataSource = dtCombo;
        }

        private void ClearPositionFields()
        {
            _selectedPositionId = -1;
            txtPositionName.Clear();
            nudBaseSalary.Value = 1500;
            dgvPositions.ClearSelection();
        }

        private void dgvPositions_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvPositions.Rows[e.RowIndex];
            _selectedPositionId = Convert.ToInt32(row.Cells["Position_ID"].Value);
            txtPositionName.Text = row.Cells["Position_Name"].Value?.ToString() ?? string.Empty;

            if (row.Cells["Base_Salary"].Value != DBNull.Value && row.Cells["Base_Salary"].Value != null)
            {
                decimal salary = Convert.ToDecimal(row.Cells["Base_Salary"].Value);
                nudBaseSalary.Value = Math.Clamp(salary, nudBaseSalary.Minimum, nudBaseSalary.Maximum);
            }
        }

        private void btnAddPosition_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtPositionName.Text))
            {
                MessageBox.Show("Please enter a position name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtPositionName.Text.Trim()),
            new SqlParameter("@Salary", nudBaseSalary.Value)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO Positions (Position_Name, Base_Salary) VALUES (@Name, @Salary)", parameters);

                LoadPositions();
                ClearPositionFields();
                MessageBox.Show("Position added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("This position already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdatePosition_Click(object sender, EventArgs e)
        {
            if (_selectedPositionId == -1)
            {
                MessageBox.Show("Please select a position from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtPositionName.Text))
            {
                MessageBox.Show("Please enter a position name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Name", txtPositionName.Text.Trim()),
            new SqlParameter("@Salary", nudBaseSalary.Value),
            new SqlParameter("@ID", _selectedPositionId)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "UPDATE Positions SET Position_Name = @Name, Base_Salary = @Salary WHERE Position_ID = @ID",
                    parameters);

                LoadPositions();
                LoadLibrarians(); // Обновява името на длъжността и заплатата и в таблицата Librarians
                ClearPositionFields();
                MessageBox.Show("Position updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 2627 || ex.Number == 2601)
                    MessageBox.Show("Another position with this name already exists.", "Duplicate",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeletePosition_Click(object sender, EventArgs e)
        {
            if (_selectedPositionId == -1)
            {
                MessageBox.Show("Please select a position from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete the selected position?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@ID", _selectedPositionId) };
                DatabaseHelper.ExecuteNonQuery("DELETE FROM Positions WHERE Position_ID = @ID", parameters);

                LoadPositions();
                ClearPositionFields();
                MessageBox.Show("Position deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                    MessageBox.Show("Cannot delete this position because it is assigned to one or more librarians.",
                        "Delete Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnClearPosition_Click(object sender, EventArgs e)
        {
            ClearPositionFields();
        }

        // ==================== LIBRARIANS ====================

        private void LoadLibrarians()
        {
            string query = @"
        SELECT 
            l.Librarian_ID,
            l.First_Name,
            l.Last_Name,
            p.Position_Name AS Position,
            p.Base_Salary AS Salary,
            l.Position_ID
        FROM Librarians l
        INNER JOIN Positions p ON l.Position_ID = p.Position_ID
        ORDER BY l.Librarian_ID DESC";

            dgvLibrarians.DataSource = DatabaseHelper.ExecuteQuery(query);

            if (dgvLibrarians.Columns.Contains("Salary"))
                dgvLibrarians.Columns["Salary"]!.DefaultCellStyle.Format = "N2";

            if (dgvLibrarians.Columns.Contains("Position_ID"))
                dgvLibrarians.Columns["Position_ID"]!.Visible = false;
        }

        private void ClearLibrarianFields()
        {
            _selectedLibrarianId = -1;
            txtLibrarianFirstName.Clear();
            txtLibrarianLastName.Clear();
            if (cmbLibrarianPosition.Items.Count > 0) cmbLibrarianPosition.SelectedIndex = 0;
            dgvLibrarians.ClearSelection();
        }

        private void dgvLibrarians_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvLibrarians.Rows[e.RowIndex];
            _selectedLibrarianId = Convert.ToInt32(row.Cells["Librarian_ID"].Value);
            txtLibrarianFirstName.Text = row.Cells["First_Name"].Value?.ToString() ?? string.Empty;
            txtLibrarianLastName.Text = row.Cells["Last_Name"].Value?.ToString() ?? string.Empty;
            cmbLibrarianPosition.SelectedValue = row.Cells["Position_ID"].Value;
        }

        private void btnAddLibrarian_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtLibrarianFirstName.Text) || string.IsNullOrWhiteSpace(txtLibrarianLastName.Text))
            {
                MessageBox.Show("Please enter both first and last name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (cmbLibrarianPosition.SelectedValue == null)
            {
                MessageBox.Show("Please select a position.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@FirstName", txtLibrarianFirstName.Text.Trim()),
            new SqlParameter("@LastName", txtLibrarianLastName.Text.Trim()),
            new SqlParameter("@PositionID", Convert.ToInt32(cmbLibrarianPosition.SelectedValue))
        };

                DatabaseHelper.ExecuteNonQuery(
                    "INSERT INTO Librarians (First_Name, Last_Name, Position_ID) VALUES (@FirstName, @LastName, @PositionID)",
                    parameters);

                LoadLibrarians();
                ClearLibrarianFields();
                MessageBox.Show("Librarian added successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnUpdateLibrarian_Click(object sender, EventArgs e)
        {
            if (_selectedLibrarianId == -1)
            {
                MessageBox.Show("Please select a librarian from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtLibrarianFirstName.Text) || string.IsNullOrWhiteSpace(txtLibrarianLastName.Text))
            {
                MessageBox.Show("Please enter both first and last name.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (cmbLibrarianPosition.SelectedValue == null)
            {
                MessageBox.Show("Please select a position.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@FirstName", txtLibrarianFirstName.Text.Trim()),
            new SqlParameter("@LastName", txtLibrarianLastName.Text.Trim()),
            new SqlParameter("@PositionID", Convert.ToInt32(cmbLibrarianPosition.SelectedValue)),
            new SqlParameter("@ID", _selectedLibrarianId)
        };

                DatabaseHelper.ExecuteNonQuery(
                    "UPDATE Librarians SET First_Name = @FirstName, Last_Name = @LastName, Position_ID = @PositionID WHERE Librarian_ID = @ID",
                    parameters);

                LoadLibrarians();
                ClearLibrarianFields();
                MessageBox.Show("Librarian updated successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDeleteLibrarian_Click(object sender, EventArgs e)
        {
            if (_selectedLibrarianId == -1)
            {
                MessageBox.Show("Please select a librarian from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to delete the selected librarian?",
                "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                SqlParameter[] parameters = { new SqlParameter("@ID", _selectedLibrarianId) };
                DatabaseHelper.ExecuteNonQuery("DELETE FROM Librarians WHERE Librarian_ID = @ID", parameters);

                LoadLibrarians();
                ClearLibrarianFields();
                MessageBox.Show("Librarian deleted successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                    MessageBox.Show("Cannot delete this librarian because they have issued loan records.",
                        "Delete Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnClearLibrarian_Click(object sender, EventArgs e)
        {
            ClearLibrarianFields();
        }

        // ==================== LOANS ====================

        private void LoadLoanComboBoxes()
        {
            // Читатели
            DataTable dtReaders = DatabaseHelper.ExecuteQuery(
                "SELECT Reader_ID, Full_Name FROM Readers ORDER BY Full_Name ASC");
            cmbLoanReader.DisplayMember = "Full_Name";
            cmbLoanReader.ValueMember = "Reader_ID";
            cmbLoanReader.DataSource = dtReaders;

            // Библиотекари
            DataTable dtLibrarians = DatabaseHelper.ExecuteQuery(
                "SELECT Librarian_ID, First_Name + ' ' + Last_Name AS FullName FROM Librarians ORDER BY First_Name, Last_Name");
            cmbLoanLibrarian.DisplayMember = "FullName";
            cmbLoanLibrarian.ValueMember = "Librarian_ID";
            cmbLoanLibrarian.DataSource = dtLibrarians;

            // Книги (с текущите налични бройки в името за по-лесна проверка)
            DataTable dtBooks = DatabaseHelper.ExecuteQuery(
                "SELECT Book_ID, Title + ' (Copies: ' + CAST(Available_Copies AS VARCHAR(10)) + ')' AS DisplayText FROM Books ORDER BY Title ASC");
            cmbLoanBook.DisplayMember = "DisplayText";
            cmbLoanBook.ValueMember = "Book_ID";
            cmbLoanBook.DataSource = dtBooks;
        }

        private void LoadLoans()
        {
            string whereClause = chkActiveLoansOnly.Checked
                ? "WHERE ld.Return_Date IS NULL"
                : string.Empty;

            string query = $@"
        SELECT 
            l.Loan_ID,
            ld.Book_ID,
            r.Full_Name AS Reader,
            b.Title AS Book,
            lib.First_Name + ' ' + lib.Last_Name AS Librarian,
            l.Loan_Date,
            ld.Return_Date,
            CASE WHEN ld.Return_Date IS NULL THEN 'Borrowed' ELSE 'Returned' END AS Status
        FROM Loan_Details ld
        INNER JOIN Loans l ON ld.Loan_ID = l.Loan_ID
        INNER JOIN Readers r ON l.Reader_ID = r.Reader_ID
        INNER JOIN Librarians lib ON l.Librarian_ID = lib.Librarian_ID
        INNER JOIN Books b ON ld.Book_ID = b.Book_ID
        {whereClause}
        ORDER BY l.Loan_Date DESC, l.Loan_ID DESC";

            dgvLoans.DataSource = DatabaseHelper.ExecuteQuery(query);

            if (dgvLoans.Columns.Contains("Book_ID"))
                dgvLoans.Columns["Book_ID"]!.Visible = false;

            ResetLoanSelection();
        }

        private void ResetLoanSelection()
        {
            _selectedLoanId = -1;
            _selectedLoanBookId = -1;
            _isSelectedLoanReturned = false;
            dgvLoans.ClearSelection();
        }

        private void dgvLoans_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            DataGridViewRow row = dgvLoans.Rows[e.RowIndex];
            _selectedLoanId = Convert.ToInt32(row.Cells["Loan_ID"].Value);
            _selectedLoanBookId = Convert.ToInt32(row.Cells["Book_ID"].Value);
            _isSelectedLoanReturned = row.Cells["Return_Date"].Value != DBNull.Value && row.Cells["Return_Date"].Value != null;
        }

        private void btnBorrowBook_Click(object sender, EventArgs e)
        {
            if (cmbLoanReader.SelectedValue == null || cmbLoanLibrarian.SelectedValue == null || cmbLoanBook.SelectedValue == null)
            {
                MessageBox.Show("Please select a reader, librarian, and book.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                SqlParameter[] parameters =
                {
            new SqlParameter("@Reader_ID", Convert.ToInt32(cmbLoanReader.SelectedValue)),
            new SqlParameter("@Librarian_ID", Convert.ToInt32(cmbLoanLibrarian.SelectedValue)),
            new SqlParameter("@Book_ID", Convert.ToInt32(cmbLoanBook.SelectedValue))
        };

                // Извиква транзакцията sp_BorrowBookTransaction (Loans + Loan_Details + Books)
                DatabaseHelper.ExecuteStoredProcedureNonQuery("sp_BorrowBookTransaction", parameters);

                LoadLoans();
                LoadLoanComboBoxes();
                LoadBooks(); // Обновява наличните бройки и в таба Books

                MessageBox.Show("Book borrowed successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnReturnBook_Click(object sender, EventArgs e)
        {
            if (_selectedLoanId == -1 || _selectedLoanBookId == -1)
            {
                MessageBox.Show("Please select a loan record from the table first.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (_isSelectedLoanReturned)
            {
                MessageBox.Show("This book has already been returned.", "Information",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DialogResult confirm = MessageBox.Show(
                "Mark the selected book as returned and restore 1 available copy?",
                "Confirm Return", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            try
            {
                string query = @"
            BEGIN TRY
                BEGIN TRANSACTION;

                UPDATE Loan_Details
                SET Return_Date = CAST(GETDATE() AS DATE)
                WHERE Loan_ID = @LoanID AND Book_ID = @BookID AND Return_Date IS NULL;

                IF @@ROWCOUNT = 0
                BEGIN
                    RAISERROR('This book is already returned or the loan record was not found.', 16, 1);
                END

                UPDATE Books
                SET Available_Copies = Available_Copies + 1
                WHERE Book_ID = @BookID;

                COMMIT TRANSACTION;
            END TRY
            BEGIN CATCH
                IF @@TRANCOUNT > 0
                    ROLLBACK TRANSACTION;

                DECLARE @ErrMsg NVARCHAR(4000) = ERROR_MESSAGE();
                RAISERROR(@ErrMsg, 16, 1);
            END CATCH";

                SqlParameter[] parameters =
                {
            new SqlParameter("@LoanID", _selectedLoanId),
            new SqlParameter("@BookID", _selectedLoanBookId)
        };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                LoadLoans();
                LoadLoanComboBoxes();
                LoadBooks(); // Обновява наличните бройки и в таба Books

                MessageBox.Show("Book returned successfully!", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void chkActiveLoansOnly_CheckedChanged(object sender, EventArgs e)
        {
            LoadLoans();
        }

        private void btnRefreshLoans_Click(object sender, EventArgs e)
        {
            LoadLoanComboBoxes();
            LoadLoans();
        }

        // ==================== REPORTS ====================

        private void InitializeReportsTab()
        {
            cmbReportType.Items.Clear();
            cmbReportType.Items.AddRange(new object[]
            {
        "1. Full Book Catalog (Multi-Criteria Search)",
        "2. Currently Borrowed (Unreturned) Books",
        "3. Books by Year Range (BETWEEN)",
        "4. Books & Total Copies by Genre (GROUP BY)",
        "5. Reader Activity & Unreturned Count",
        "6. Authors by Country & Min Books (HAVING)",
        "7. Librarian Workload & Salaries",
        "8. Never Borrowed Books (NOT EXISTS)",
        "SP 1: Publisher Statistics (sp_PublisherStats)",
        "SP 2: Search Books by Author (sp_SearchBooksByAuthor)"
            });

            cmbReportType.SelectedIndex = 0;
            UpdateReportParametersUI();
        }

        private void BindFilterCombo(ComboBox cmb, string query, string valueCol, string displayCol, string allText)
        {
            DataTable dt = DatabaseHelper.ExecuteQuery(query);
            DataRow allRow = dt.NewRow();
            allRow[valueCol] = 0;
            allRow[displayCol] = allText;
            dt.Rows.InsertAt(allRow, 0);

            cmb.DataSource = null;
            cmb.DisplayMember = displayCol;
            cmb.ValueMember = valueCol;
            cmb.DataSource = dt;
            cmb.SelectedIndex = 0;
        }

        private static int GetSelectedId(ComboBox cmb)
        {
            if (cmb.SelectedValue == null || cmb.SelectedValue == DBNull.Value) return 0;
            return int.TryParse(cmb.SelectedValue.ToString(), out int id) ? id : 0;
        }

        private static void SetNumericRange(NumericUpDown nud, decimal min, decimal max, decimal value, int decimalPlaces = 0)
        {
            nud.DecimalPlaces = decimalPlaces;
            nud.Minimum = Math.Min(min, nud.Value);
            nud.Maximum = Math.Max(max, nud.Value);
            nud.Value = Math.Clamp(value, min, max);
            nud.Minimum = min;
            nud.Maximum = max;
        }

        private static int PlacePair(Label lbl, string text, Control input, int startX, int baseY, int inputWidth)
        {
            lbl.Text = text;
            lbl.Location = new Point(startX, baseY);
            lbl.Visible = true;

            input.Width = inputWidth;
            input.Location = new Point(lbl.Right + 8, baseY - 3);
            input.Visible = true;

            return input.Right + 16;
        }

        private void UpdateReportParametersUI()
        {
            // Скриваме всички динамични контроли и чистим стария текст
            lblReportParam.Visible = false;
            lblReportParam2.Visible = false;
            lblReportParam3.Visible = false;
            txtReportParam.Visible = false;
            cmbReportParam.Visible = false;
            cmbReportParam2.Visible = false;
            nudReportYear.Visible = false;
            nudReportYearTo.Visible = false;
            txtReportParam.Clear();

            int x = lblReportParam.Left;
            int y = lblReportParam.Top;

            switch (cmbReportType.SelectedIndex)
            {
                case 0: // Справка 1: Множествено търсене (Title + Genre + Author)
                    BindFilterCombo(cmbReportParam,
                        "SELECT Genre_ID, Genre_Name FROM Genres ORDER BY Genre_Name ASC",
                        "Genre_ID", "Genre_Name", "<All Genres>");
                    BindFilterCombo(cmbReportParam2,
                        "SELECT Author_ID, First_Name + ' ' + Last_Name AS FullName FROM Authors ORDER BY First_Name, Last_Name",
                        "Author_ID", "FullName", "<All Authors>");

                    x = PlacePair(lblReportParam, "Title:", txtReportParam, x, y, 150);
                    x = PlacePair(lblReportParam2, "Genre:", cmbReportParam, x, y, 160);
                    PlacePair(lblReportParam3, "Author:", cmbReportParam2, x, y, 170);
                    break;

                case 1: // Справка 2: Невърнати книги (Reader + Min Days)
                    SetNumericRange(nudReportYear, 0, 10000, 0);

                    x = PlacePair(lblReportParam, "Reader:", txtReportParam, x, y, 170);
                    PlacePair(lblReportParam2, "Min Days:", nudReportYear, x, y, 90);
                    break;

                case 2: // Справка 3: Диапазон от години (BETWEEN)
                    int currentYear = DateTime.Now.Year;
                    SetNumericRange(nudReportYear, 1000, currentYear, 1950);
                    SetNumericRange(nudReportYearTo, 1000, currentYear, currentYear);

                    x = PlacePair(lblReportParam, "From Year:", nudReportYear, x, y, 95);
                    PlacePair(lblReportParam2, "To Year:", nudReportYearTo, x, y, 95);
                    break;

                case 3: // Справка 4: По жанр (Genre name + Min titles)
                    SetNumericRange(nudReportYear, 0, 1000, 0);

                    x = PlacePair(lblReportParam, "Genre:", txtReportParam, x, y, 160);
                    PlacePair(lblReportParam2, "Min Titles:", nudReportYear, x, y, 85);
                    break;

                case 4: // Справка 5: Активност на читатели (Reader + Min borrowed)
                    SetNumericRange(nudReportYear, 0, 1000, 0);

                    x = PlacePair(lblReportParam, "Reader:", txtReportParam, x, y, 170);
                    PlacePair(lblReportParam2, "Min Borrowed:", nudReportYear, x, y, 85);
                    break;

                case 5: // Справка 6: Автори с HAVING (Country + Min books)
                    BindFilterCombo(cmbReportParam,
                        "SELECT Country_ID, Country_Name FROM Countries ORDER BY Country_Name ASC",
                        "Country_ID", "Country_Name", "<All Countries>");
                    SetNumericRange(nudReportYear, 0, 1000, 2);

                    x = PlacePair(lblReportParam, "Country:", cmbReportParam, x, y, 170);
                    PlacePair(lblReportParam2, "Min Books:", nudReportYear, x, y, 85);
                    break;

                case 6: // Справка 7: Натовареност на библиотекари (Position + Min salary)
                    BindFilterCombo(cmbReportParam,
                        "SELECT Position_ID, Position_Name FROM Positions ORDER BY Position_Name ASC",
                        "Position_ID", "Position_Name", "<All Positions>");
                    SetNumericRange(nudReportYear, 0, 100000, 0, decimalPlaces: 2);
                    nudReportYear.Increment = 100;

                    x = PlacePair(lblReportParam, "Position:", cmbReportParam, x, y, 170);
                    PlacePair(lblReportParam2, "Min Salary:", nudReportYear, x, y, 110);
                    break;

                case 7: // Справка 8: Никога незаемани книги (NOT EXISTS + Title + Publisher)
                    BindFilterCombo(cmbReportParam,
                        "SELECT Publisher_ID, Name FROM Publishers ORDER BY Name ASC",
                        "Publisher_ID", "Name", "<All Publishers>");

                    x = PlacePair(lblReportParam, "Title:", txtReportParam, x, y, 160);
                    PlacePair(lblReportParam2, "Publisher:", cmbReportParam, x, y, 190);
                    break;

                case 8: // SP 1: sp_PublisherStats (@MinBooksCount)
                    SetNumericRange(nudReportYear, 0, 1000, 1);
                    nudReportYear.Increment = 1;

                    PlacePair(lblReportParam, "Min Books Count:", nudReportYear, x, y, 95);
                    break;

                case 9: // SP 2: sp_SearchBooksByAuthor (@AuthorLastName, @TotalFound OUTPUT)
                    PlacePair(lblReportParam, "Author Last Name:", txtReportParam, x, y, 190);
                    break;
            }
        }

        private void cmbReportType_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateReportParametersUI();
        }

        private void btnRunReport_Click(object sender, EventArgs e)
        {
            if (cmbReportType.SelectedIndex < 0) return;

            try
            {
                DataTable result = new DataTable();
                string? customInfo = null;

                switch (cmbReportType.SelectedIndex)
                {
                    case 0: // 1. Full Book Catalog (множествено търсене)
                        SqlParameter[] catalogParams =
                        {
                    new SqlParameter("@Title", txtReportParam.Text.Trim()),
                    new SqlParameter("@GenreID", GetSelectedId(cmbReportParam)),
                    new SqlParameter("@AuthorID", GetSelectedId(cmbReportParam2))
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        b.Book_ID,
                        b.Title,
                        a.First_Name + ' ' + a.Last_Name AS Author,
                        c.Country_Name AS Author_Country,
                        g.Genre_Name AS Genre,
                        p.Name AS Publisher,
                        b.Publication_Year,
                        b.Available_Copies
                    FROM Books b
                    INNER JOIN Authors a ON b.Author_ID = a.Author_ID
                    INNER JOIN Countries c ON a.Country_ID = c.Country_ID
                    INNER JOIN Genres g ON b.Genre_ID = g.Genre_ID
                    INNER JOIN Publishers p ON b.Publisher_ID = p.Publisher_ID
                    WHERE (@Title = '' OR b.Title LIKE '%' + @Title + '%')
                      AND (@GenreID = 0 OR b.Genre_ID = @GenreID)
                      AND (@AuthorID = 0 OR b.Author_ID = @AuthorID)
                    ORDER BY b.Title ASC", catalogParams);
                        break;

                    case 1: // 2. Currently Borrowed (Unreturned) Books
                        SqlParameter[] activeParams =
                        {
                    new SqlParameter("@Reader", txtReportParam.Text.Trim()),
                    new SqlParameter("@MinDays", (int)nudReportYear.Value)
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        l.Loan_ID,
                        r.Full_Name AS Reader,
                        r.Personal_ID_Phone AS Contact,
                        b.Title AS Book,
                        lib.First_Name + ' ' + lib.Last_Name AS Librarian,
                        l.Loan_Date,
                        DATEDIFF(DAY, l.Loan_Date, GETDATE()) AS Days_Borrowed
                    FROM Loan_Details ld
                    INNER JOIN Loans l ON ld.Loan_ID = l.Loan_ID
                    INNER JOIN Readers r ON l.Reader_ID = r.Reader_ID
                    INNER JOIN Books b ON ld.Book_ID = b.Book_ID
                    INNER JOIN Librarians lib ON l.Librarian_ID = lib.Librarian_ID
                    WHERE ld.Return_Date IS NULL
                      AND (@Reader = '' OR r.Full_Name LIKE '%' + @Reader + '%')
                      AND DATEDIFF(DAY, l.Loan_Date, GETDATE()) >= @MinDays
                    ORDER BY l.Loan_Date ASC", activeParams);
                        break;

                    case 2: // 3. Books by Year Range (BETWEEN)
                        int yearFrom = (int)nudReportYear.Value;
                        int yearTo = (int)nudReportYearTo.Value;
                        if (yearFrom > yearTo)
                        {
                            MessageBox.Show("'From Year' cannot be greater than 'To Year'.", "Validation",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }

                        SqlParameter[] yearParams =
                        {
                    new SqlParameter("@YearFrom", yearFrom),
                    new SqlParameter("@YearTo", yearTo)
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        b.Book_ID,
                        b.Title,
                        a.First_Name + ' ' + a.Last_Name AS Author,
                        g.Genre_Name AS Genre,
                        p.Name AS Publisher,
                        b.Publication_Year,
                        b.Available_Copies
                    FROM Books b
                    INNER JOIN Authors a ON b.Author_ID = a.Author_ID
                    INNER JOIN Genres g ON b.Genre_ID = g.Genre_ID
                    INNER JOIN Publishers p ON b.Publisher_ID = p.Publisher_ID
                    WHERE b.Publication_Year BETWEEN @YearFrom AND @YearTo
                    ORDER BY b.Publication_Year DESC, b.Title ASC", yearParams);
                        break;

                    case 3: // 4. Books & Total Copies by Genre (GROUP BY)
                        SqlParameter[] genreParams =
                        {
                    new SqlParameter("@GenreName", txtReportParam.Text.Trim()),
                    new SqlParameter("@MinTitles", (int)nudReportYear.Value)
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        g.Genre_Name AS Genre,
                        COUNT(b.Book_ID) AS Book_Titles,
                        ISNULL(SUM(b.Available_Copies), 0) AS Total_Copies
                    FROM Genres g
                    LEFT JOIN Books b ON g.Genre_ID = b.Genre_ID
                    WHERE (@GenreName = '' OR g.Genre_Name LIKE '%' + @GenreName + '%')
                    GROUP BY g.Genre_ID, g.Genre_Name
                    HAVING COUNT(b.Book_ID) >= @MinTitles
                    ORDER BY Book_Titles DESC, g.Genre_Name ASC", genreParams);
                        break;

                    case 4: // 5. Reader Activity (GROUP BY + CASE WHEN)
                        SqlParameter[] readerParams =
                        {
                    new SqlParameter("@ReaderName", txtReportParam.Text.Trim()),
                    new SqlParameter("@MinBorrowed", (int)nudReportYear.Value)
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        r.Reader_ID,
                        r.Full_Name AS Reader,
                        COUNT(ld.Book_ID) AS Total_Books_Borrowed,
                        SUM(CASE WHEN ld.Book_ID IS NOT NULL AND ld.Return_Date IS NULL THEN 1 ELSE 0 END) AS Currently_Borrowed,
                        MAX(l.Loan_Date) AS Last_Loan_Date
                    FROM Readers r
                    LEFT JOIN Loans l ON r.Reader_ID = l.Reader_ID
                    LEFT JOIN Loan_Details ld ON l.Loan_ID = ld.Loan_ID
                    WHERE (@ReaderName = '' OR r.Full_Name LIKE '%' + @ReaderName + '%')
                    GROUP BY r.Reader_ID, r.Full_Name
                    HAVING COUNT(ld.Book_ID) >= @MinBorrowed
                    ORDER BY Total_Books_Borrowed DESC, r.Full_Name ASC", readerParams);
                        break;

                    case 5: // 6. Authors by Country & Min Books (HAVING)
                        SqlParameter[] authGroupParams =
                        {
                    new SqlParameter("@CountryID", GetSelectedId(cmbReportParam)),
                    new SqlParameter("@MinBooks", (int)nudReportYear.Value)
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        a.First_Name + ' ' + a.Last_Name AS Author,
                        c.Country_Name AS Country,
                        COUNT(b.Book_ID) AS Books_Count,
                        ISNULL(SUM(b.Available_Copies), 0) AS Total_Copies
                    FROM Authors a
                    INNER JOIN Countries c ON a.Country_ID = c.Country_ID
                    LEFT JOIN Books b ON a.Author_ID = b.Author_ID
                    WHERE (@CountryID = 0 OR a.Country_ID = @CountryID)
                    GROUP BY a.Author_ID, a.First_Name, a.Last_Name, c.Country_Name
                    HAVING COUNT(b.Book_ID) >= @MinBooks
                    ORDER BY Books_Count DESC, Author ASC", authGroupParams);
                        break;

                    case 6: // 7. Librarian Workload & Salaries
                        SqlParameter[] libParams =
                        {
                    new SqlParameter("@PositionID", GetSelectedId(cmbReportParam)),
                    new SqlParameter("@MinSalary", nudReportYear.Value)
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        lib.First_Name + ' ' + lib.Last_Name AS Librarian,
                        p.Position_Name AS Position,
                        p.Base_Salary AS Salary,
                        COUNT(DISTINCT l.Loan_ID) AS Total_Loans_Issued,
                        COUNT(ld.Book_ID) AS Total_Books_Handed_Out
                    FROM Librarians lib
                    INNER JOIN Positions p ON lib.Position_ID = p.Position_ID
                    LEFT JOIN Loans l ON lib.Librarian_ID = l.Librarian_ID
                    LEFT JOIN Loan_Details ld ON l.Loan_ID = ld.Loan_ID
                    WHERE (@PositionID = 0 OR lib.Position_ID = @PositionID)
                      AND p.Base_Salary >= @MinSalary
                    GROUP BY lib.Librarian_ID, lib.First_Name, lib.Last_Name, p.Position_Name, p.Base_Salary
                    ORDER BY Total_Loans_Issued DESC, lib.First_Name ASC", libParams);
                        break;

                    case 7: // 8. Never Borrowed Books (NOT EXISTS)
                        SqlParameter[] neverParams =
                        {
                    new SqlParameter("@Title", txtReportParam.Text.Trim()),
                    new SqlParameter("@PublisherID", GetSelectedId(cmbReportParam))
                };
                        result = DatabaseHelper.ExecuteQuery(@"
                    SELECT 
                        b.Book_ID,
                        b.Title,
                        a.First_Name + ' ' + a.Last_Name AS Author,
                        p.Name AS Publisher,
                        b.Publication_Year,
                        b.Available_Copies
                    FROM Books b
                    INNER JOIN Authors a ON b.Author_ID = a.Author_ID
                    INNER JOIN Publishers p ON b.Publisher_ID = p.Publisher_ID
                    WHERE NOT EXISTS (
                        SELECT 1
                        FROM Loan_Details ld
                        WHERE ld.Book_ID = b.Book_ID
                    )
                      AND (@Title = '' OR b.Title LIKE '%' + @Title + '%')
                      AND (@PublisherID = 0 OR b.Publisher_ID = @PublisherID)
                    ORDER BY b.Title ASC", neverParams);
                        break;

                    case 8: // SP 1: sp_PublisherStats (@MinBooksCount)
                        SqlParameter[] pubParams =
                        {
                    new SqlParameter("@MinBooksCount", (int)nudReportYear.Value)
                };
                        result = DatabaseHelper.ExecuteStoredProcedureQuery("sp_PublisherStats", pubParams);
                        break;

                    case 9: // SP 2: sp_SearchBooksByAuthor (@AuthorLastName, @TotalFound OUTPUT)
                        if (string.IsNullOrWhiteSpace(txtReportParam.Text))
                        {
                            MessageBox.Show("Please enter an author's last name.", "Validation",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }

                        SqlParameter totalFoundParam = new SqlParameter("@TotalFound", SqlDbType.Int)
                        {
                            Direction = ParameterDirection.Output
                        };

                        SqlParameter[] authorParams =
                        {
                    new SqlParameter("@AuthorLastName", txtReportParam.Text.Trim()),
                    totalFoundParam
                };

                        result = DatabaseHelper.ExecuteStoredProcedureQuery("sp_SearchBooksByAuthor", authorParams);

                        int totalFound = totalFoundParam.Value != DBNull.Value && totalFoundParam.Value != null
                            ? Convert.ToInt32(totalFoundParam.Value)
                            : result.Rows.Count;

                        customInfo = $"Records found: {result.Rows.Count} (OUTPUT @TotalFound = {totalFound})";
                        break;
                }

                dgvReports.DataSource = result;

                if (dgvReports.Columns.Contains("Salary"))
                    dgvReports.Columns["Salary"]!.DefaultCellStyle.Format = "N2";

                lblReportInfo.Text = customInfo ?? $"Records found: {result.Rows.Count}";
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Database error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
    }
}
