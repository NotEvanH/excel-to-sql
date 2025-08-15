import pandas as pd
import os
from typing import Optional, Dict, List, Any

class ExcelParser:
    """A comprehensive Excel spreadsheet parser with multiple options."""
    
    def __init__(self, file_path: str):
        """
        Initialize the Excel parser.
        
        Args:
            file_path (str): Path to the Excel file
        """
        self.file_path = file_path
        self.data = None
        self.sheet_names = None
        
        # Validate file exists
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Excel file not found: {file_path}")
        
        # Load the Excel file to get sheet names
        try:
            excel_file = pd.ExcelFile(file_path)
            self.sheet_names = excel_file.sheet_names
            excel_file.close()
        except Exception as e:
            raise ValueError(f"Error reading Excel file: {e}")
    
    def parse_sheet(self, sheet_name: Optional[str] = None, **kwargs) -> pd.DataFrame:
        """
        Parse a specific sheet from the Excel file.
        
        Args:
            sheet_name (str, optional): Name of the sheet to parse. If None, uses first sheet.
            **kwargs: Additional arguments for pd.read_excel()
        
        Returns:
            pd.DataFrame: Parsed data
        """
        try:
            if sheet_name is None:
                sheet_name = self.sheet_names[0]
            
            self.data = pd.read_excel(self.file_path, sheet_name=sheet_name, **kwargs)
            return self.data
        except Exception as e:
            raise ValueError(f"Error parsing sheet '{sheet_name}': {e}")
    
    def parse_all_sheets(self, **kwargs) -> Dict[str, pd.DataFrame]:
        """
        Parse all sheets from the Excel file.
        
        Args:
            **kwargs: Additional arguments for pd.read_excel()
        
        Returns:
            Dict[str, pd.DataFrame]: Dictionary with sheet names as keys and DataFrames as values
        """
        try:
            all_sheets = pd.read_excel(self.file_path, sheet_name=None, **kwargs)
            return all_sheets
        except Exception as e:
            raise ValueError(f"Error parsing all sheets: {e}")
    
    def get_sheet_info(self) -> Dict[str, Any]:
        """
        Get information about all sheets in the Excel file.
        
        Returns:
            Dict: Information about sheets
        """
        info = {
            'file_path': self.file_path,
            'total_sheets': len(self.sheet_names),
            'sheet_names': self.sheet_names
        }
        return info
    
    def preview_data(self, sheet_name: Optional[str] = None, rows: int = 5) -> pd.DataFrame:
        """
        Preview the first few rows of a sheet.
        
        Args:
            sheet_name (str, optional): Sheet to preview. If None, uses first sheet.
            rows (int): Number of rows to preview
        
        Returns:
            pd.DataFrame: Preview of the data
        """
        if sheet_name is None:
            sheet_name = self.sheet_names[0]
        
        preview = pd.read_excel(self.file_path, sheet_name=sheet_name, nrows=rows)
        return preview
    
    def get_column_info(self, sheet_name: Optional[str] = None) -> Dict[str, Any]:
        """
        Get information about columns in a sheet.
        
        Args:
            sheet_name (str, optional): Sheet to analyze. If None, uses first sheet.
        
        Returns:
            Dict: Column information
        """
        if self.data is None:
            self.parse_sheet(sheet_name)
        
        column_info = {
            'total_columns': len(self.data.columns),
            'column_names': list(self.data.columns),
            'data_types': dict(self.data.dtypes),
            'null_counts': dict(self.data.isnull().sum()),
            'total_rows': len(self.data)
        }
        return column_info
    
    def filter_data(self, conditions: Dict[str, Any]) -> pd.DataFrame:
        """
        Filter data based on conditions.
        
        Args:
            conditions (Dict): Dictionary of column:value pairs for filtering
        
        Returns:
            pd.DataFrame: Filtered data
        """
        if self.data is None:
            raise ValueError("No data loaded. Call parse_sheet() first.")
        
        filtered_data = self.data.copy()
        for column, value in conditions.items():
            if column in filtered_data.columns:
                filtered_data = filtered_data[filtered_data[column] == value]
        
        return filtered_data
    
    def export_to_csv(self, output_path: str, sheet_name: Optional[str] = None) -> None:
        """
        Export parsed data to CSV.
        
        Args:
            output_path (str): Path for the output CSV file
            sheet_name (str, optional): Sheet to export. If None, uses current data.
        """
        if self.data is None:
            self.parse_sheet(sheet_name)
        
        self.data.to_csv(output_path, index=False)
        print(f"Data exported to: {output_path}")
    
    def search_data(self, search_term: str, columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        Search for a term in the data.
        
        Args:
            search_term (str): Term to search for
            columns (List[str], optional): Columns to search in. If None, searches all text columns.
        
        Returns:
            pd.DataFrame: Rows containing the search term
        """
        if self.data is None:
            raise ValueError("No data loaded. Call parse_sheet() first.")
        
        if columns is None:
            # Search in all string/object columns
            columns = [col for col in self.data.columns if self.data[col].dtype == 'object']
        
        mask = pd.Series([False] * len(self.data))
        for col in columns:
            if col in self.data.columns:
                mask |= self.data[col].astype(str).str.contains(search_term, case=False, na=False)
        
        return self.data[mask]
    
    def generate_sql_table_name(self, sheet_name: Optional[str] = None) -> str:
        """
        Generate a clean table name from sheet name or file name.
        
        Args:
            sheet_name (str, optional): Sheet name to use. If None, uses file name.
        
        Returns:
            str: Clean table name
        """
        if sheet_name:
            table_name = sheet_name
        else:
            # Use file name without extension
            table_name = os.path.splitext(os.path.basename(self.file_path))[0]
        
        # Clean table name: remove spaces, special chars, make lowercase
        table_name = table_name.lower().replace(' ', '_').replace('-', '_')
        # Remove non-alphanumeric characters except underscores
        table_name = ''.join(c for c in table_name if c.isalnum() or c == '_')
        return table_name
    
    def map_pandas_to_sql_type(self, pandas_dtype) -> str:
        """
        Map pandas data types to SQL data types.
        
        Args:
            pandas_dtype: Pandas data type
        
        Returns:
            str: SQL data type
        """
        dtype_str = str(pandas_dtype)
        
        if 'int' in dtype_str:
            return 'INTEGER'
        elif 'float' in dtype_str:
            return 'DECIMAL(10,2)'
        elif 'bool' in dtype_str:
            return 'BOOLEAN'
        elif 'datetime' in dtype_str:
            return 'DATETIME'
        elif 'date' in dtype_str:
            return 'DATE'
        else:
            return 'VARCHAR(255)'  # Default for text/object types
    
    def clean_column_name(self, column_name: str) -> str:
        """
        Clean column name for SQL compatibility.
        
        Args:
            column_name (str): Original column name
        
        Returns:
            str: Clean column name
        """
        # Replace spaces and special characters with underscores
        clean_name = column_name.lower().replace(' ', '_').replace('-', '_')
        # Remove non-alphanumeric characters except underscores
        clean_name = ''.join(c for c in clean_name if c.isalnum() or c == '_')
        # Ensure it doesn't start with a number
        if clean_name and clean_name[0].isdigit():
            clean_name = 'col_' + clean_name
        return clean_name or 'unnamed_column'
    
    def escape_sql_value(self, value) -> str:
        """
        Escape and format a value for SQL insertion.
        
        Args:
            value: The value to escape
        
        Returns:
            str: Escaped SQL value
        """
        if pd.isna(value) or value is None:
            return 'NULL'
        elif isinstance(value, str):
            # Escape single quotes by doubling them
            escaped = value.replace("'", "''")
            return f"'{escaped}'"
        elif isinstance(value, (int, float)):
            return str(value)
        elif isinstance(value, bool):
            return 'TRUE' if value else 'FALSE'
        else:
            # Convert to string and escape
            escaped = str(value).replace("'", "''")
            return f"'{escaped}'"
    
    def generate_create_table_sql(self, table_name: Optional[str] = None, sheet_name: Optional[str] = None) -> str:
        """
        Generate CREATE TABLE SQL statement.
        
        Args:
            table_name (str, optional): Custom table name. If None, generates from sheet/file name.
            sheet_name (str, optional): Sheet to use. If None, uses current data.
        
        Returns:
            str: CREATE TABLE SQL statement
        """
        if self.data is None:
            self.parse_sheet(sheet_name)
        
        if table_name is None:
            table_name = self.generate_sql_table_name(sheet_name)
        
        # Generate column definitions
        column_definitions = []
        for col in self.data.columns:
            clean_col_name = self.clean_column_name(col)
            sql_type = self.map_pandas_to_sql_type(self.data[col].dtype)
            column_definitions.append(f"    {clean_col_name} {sql_type}")
        
        # Create the SQL statement
        sql = f"CREATE TABLE {table_name} (\n"
        sql += ",\n".join(column_definitions)
        sql += "\n);"
        
        return sql
    
    def generate_insert_statements_sql(self, table_name: Optional[str] = None, sheet_name: Optional[str] = None, batch_size: int = 100) -> str:
        """
        Generate INSERT statements for all data.
        
        Args:
            table_name (str, optional): Custom table name. If None, generates from sheet/file name.
            sheet_name (str, optional): Sheet to use. If None, uses current data.
            batch_size (int): Number of rows per INSERT statement (for performance)
        
        Returns:
            str: INSERT SQL statements
        """
        if self.data is None:
            self.parse_sheet(sheet_name)
        
        if table_name is None:
            table_name = self.generate_sql_table_name(sheet_name)
        
        # Get clean column names
        clean_columns = [self.clean_column_name(col) for col in self.data.columns]
        column_list = ", ".join(clean_columns)
        
        sql_statements = []
        
        # Process data in batches
        for i in range(0, len(self.data), batch_size):
            batch_data = self.data.iloc[i:i+batch_size]
            
            # Create VALUES clauses for this batch
            values_clauses = []
            for _, row in batch_data.iterrows():
                escaped_values = [self.escape_sql_value(value) for value in row]
                values_clause = f"({', '.join(escaped_values)})"
                values_clauses.append(values_clause)
            
            # Create INSERT statement for this batch
            sql = f"INSERT INTO {table_name} ({column_list})\nVALUES\n"
            sql += ",\n".join(f"    {clause}" for clause in values_clauses)
            sql += ";"
            
            sql_statements.append(sql)
        
        return "\n\n".join(sql_statements)
    
    def generate_complete_sql(self, table_name: Optional[str] = None, sheet_name: Optional[str] = None, batch_size: int = 100) -> str:
        """
        Generate complete SQL script with CREATE TABLE and INSERT statements.
        
        Args:
            table_name (str, optional): Custom table name. If None, generates from sheet/file name.
            sheet_name (str, optional): Sheet to use. If None, uses current data.
            batch_size (int): Number of rows per INSERT statement
        
        Returns:
            str: Complete SQL script
        """
        create_sql = self.generate_create_table_sql(table_name, sheet_name)
        insert_sql = self.generate_insert_statements_sql(table_name, sheet_name, batch_size)
        
        sql_script = f"-- SQL script generated from Excel file: {self.file_path}\n"
        sql_script += f"-- Generated on: {pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n"
        sql_script += f"-- Drop table if exists (optional)\n"
        sql_script += f"-- DROP TABLE IF EXISTS {table_name or self.generate_sql_table_name(sheet_name)};\n\n"
        sql_script += create_sql + "\n\n"
        sql_script += insert_sql
        
        return sql_script
    
    def export_to_sql_file(self, output_path: str, table_name: Optional[str] = None, sheet_name: Optional[str] = None, batch_size: int = 100) -> None:
        """
        Export data to SQL file.
        
        Args:
            output_path (str): Path for the output SQL file
            table_name (str, optional): Custom table name
            sheet_name (str, optional): Sheet to export
            batch_size (int): Number of rows per INSERT statement
        """
        sql_script = self.generate_complete_sql(table_name, sheet_name, batch_size)
        
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(sql_script)
        
        print(f"SQL script exported to: {output_path}")


def main():
    """Example usage of the ExcelParser class."""
    
    # Example with the existing Excel file
    excel_file = "Cleaned_Movie_Reviews.xlsx"
    
    try:
        # Initialize parser
        parser = ExcelParser(excel_file)
        
        # Get file information
        print("=== Excel File Information ===")
        info = parser.get_sheet_info()
        print(f"File: {info['file_path']}")
        print(f"Total sheets: {info['total_sheets']}")
        print(f"Sheet names: {info['sheet_names']}")
        print()
        
        # Preview data
        print("=== Data Preview ===")
        preview = parser.preview_data(rows=3)
        print(preview)
        print()
        
        # Parse the first sheet
        print("=== Parsing First Sheet ===")
        data = parser.parse_sheet()
        
        # Get column information
        print("=== Column Information ===")
        col_info = parser.get_column_info()
        print(f"Total rows: {col_info['total_rows']}")
        print(f"Total columns: {col_info['total_columns']}")
        print(f"Columns: {col_info['column_names']}")
        print(f"Data types: {col_info['data_types']}")
        print()
        
        # Show basic statistics for numeric columns
        numeric_columns = data.select_dtypes(include=['number']).columns
        if len(numeric_columns) > 0:
            print("=== Numeric Column Statistics ===")
            print(data[numeric_columns].describe())
            print()
        
        # Generate SQL statements
        print("=== Generating SQL Code ===")
        
        # Generate CREATE TABLE statement
        create_table_sql = parser.generate_create_table_sql()
        print("CREATE TABLE statement:")
        print(create_table_sql)
        print()
        
        # Generate a few INSERT statements as preview
        print("Sample INSERT statements (first 3 rows):")
        sample_insert_sql = parser.generate_insert_statements_sql(batch_size=3)
        print(sample_insert_sql[:500] + "..." if len(sample_insert_sql) > 500 else sample_insert_sql)
        print()
        
        # Export complete SQL to file
        sql_filename = "movie_reviews.sql"
        parser.export_to_sql_file(sql_filename)
        
        print(f"✅ Excel parsing and SQL generation completed successfully!")
        print(f"📄 Complete SQL script saved to: {sql_filename}")
        
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()
