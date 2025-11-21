"""
# XLSX2SQLite
1.0.0 (2025NOV20)
The class to migrate data from xlsx to sqlite. And vice versa.

## Contributors
- Michael Son(mson0129@gmail.com)
"""

# Internal Modules
import sqlite3
import pprint

# External Modules
import openpyxl     # pip install openpyxl

class XLSX2SQLite:
    """
    # XLSX2SQLite
    The class to migrate data from xlsx to sqlite. And vice versa.
    """
    __debug: bool = True
    __xlsx_path: str = None
    __database_path: str = None
    __connection = None
    __cursor = None

    def __init__(self, xlsx_path: str, database_path: str = None):
        # XLSX
        self.__xlsx_path = xlsx_path

        # Database
        if database_path is None:
            file_name, _ = xlsx_path.rsplit('.', 1)
            self.__database_path = file_name + ".db"
        else:
            self.__database_path = database_path

    def __load_xlsx(self, path: str) -> tuple:
        """
        # load_xlsx()
        Reads an XLSX file and creates a list to insert into the DB based on the column names in the first row.

        ## Args:
        1. path: str = "example.xlsx"

        ## Returns:
        output: tuple = (column_names, records)
        """
        wb = openpyxl.load_workbook(path)
        ws = wb.active

        column_names = [cell.value for cell in ws[1]]
        records = [tuple(cell.value for cell in row) for row in ws.iter_rows(min_row=2)]

        return (column_names, records)

    def __connect_database(self, database: str) -> None:
        """
        # __connect_databse()
        Connect to a database.
        """
        try:
            self.__connection = sqlite3.connect(self.__database_path)
            self.__cursor = self.__connection.cursor()
        except Exception as e:
            if self.__debug:
                print(f"""[DEBUG] {e}""")

    def __check_table(self, table: str, column_names: list) -> str:
        """
        # __check_table()
        Checks if there is a table with a matching schema.

        ## Args:
        1. table: str = "example"
        2. column_names: list = ["column1", ...]

        ## Returns:
        output: bool = True or False
        """
        i: int = 0

        while True:
            # Check if the table exists.
            query: str = f"""SELECT COUNT(name) FROM sqlite_master WHERE name = '{table}'"""
            self.__cursor.execute(query)
            row = self.__cursor.fetchone()

            if self.__debug:
                print(f"""[DEBUG] Does the table named '{table}' exist? {row[0]}""")

            if row[0] == 1:
                # If the table exists, check if the table schema matches.
                query = f"""PRAGMA table_info({table})"""
                self.__cursor.execute(query)
                rows = self.__cursor.fetchall()

                if sorted([row[1] for row in rows]) == sorted(column_names):
                    # If the table schema matches, the while loop is exited.
                    break
                else:
                    # If the table schema does not match, change the table name and repeat the next while loop.
                    if self.__debug:
                        print(f"""[DEBUG] The schema of the table are different from XLSX file.""")
                        print([row[1] for row in rows])
                        print(column_names)
                    i += 1
                    table = f"""{self.__table}{i}"""
            else:
                # If the table does not exist, create a table
                columns: str = ",\n".join([column_name + " TEXT" for column_name in column_names])
                query: str = f"""CREATE TABLE IF NOT EXISTS {table}
                    ({columns})"""
                self.__cursor.execute(query)

        return table

    def __create_query(self, table: str, column_names: list) -> str:
        """
        # create_query()
        Create a query.

        ## Args:
        1. table: str = "example"
        2. column_names: list = ["column1", ...]

        ## Returns:
        output: str = "INSERT INTO example (column1, ...) VALUES ('value1', ...); ..."
        """
        columns = ", ".join(column_names)
        values_placeholder = ", ".join(["?"]*len([column_name for column_name in column_names if column_name is not None]))
        output = f"""INSERT INTO {table} ({columns}) VALUES ({values_placeholder})"""

        return output

    def __execute_query(self, query: str, records: list = None):
        """
        # __execute_query()
        Execute a query.

        ## Args:
        1. query: str = "INSERT INTO example (column1, ...) VALUES ('value1', ...); ..."
        2. records: list = [("value1", ...), ...]

        ## Returns:
        output: bool = True # If it runs normally, returns true.
        """
        output = True

        try:
            if records is None:
                # E.g., SELECT
                self.__cursor.execute(query)
                rows = self.__cursor.fetchall()
                column_names = [desc[0] for desc in self.__cursor.description]
                output = [dict(zip(column_names, row)) for row in rows]
            else:
                # E.g., INSERT, UPDATE and DELETE
                self.__cursor.executemany(query, records)
                self.__connection.commit()
        except Exception as e:
            if self.__debug:
                print("Database Error: ", e)
                print(query)
            output = False

        return output
    
    def __close_databse(self):
        try:
            self.__connection.close()
        except Exception as e:
            if self.__debug:
                print("Database Error: ", e)
    
    def xlsx2sqlite(self, sheets: list[str] = []):
        """
        # xlsx2sqlite()
        Migrate data from XLSX file to SQLite database.
        Each sheet in the XLSX file will be created as a separate table in the database.
        
        ## Args;
        sheets: list[str] = ["sheets", "to", "migrate", ...]

        ## Returns:
        output: bool = True if successful, False otherwise
        """
        try:
            # Open XLSX Files
            wb = openpyxl.load_workbook(self.__xlsx_path)            

            # Connect to DB
            self.__connect_database(self.__database_path)

            sheet_names = wb.sheetnames
            
            if len(sheets) > 0:
                sheets = list(filter(lambda x: x in sheet_names, sheets))
            else:
                sheets = sheet_names

            # Migrate Data from each XLSX sheet to a table
            for sheet_name in sheet_names:
                ws = wb[sheet_name]
                
                # Get data from a XLSX sheet
                column_names = [cell.value for cell in ws[1]]
                records = [tuple(cell.value for cell in row) for row in ws.iter_rows(min_row=2)]
                
                if self.__debug:
                    print(f"[DEBUG] Processing sheet '{sheet_name}' with {len(records)} rows")
                
                # Make a table named from a XLSX sheet
                table = self.__check_table(table=sheet_name, column_names=column_names)
                
                # Insert rows to a DB table
                query = self.__create_query(table=table, column_names=column_names)
                self.__execute_query(query=query, records=records)
            
            # Commit
            self.__connection.commit()

            # Close Database
            self.__close_databse()
            
            if self.__debug:
                print(f"[DEBUG] Successfully imported from {self.__xlsx_path}")

            return True
        except Exception as e:
            if self.__debug:
                print(f"[DEBUG] Error in xlsx2sqlite: {e}")
            return False
    
    def sqlite2xlsx(self, tables: list[str] = []):
        """
        # sqlite2xlsx()
        Migrate data from SQLite database to XLSX file.
        Each table in the database will be created as a separate sheet in the XLSX file.
        
        ## Args;
        tables: list[str] = ["tables", "to", "migrate", ...]

        ## Returns:
        output: bool = True if successful, False otherwise
        """
        try:
            # Connect to database
            self.__connect_database(self.__database_path)
            
            # Get a list of DB Tables
            query = "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
            self.__cursor.execute(query)
            table_names = [row[0] for row in self.__cursor.fetchall()]
            
            if self.__debug:
                print(f"[DEBUG] Found tables: {table_names}")
            
            if len(tables) > 0:
                tables = list(filter(lambda x: x in table_names, tables))
            else:
                tables = table_names

            # Create new workbook
            wb = openpyxl.Workbook()
            wb.remove(wb.active)  # Remove default sheet
            
            # Migrate Data from each table of DB to XLSX
            for table in tables:
                # Make a sheet named from a DB table
                ws = wb.create_sheet(title=table)
                
                # Get data from a DB table
                query = f"SELECT * FROM {table}"
                self.__cursor.execute(query)
                rows = self.__cursor.fetchall()
                column_names = [desc[0] for desc in self.__cursor.description]
                
                if self.__debug:
                    print(f"[DEBUG] Exporting table '{table}' with {len(rows)} rows")
                
                # Insert rows to XLSX sheet
                # Write column headers
                ws.append(column_names)
                
                # Write data rows
                for row in rows:
                    ws.append(row)
            
            # Save workbook
            wb.save(self.__xlsx_path)
            
            if self.__debug:
                print(f"[DEBUG] Successfully exported to {self.__xlsx_path}")
            
            self.__close_databse()
            return True
            
        except Exception as e:
            if self.__debug:
                print(f"[DEBUG] Error in sqlite2xlsx: {e}")
            return False

if __name__ == "__main__":
    converter = XLSX2SQLite(xlsx_path="ellm_logs.xlsx", database_path="ellm_logs.db")
    res = converter.xlsx2sqlite()
    pprint.pprint(res, indent=4)
