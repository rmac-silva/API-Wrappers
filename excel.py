import os.path
import pandas as pd
import configparser
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from enum import IntEnum

# If modifying these scopes, delete the file token.json.
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

# The ID and range of a sample spreadsheet.





class HeaderTypes(IntEnum):
    """A helper enum. Specify your table headers here and match their corresponding positions. So if you 
    have to access a specific column, you can just use self.headers[HeaderTypes.X] to access.
    Ensuring you can change the names of the headers in the excel spreadsheet, but these helper names will remain consistent.
    """
    NAME = 0
    AMOUNT = 1
    


class ExcelUtils:

    def __init__(self, users: configparser.SectionProxy, spreadsheet_id: str, pages: configparser.SectionProxy):
        """Responsible for managing the connection to the excel spreadsheet. Loading the initial data for the sheet and performing operations upon it.
        This was developed to work in conjuction with a telegram bot, where each telegram user has their own excel page.

        Args:
            users (configparser.SectionProxy): The telegram usernames with their respective codenames to later associate with an Excel page.
            spreadsheet_id (str): The spreadsheet ID which should be read from a safe .cfg file
            pages (configparser.SectionProxy): The excel pages associating each username with an excel range.
        """
        self.creds = None
        
        self.load_configs(users, spreadsheet_id, pages)
        self.authenticate()  
        
        self.load_initial_data()

    def load_configs(self, users: configparser.SectionProxy, spreadsheet_id: str, pages: configparser.SectionProxy):
        """Loads configuration data from the configparser SectionProxy objects."""
        
        self.users = {key: users[key] for key in users}
        self.spreadsheet_id = spreadsheet_id
        self.pages = {key: pages[key] for key in pages}
        
        print("\nLoaded configs:")
        print("Users: ", self.users)
        print("Spreadsheet ID: ", self.spreadsheet_id)
        print("Pages: ", self.pages, "\n")
    
    def authenticate(self):
        """Handles authentication with the google sheets service API. Might require you to login to your account.
        """
        # The file token.json stores the user's access and refresh tokens, and is
        # created automatically when the authorization flow completes for the first
        # time.
        if os.path.exists("token.json"):
            self.creds = Credentials.from_authorized_user_file("token.json", SCOPES)

        # If there are no (valid) credentials available, let the user log in.
        if not self.creds or not self.creds.valid:
            if self.creds and self.creds.expired and self.creds.refresh_token:
                self.creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
                self.creds = flow.run_local_server(port=0)
            # Save the credentials for the next run
            with open("token.json", "w") as token:
                token.write(self.creds.to_json())
                
    def convert_header_to_column_letter(self, header: str, start_offset : int = 0) -> str:
        """Converts a header name to its corresponding column letter in the spreadsheet, assuming the first header starts at A."""
        
        if header not in self.headers:
            raise ValueError(f"Header '{header}' not found in headers.")
        index = self.headers.index(header)
        column_letter = chr(ord('A') + index + start_offset)
        return column_letter
    
    def convert_entry_to_row_number(self, entry_name: str, page_name: str, start_row: int = 2, matching_column : int = 0) -> int:
        """Converts a row entry of a given name to a row number. 

        Args:
            entry_name (str): The element to match
            page_name (str): The name of the page to consult
            start_row (int, optional): Which row it starts at. Defaults to 2 to ignore headers.
            matching_column (int, optional): Specifies which column to match. Defaults to 0 (First column is usually ID or Name).

        Raises:
            ValueError: Raises a ValueError if the page or entry is not found.
            ValueError: Raises a ValueError if the entry is not found.

        Returns:
            int: The row number of the matching entry.
        """
        
        if page_name not in self.tables:
            raise ValueError(f"Page '{page_name}' not found in tables.")
        df = self.tables[page_name]
        row_indices = df.index[df[self.headers[matching_column]] == entry_name].tolist()
        if not row_indices:
            raise ValueError(f"Entry '{entry_name}' not found in page '{page_name}'.")
        row_number = row_indices[0] + start_row 
        return row_number
    
    def get_page_of_user(self, username: str | None) -> str:
        """Fetches the page name associated with a given username.

        Args:
            username (str): The username to look for.

        Raises:
            ValueError: Raises a ValueError if the username is not found.

        Returns:
            str: The page name associated with the username.
        """
        
        if username is None or username.lower() not in self.users:
            raise ValueError(f"Username '{username}' not found in users: {self.users}.")
        page_name = self.pages[self.users[username.lower()].lower()].split("!")[0].lower()
        return page_name
    
    def get_column_letter_range(self) -> list[str]:
        """Returns the column letter range for the current headers in a list [A,B,C...]"""
        
        column_letters = []
        for index in range(len(self.headers)):
            column_letter = chr(ord('A') + index)
            column_letters.append(column_letter)
        return column_letters
    
    def get_entry_range(self,page_name:str,entry_name:str,match_header : HeaderTypes,replace_header:HeaderTypes) -> tuple[str,str]:
        """A shortcut method for fetching the row and column of a given table entry.

        Args:
            page_name (str): The name of the page where the item is held
            entry_name (str): The entry name
            match_header (HeaderTypes): The header to compare or look for the entry
            replace_header (HeaderTypes): The column header that will be updated

        Returns:
            tuple[str,str]: Returns the (row,column)
        """
        
        #Fetch the pandas index
        entry_row = self.convert_entry_to_row_number(entry_name,page_name,matching_column=match_header)
        entry_col = self.convert_header_to_column_letter(self.headers[replace_header])
        
        return (str(entry_row), entry_col)
    
    def get_table_names(self) -> list[str]:
        """Returns a list of available table names."""
        return list(self.tables.keys())
    
    def get_excel_cell_value(self, page_name:str, column:str, row:str) -> str:
        """Fetches a single value from the excel sheets API

        Args:
            page_name (str): The name of the page
            column (str): _description_
            row (str): _description_

        Returns:
            str: _description_
        """
        
        try:
            range_name = f"{page_name}!{column}{row}" 
            
            result = self.sheet.values().get(spreadsheetId=self.spreadsheet_id, range=range_name).execute()
            values = result.get("values", [])
            if not values:
                print(f"No data found in range {range_name}.")
                return ""
            else:
                print(f"[FETCH] Fetched value from range {range_name}: {values[0][0]}")
                return values[0][0]  # Return the first cell value
        except HttpError as err:
            raise err
    
    def load_initial_data(self):
        """Loads the initial data from the spreadsheet into memory."""
        
        self.tables: dict[str, pd.DataFrame] = {}
        # try:
            
        self.service = build("sheets", "v4", credentials=self.creds)

        # Call the Sheets API
        self.sheet = self.service.spreadsheets()
        for key,value in self.pages.items():
            result = self.sheet.values().get(spreadsheetId=self.spreadsheet_id, range=value).execute()
            self.values = result.get("values", [])
            self.headers = self.values[0] if self.values else []
                
        raise NotImplementedError("ExcelUtils.load_initial_data is not implemented. Please override the method with your own table layout.")

        #         # Pad rows to match header length before creating DataFrame
        #         data_rows = []
        #         for row in self.values[1:]:
        #             # Extend row with empty strings if it's shorter than headers
        #             padded_row = row + [""] * (len(self.headers) - len(row))
        #             data_rows.append(padded_row)

        #         # Use the headers and values to create a pandas dataframe for easier manipulation
        #         df = pd.DataFrame(data_rows, columns=self.headers)

        #         # Purge entries where the name is empty or a blank string (first column)
        #         df = df[df[self.headers[0]].notna() & (df[self.headers[0]] != "")]
        #         print(f"Table layout: {df.columns.tolist()}")
        #         self.tables[key.lower()] = df
                
        #     print(f"\n\nInitial excel data loaded successfully. Loaded {len(self.tables)} tables. Headers: {self.headers}")
        #     print(f"Available tables: {list(self.tables.keys())}\n\n")
        # except HttpError as err:
        #     print(err)

    def update_single_cell(self,page_name:str, column:str,row:str, new_value:str) -> bool:
        """Updates a single cell in the given page.

        Args:
            page_name (str): The page to alter
            column (str): The column to alter 'A'
            row (int): The row to alter '1'
            new_value (str): The new value to 'put' in the spreadsheet cell
        """
        
        try:
            range_name = f"{page_name}!{column}{row}" 
            
            body = {
                "values": [[new_value]]
            }
            self.sheet.values().update(
                spreadsheetId=self.spreadsheet_id, range=range_name,
                valueInputOption="RAW", body=body).execute()
            print(f"[UPDATE] Updated range {range_name} successfuly.\n")
            
            return True
        except HttpError as err:
            raise err
        
    def update_single_row(self,page_name:str, row:str, new_values : list) -> bool:
        """Updates an entire row given a list of values. Empty values (None or "") are ignored allowing 
        you to perform partial list updates. You can also send a list shorter than the actual number of headers, ending 
        the update early.

        Args:
            page_name (str): The name of the excel page to alter
            row (str): The row number you are altering
            new_values (list): A list of values, some of which can be Empty.

        Raises:
            err: Raises an error if its parent method update_single_cell fails to perform the update.

        Returns:
            bool: Returns True when successful
        """
        
        try:
            #Fetch all the column letters, A B C D ...
            cols = self.get_column_letter_range()
            
            #Each value corresponds to a column
            for index, value in enumerate(new_values):
                if(value is None or value == ""):
                    #Skip empty values
                    continue
                
                self.update_single_cell(page_name,cols[index],row,value)
            
            return True
        
        except HttpError as err:
            raise err
    
    