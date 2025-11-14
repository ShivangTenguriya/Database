import os
import sys
import json
import re
import csv
import getpass
import tkinter as tk
from win32com.client import Dispatch
import winshell

DATA_DIR = "data"
USERS_FILE = os.path.join(DATA_DIR, "users.json")
USER_TABLES_DIR = os.path.join(DATA_DIR, "user_tables")

# Setup directories
os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(USER_TABLES_DIR, exist_ok=True)

FLAG_FILE = os.path.join(os.path.expanduser("~"), ".your_app_icon_created")

def ask_create_icon():
    def on_yes():
        nonlocal answer
        answer = True
        root.destroy()

    def on_no():
        nonlocal answer
        answer = False
        root.destroy()

    answer = None
    root = tk.Tk()
    root.title("Create Desktop Icon")

    label = tk.Label(root, text="Do you want to add a desktop icon for this app?", padx=20, pady=20)
    label.pack()

    button_frame = tk.Frame(root)
    button_frame.pack(pady=10)

    yes_button = tk.Button(button_frame, text="Yes", width=10, command=on_yes)
    yes_button.pack(side="left", padx=5)

    no_button = tk.Button(button_frame, text="No", width=10, command=on_no)
    no_button.pack(side="left", padx=5)

    root.mainloop()
    return answer

def create_shortcut():
    desktop = winshell.desktop()
    shortcut_path = os.path.join(desktop, "YourAppName.lnk")
    target = sys.executable
    working_dir = os.path.dirname(sys.executable)
    icon = os.path.join(os.path.dirname(__file__), "icon.ico")  # Put your icon file here

    shell = Dispatch('WScript.Shell')
    shortcut = shell.CreateShortCut(shortcut_path)
    shortcut.Targetpath = target
    shortcut.WorkingDirectory = working_dir
    shortcut.IconLocation = icon
    shortcut.save()
def load_users():
    if not os.path.exists(USERS_FILE):
        with open(USERS_FILE, "w") as f:
            json.dump({}, f)
    with open(USERS_FILE, "r") as f:
        return json.load(f)

def save_users(users):
    with open(USERS_FILE, "w") as f:
        json.dump(users, f, indent=2)

def hash_password(password):
    # Simple hashing for demo (NOT secure!)
    return password[::-1]

def clear_screen():
    os.system('cls' if os.name == 'nt' else 'clear')

def print_help():
    print("""
MiniDB Commands:
- CREATE TABLE table_name (col_name type[(length)] [PRIMARY KEY], ..., [FOREIGN KEY (col) REFERENCES other_table(col)]);
- DROP TABLE table_name;
- INSERT INTO table_name VALUES (val1, val2, ...);
- SELECT * FROM table_name [WHERE col = value];
- SELECT col1, col2 FROM table_name [WHERE col = value];
- DELETE FROM table_name WHERE col = value;
- UPDATE table_name SET col = value [, col2 = value2 ...] WHERE col = value;
- EXPORT TABLE table_name TO 'filename.csv'|'filename.json';
- HELP
- LOGOUT
- EXIT
""")

class Table:
    def __init__(self, name, columns, primary_keys=None, foreign_keys=None, username=None):
        self.name = name
        self.columns = columns  # list of dict: {name,type,length,primary}
        self.primary_keys = primary_keys or []  # list of col names
        self.foreign_keys = foreign_keys or []  # list of dict: {col, ref_table, ref_col}
        self.rows = []
        self.username = username
        self.filepath = self._get_file_path()

    def _get_file_path(self):
        return os.path.join(USER_TABLES_DIR, f"{self.username}_{self.name}.json")

    def save(self):
        with open(self.filepath, 'w') as f:
            json.dump({
                'columns': self.columns,
                'primary_keys': self.primary_keys,
                'foreign_keys': self.foreign_keys,
                'rows': self.rows
            }, f, indent=2)

    @staticmethod
    def load(name, username):
        path = os.path.join(USER_TABLES_DIR, f"{username}_{name}.json")
        if not os.path.exists(path):
            return None
        with open(path, 'r') as f:
            data = json.load(f)
            t = Table(name, data['columns'], data.get('primary_keys'), data.get('foreign_keys'), username)
            t.rows = data['rows']
            return t

    def get_col_index(self, col_name):
        for i, c in enumerate(self.columns):
            if c['name'].lower() == col_name.lower():
                return i
        return None

    def validate_value(self, col, val):
        if col['type'] == 'int':
            try:
                return True, int(val)
            except:
                return False, f"Invalid int for column {col['name']}"
        elif col['type'] == 'char':
            if val.startswith("'") and val.endswith("'"):
                val = val[1:-1]
            if len(val) > col['length']:
                return False, f"Value too long for column {col['name']} (max {col['length']})"
            return True, val
        return False, "Unknown type"

    def check_foreign_keys(self, db, row):
        # For each foreign key, check referenced table for existence
        for fk in self.foreign_keys:
            col_idx = self.get_col_index(fk['col'])
            val = row[col_idx]
            ref_table = db.get_table(fk['ref_table'])
            if not ref_table:
                print(f"Error: Foreign key references missing table '{fk['ref_table']}'.")
                return False
            ref_col_idx = ref_table.get_col_index(fk['ref_col'])
            if ref_col_idx is None:
                print(f"Error: Foreign key references missing column '{fk['ref_col']}' in table '{fk['ref_table']}'.")
                return False
            found = any(r[ref_col_idx] == val for r in ref_table.rows)
            if not found:
                print(f"Error: Foreign key constraint failed on {fk['col']}={val} (no matching {fk['ref_table']}.{fk['ref_col']})")
                return False
        return True

    def insert(self, values, db):
        if len(values) != len(self.columns):
            print("Error: Incorrect number of values.")
            return

        new_row = []
        for val, col in zip(values, self.columns):
            valid, result = self.validate_value(col, val)
            if not valid:
                print("Error:", result)
                return
            new_row.append(result)

        # Check composite primary key uniqueness
        if self.primary_keys:
            pk_indices = [self.get_col_index(pk) for pk in self.primary_keys]
            for row in self.rows:
                if all(row[i] == new_row[i] for i in pk_indices):
                    print(f"Error: Duplicate PRIMARY KEY {[(self.primary_keys[i], new_row[pk_indices[i]]) for i in range(len(self.primary_keys))]}")
                    return

        # Check foreign keys
        if not self.check_foreign_keys(db, new_row):
            return

        self.rows.append(new_row)
        self.save()
        print("Row inserted.")

    def select_all(self, selected_cols='*', where=None):
        if where:
            col_name, val = where
            idx = self.get_col_index(col_name)
            if idx is None:
                print(f"Error: Column '{col_name}' not found.")
                return
            if val.startswith("'") and val.endswith("'"):
                val = val[1:-1]
            rows = [r for r in self.rows if str(r[idx]) == str(val)]
        else:
            rows = self.rows

        if not rows:
            print("(No matching rows)")
            return

        if selected_cols == '*':
            indices = list(range(len(self.columns)))
            headers = [c['name'] for c in self.columns]
        else:
            indices = []
            headers = []
            for col in selected_cols:
                idx = self.get_col_index(col)
                if idx is None:
                    print(f"Error: Column '{col}' not found.")
                    return
                indices.append(idx)
                headers.append(col)

        widths = [max(10, len(h)) for h in headers]
        for h, w in zip(headers, widths):
            print(f"{h:<{w}}", end=" | ")
        print()
        print("-" * (sum(widths) + 3 * len(widths)))
        for row in rows:
            for idx, w in zip(indices, widths):
                print(f"{str(row[idx]):<{w}}", end=" | ")
            print()

    def delete_where(self, col_name, val):
        idx = self.get_col_index(col_name)
        if idx is None:
            print(f"Error: Column '{col_name}' not found.")
            return
        if val.startswith("'") and val.endswith("'"):
            val = val[1:-1]
        before = len(self.rows)
        self.rows = [r for r in self.rows if str(r[idx]) != str(val)]
        self.save()
        print(f"Deleted {before - len(self.rows)} rows.")

    def update_where(self, updates, where_col, where_val, db):
        where_idx = self.get_col_index(where_col)
        if where_idx is None:
            print(f"Error: Column '{where_col}' not found.")
            return

        update_indices = {}
        for col, val in updates.items():
            idx = self.get_col_index(col)
            if idx is None:
                print(f"Error: Column '{col}' not found.")
                return
            valid, new_val = self.validate_value(self.columns[idx], val)
            if not valid:
                print("Error:", new_val)
                return
            update_indices[idx] = new_val

        count = 0
        for row in self.rows:
            if str(row[where_idx]) == str(where_val):
                # Apply updates
                temp_row = row.copy()
                for idx, new_val in update_indices.items():
                    temp_row[idx] = new_val
                # Check primary key uniqueness if primary keys updated
                if self.primary_keys:
                    pk_indices = [self.get_col_index(pk) for pk in self.primary_keys]
                    for other_row in self.rows:
                        if other_row == row:
                            continue
                        if all(other_row[i] == temp_row[i] for i in pk_indices):
                            print(f"Error: Update breaks PRIMARY KEY uniqueness.")
                            return
                # Check foreign keys
                if not self.check_foreign_keys(db, temp_row):
                    return
                # Commit update
                for idx, new_val in update_indices.items():
                    row[idx] = new_val
                count += 1
        self.save()
        print(f"Updated {count} rows.")

class Database:
    def __init__(self, username):
        self.tables = {}
        self.username = username
        self.load_all_tables()

    def load_all_tables(self):
        self.tables.clear()
        for fname in os.listdir(USER_TABLES_DIR):
            if fname.startswith(f"{self.username}_") and fname.endswith(".json"):
                tablename = fname[len(self.username)+1:-5]
                t = Table.load(tablename, self.username)
                if t:
                    self.tables[tablename] = t

    def save_all(self):
        for t in self.tables.values():
            t.save()

    def create_table(self, table_name, cols, primary_keys, foreign_keys):
        if table_name in self.tables:
            print(f"Error: Table '{table_name}' already exists.")
            return
        self.tables[table_name] = Table(table_name, cols, primary_keys, foreign_keys, self.username)
        self.tables[table_name].save()
        print(f"Table '{table_name}' created.")

    def drop_table(self, table_name):
        if table_name not in self.tables:
            print(f"Error: Table '{table_name}' does not exist.")
            return
        # Also check if any other table has foreign key referencing this table
        for t in self.tables.values():
            for fk in t.foreign_keys:
                if fk['ref_table'] == table_name:
                    print(f"Error: Cannot drop '{table_name}', it is referenced by foreign key in '{t.name}'.")
                    return
        path = os.path.join(USER_TABLES_DIR, f"{self.username}_{table_name}.json")
        if os.path.exists(path):
            os.remove(path)
        del self.tables[table_name]
        print(f"Table '{table_name}' dropped.")

    def get_table(self, table_name):
        return self.tables.get(table_name)

    def export_table(self, table_name, filename):
        table = self.get_table(table_name)
        if not table:
            print(f"Error: Table '{table_name}' does not exist.")
            return
        ext = filename.split('.')[-1].lower()
        if ext == 'csv':
            with open(filename, 'w', newline='') as f:
                writer = csv.writer(f)
                writer.writerow([c['name'] for c in table.columns])
                for row in table.rows:
                    writer.writerow(row)
            print(f"Exported '{table_name}' to CSV file '{filename}'.")
        elif ext == 'json':
            with open(filename, 'w') as f:
                json.dump({'columns': table.columns, 'rows': table.rows}, f, indent=2)
            print(f"Exported '{table_name}' to JSON file '{filename}'.")
        else:
            print("Error: Unsupported export format. Use .csv or .json.")

def parse_create_table(command):
    # Simple parser for CREATE TABLE with primary and foreign keys
    m = re.match(r"CREATE TABLE (\w+) *\((.+)\);", command, re.I)
    if not m:
        print("Error: Invalid CREATE TABLE syntax.")
        return None
    table_name = m.group(1)
    cols_raw = m.group(2)

    cols = []
    primary_keys = []
    foreign_keys = []

    # Split by commas but handle parentheses
    parts = []
    current = ''
    paren_count = 0
    for ch in cols_raw:
        if ch == '(':
            paren_count += 1
        elif ch == ')':
            paren_count -= 1
        if ch == ',' and paren_count == 0:
            parts.append(current.strip())
            current = ''
        else:
            current += ch
    if current:
        parts.append(current.strip())

    for part in parts:
        # Check for FOREIGN KEY syntax
        fk_match = re.match(r"FOREIGN KEY *\((\w+)\) REFERENCES (\w+)\((\w+)\)", part, re.I)
        if fk_match:
            foreign_keys.append({
                'col': fk_match.group(1),
                'ref_table': fk_match.group(2),
                'ref_col': fk_match.group(3)
            })
            continue
        # Check for PRIMARY KEY (composite)
        pk_match = re.match(r"PRIMARY KEY *\((.+)\)", part, re.I)
        if pk_match:
            pkcols = [c.strip() for c in pk_match.group(1).split(',')]
            primary_keys.extend(pkcols)
            continue
        # Otherwise it's column definition
        # e.g. id int PRIMARY KEY or name char(20)
        col_match = re.match(r"(\w+) +(int|char)(?:\((\d+)\))?(?: +PRIMARY KEY)?", part, re.I)
        if not col_match:
            print(f"Error: Invalid column definition '{part}'.")
            return None
        col_name = col_match.group(1)
        col_type = col_match.group(2).lower()
        length = int(col_match.group(3)) if col_match.group(3) else None
        is_primary = 'PRIMARY KEY' in part.upper()
        if is_primary and col_name not in primary_keys:
            primary_keys.append(col_name)
        cols.append({'name': col_name, 'type': col_type, 'length': length})

    # Validate primary keys are in columns
    for pk in primary_keys:
        if not any(c['name'] == pk for c in cols):
            print(f"Error: PRIMARY KEY column '{pk}' not defined.")
            return None

    return table_name, cols, primary_keys, foreign_keys

def parse_insert(command):
    m = re.match(r"INSERT INTO (\w+) VALUES *\((.+)\);", command, re.I)
    if not m:
        print("Error: Invalid INSERT syntax.")
        return None
    table_name = m.group(1)
    vals_raw = m.group(2)
    vals = []
    # Handle quoted strings that may contain commas
    current = ''
    in_quote = False
    for ch in vals_raw:
        if ch == "'":
            in_quote = not in_quote
        if ch == ',' and not in_quote:
            vals.append(current.strip())
            current = ''
        else:
            current += ch
    if current:
        vals.append(current.strip())
    return table_name, vals

def parse_select(command):
    m = re.match(r"SELECT (.+) FROM (\w+)(?: WHERE (\w+) *= *(.+))?;", command, re.I)
    if not m:
        print("Error: Invalid SELECT syntax.")
        return None
    cols_raw = m.group(1).strip()
    table_name = m.group(2)
    where = None
    if m.group(3) and m.group(4):
        where = (m.group(3), m.group(4).strip())
    if cols_raw == '*':
        cols = '*'
    else:
        cols = [c.strip() for c in cols_raw.split(',')]
    return table_name, cols, where

def parse_delete(command):
    m = re.match(r"DELETE FROM (\w+) WHERE (\w+) *= *(.+);", command, re.I)
    if not m:
        print("Error: Invalid DELETE syntax.")
        return None
    return m.group(1), m.group(2), m.group(3).strip()

def parse_update(command):
    m = re.match(r"UPDATE (\w+) SET (.+) WHERE (\w+) *= *(.+);", command, re.I)
    if not m:
        print("Error: Invalid UPDATE syntax.")
        return None
    table_name = m.group(1)
    set_raw = m.group(2)
    where_col = m.group(3)
    where_val = m.group(4).strip()

    updates = {}
    # parse set clauses
    parts = []
    current = ''
    in_quote = False
    for ch in set_raw:
        if ch == "'":
            in_quote = not in_quote
        if ch == ',' and not in_quote:
            parts.append(current.strip())
            current = ''
        else:
            current += ch
    if current:
        parts.append(current.strip())
    for part in parts:
        s = part.split('=')
        if len(s) != 2:
            print("Error: Invalid SET clause.")
            return None
        col = s[0].strip()
        val = s[1].strip()
        updates[col] = val
    return table_name, updates, where_col, where_val

def parse_export(command):
    m = re.match(r"EXPORT TABLE (\w+) TO '(.+)';", command, re.I)
    if not m:
        print("Error: Invalid EXPORT syntax.")
        return None
    return m.group(1), m.group(2)

def safe_getpass(prompt):
    try:
        return getpass.getpass(prompt)
    except (Exception, KeyboardInterrupt):
        # fallback if getpass fails or user interrupts
        print("(Warning: Password input not hidden)")
        return input(prompt)
    

def user_login():
    users = load_users()
    while True:
        print("1. Login")
        print("2. Register")
        print("3. Exit")
        choice = input("Choose option: ").strip()
        if choice == '1':
            username = input("Username: ").strip()
            if username not in users:
                print("User not found.")
                continue
            password = safe_getpass("Password: ")
            if users[username] == hash_password(password):
                print(f"Welcome back, {username}!")
                return username
            else:
                print("Incorrect password.")
        elif choice == '2':
            username = input("Choose username: ").strip()
            if username in users:
                print("User already exists.")
                continue
            password = safe_getpass("Choose password: ")
            password2 = safe_getpass("Confirm password: ")
            if password != password2:
                print("Passwords do not match.")
                continue
            users[username] = hash_password(password)
            save_users(users)
            print("User registered! Please login now.")
        elif choice == '3':
            print("Goodbye!")
            exit()
        else:
            print("Invalid option.")


def main():
    if not os.path.exists(FLAG_FILE):
        user_wants_icon = ask_create_icon()
        if user_wants_icon:
            create_shortcut()
            print("Desktop shortcut created!")
        else:
            print("Desktop shortcut not created.")
        # Create flag file so we don't ask again
        with open(FLAG_FILE, "w") as f:
            f.write("asked")
    clear_screen()
    print("Welcome to MiniDB CLI with Advanced Features!")
    username = user_login()
    db = Database(username)
    print_help()

    while True:
        try:
            command = input(f"{username}@MiniDB> ").strip()
            if not command:
                continue
            command_upper = command.upper()
            if command_upper == "HELP":
                print_help()
            elif command_upper == "EXIT":
                print("Bye!")
                break
            elif command_upper == "LOGOUT":
                print("Logging out...")
                username = user_login()
                db = Database(username)
            elif command_upper.startswith("CREATE TABLE"):
                res = parse_create_table(command)
                if res:
                    table_name, cols, primary_keys, foreign_keys = res
                    db.create_table(table_name, cols, primary_keys, foreign_keys)
            elif command_upper.startswith("DROP TABLE"):
                m = re.match(r"DROP TABLE (\w+);", command_upper)
                if not m:
                    print("Error: Invalid DROP syntax.")
                else:
                    db.drop_table(m.group(1))
            elif command_upper.startswith("INSERT INTO"):
                res = parse_insert(command)
                if res:
                    table_name, vals = res
                    t = db.get_table(table_name)
                    if not t:
                        print(f"Error: Table '{table_name}' not found.")
                    else:
                        t.insert(vals, db)
            elif command_upper.startswith("SELECT"):
                res = parse_select(command)
                if res:
                    table_name, cols, where = res
                    t = db.get_table(table_name)
                    if not t:
                        print(f"Error: Table '{table_name}' not found.")
                    else:
                        t.select_all(cols, where)
            elif command_upper.startswith("DELETE FROM"):
                res = parse_delete(command)
                if res:
                    table_name, col_name, val = res
                    t = db.get_table(table_name)
                    if not t:
                        print(f"Error: Table '{table_name}' not found.")
                    else:
                        t.delete_where(col_name, val)
            elif command_upper.startswith("UPDATE"):
                res = parse_update(command)
                if res:
                    table_name, updates, where_col, where_val = res
                    t = db.get_table(table_name)
                    if not t:
                        print(f"Error: Table '{table_name}' not found.")
                    else:
                        t.update_where(updates, where_col, where_val, db)
            elif command_upper.startswith("EXPORT TABLE"):
                res = parse_export(command)
                if res:
                    table_name, filename = res
                    db.export_table(table_name, filename)
            else:
                print("Unknown command. Type HELP for help.")
        except KeyboardInterrupt:
            print("\nUse EXIT to quit.")
        except Exception as e:
            print("Error:", e)

if __name__ == "__main__":
    main()
