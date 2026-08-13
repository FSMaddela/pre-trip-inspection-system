import sqlite3
import os


DATABASE = os.path.join(
    os.path.dirname(__file__),
    "pretrip.db"
)


def get_connection():

    connection = sqlite3.connect(DATABASE)

    connection.row_factory = sqlite3.Row

    return connection


def initialize_database():

    connection = get_connection()

    cursor = connection.cursor()


    # ========================================================
    # VEHICLES
    # ========================================================

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS vehicles (

            id INTEGER PRIMARY KEY AUTOINCREMENT,

            plate_number TEXT UNIQUE NOT NULL

        )
    """)


    # ========================================================
    # DRIVERS
    # ========================================================

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS drivers (

            id INTEGER PRIMARY KEY AUTOINCREMENT,

            name TEXT NOT NULL

        )
    """)


    # ========================================================
    # INSPECTIONS
    # ========================================================

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS inspections (

            id INTEGER PRIMARY KEY AUTOINCREMENT,

            vehicle_id INTEGER NOT NULL,

            driver_id INTEGER NOT NULL,

            odometer TEXT,

            remarks TEXT,

            team_leader TEXT,

            inspection_date DATETIME
                DEFAULT CURRENT_TIMESTAMP,

            status TEXT
                DEFAULT 'Pending',

            supervisor_name TEXT,

            supervisor_remarks TEXT,

            supervisor_date DATETIME,

            FOREIGN KEY (vehicle_id)
                REFERENCES vehicles(id),

            FOREIGN KEY (driver_id)
                REFERENCES drivers(id)

        )
    """)


    # ========================================================
    # INSPECTION ITEMS
    # ========================================================

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS inspection_items (

            id INTEGER PRIMARY KEY AUTOINCREMENT,

            inspection_id INTEGER NOT NULL,

            item_name TEXT NOT NULL,

            condition TEXT NOT NULL,

            FOREIGN KEY (inspection_id)
                REFERENCES inspections(id)

        )
    """)


    # ========================================================
    # DEFECTS
    # ========================================================

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS defects (

            id INTEGER PRIMARY KEY AUTOINCREMENT,

            inspection_id INTEGER NOT NULL,

            item_name TEXT NOT NULL,

            description TEXT,

            severity TEXT,

            photo_path TEXT,

            FOREIGN KEY (inspection_id)
                REFERENCES inspections(id)

        )
    """)


    # ========================================================
    # SAMPLE VEHICLES
    # ========================================================

    sample_vehicles = [

        "NTO339",

        "PSQ254",

        "PIT686",

        "PIT767"

    ]


    for plate in sample_vehicles:

        cursor.execute("""
            INSERT OR IGNORE INTO vehicles
            (plate_number)
            VALUES (?)
        """, (plate,))


    connection.commit()

    connection.close()