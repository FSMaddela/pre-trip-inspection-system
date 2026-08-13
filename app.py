from flask import (
    Flask,
    render_template,
    request,
    send_from_directory,
    redirect,
    url_for,
    jsonify,
    send_file
)

from werkzeug.utils import secure_filename

import os
import io
from datetime import datetime

import openpyxl
from openpyxl.utils import get_column_letter

from database import (
    get_connection,
    initialize_database
)


app = Flask(__name__)


# ============================================================
# CONFIGURATION
# ============================================================

UPLOAD_FOLDER = "uploads"


ALLOWED_EXTENSIONS = {
    "jpg",
    "jpeg",
    "png",
    "webp"
}


app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER


os.makedirs(
    UPLOAD_FOLDER,
    exist_ok=True
)


# ============================================================
# CHECKLIST
# ============================================================

CHECKLIST = [

    "Belts",
    "Battery",
    "Brakes",
    "Body & Cab",

    "License",
    "Lights",
    "Oil, Engine",
    "OR / CR",
    "Water",
    "Wheels",

    "Windshield (Glass)",

    "Fuel",
    "Fluids",

    "Accessories (Upkeep)",

    "Air (Brakes)",
    "Clutch",

    "Cleanliness",
    "Camera (Dashcam)",
    "Cargo Area",
    "Transmission",
    "Tire Chock",
    "Tools",
    "Tarpaulin",
    "Starling",
    "Speed limiter",
    "Stickers",
    "Steering",
    "Step board",
    "Seat Belts"

]

# ============================================================
# CRITICAL CHECKLIST ITEMS
# ============================================================

CRITICAL_ITEMS = {

    "Battery",
    "Brakes",
    "License",
    "Lights",
    "Oil, Engine",
    "OR / CR",
    "Water",
    "Wheels",
    "Windshield (Glass)",
    "Fluids",
    "Air (Brakes)",
    "Clutch",
    "Transmission",
    "Steering",
    "Seat Belts"

}

# ============================================================
# DATABASE
# ============================================================

initialize_database()


# ============================================================
# FILE VALIDATION
# ============================================================

def allowed_file(filename):

    if "." not in filename:

        return False


    extension = filename.rsplit(
        ".",
        1
    )[1].lower()


    return extension in ALLOWED_EXTENSIONS


# ============================================================
# DRIVER SIDE
# ============================================================

@app.route("/", methods=["GET", "POST"])
def home():


    if request.method == "POST":


        plate = request.form.get("plate")

        driver = request.form.get("driver")

        odometer = request.form.get("odometer")

        remarks = request.form.get("remarks")

        team_leader = request.form.get(
            "team_leader"
        )


        # ----------------------------------------------------
        # BASIC VALIDATION
        # ----------------------------------------------------

        if not plate or not driver or not odometer:

            return """

                <h1>
                    Incomplete Inspection
                </h1>

                <p>
                    Please provide the plate number,
                    driver name, and odometer reading.
                </p>

                <a href="/">
                    Return to inspection
                </a>

            """


        # ----------------------------------------------------
        # CHECKLIST
        # ----------------------------------------------------

        checklist_results = {}


        for index, item_name in enumerate(CHECKLIST):


            condition = request.form.get(
                f"item_{index}"
            )


            if condition not in [

                "OK",
                "Defective",
                "N/A"

            ]:

                return f"""

                    <h1>
                        Incomplete Inspection
                    </h1>

                    <p>
                        Please answer:
                    </p>

                    <h2>
                        {item_name}
                    </h2>

                    <a href="/">
                        Return to inspection
                    </a>

                """


            checklist_results[
                item_name
            ] = condition


        connection = get_connection()

        cursor = connection.cursor()


        try:


            # ------------------------------------------------
            # FIND OR CREATE VEHICLE
            # ------------------------------------------------

            plate = plate.strip().upper()

            cursor.execute("""
                SELECT id
                FROM vehicles
                WHERE plate_number = ?
            """, (plate,))

            vehicle = cursor.fetchone()

            # If the vehicle does not exist yet,
            # automatically register it.
            if vehicle is None:

                cursor.execute("""
                    INSERT INTO vehicles
                    (plate_number)
                    VALUES (?)
                """, (plate,))

                vehicle_id = cursor.lastrowid

            else:

                vehicle_id = vehicle["id"]


            # ------------------------------------------------
            # CREATE DRIVER
            # ------------------------------------------------

            cursor.execute("""
                INSERT INTO drivers
                (name)

                VALUES (?)

            """, (driver,))


            driver_id = cursor.lastrowid


            # ------------------------------------------------
            # CREATE INSPECTION
            # ------------------------------------------------

            cursor.execute("""
                INSERT INTO inspections
                (

                    vehicle_id,

                    driver_id,

                    odometer,

                    remarks,

                    team_leader

                )

                VALUES (?, ?, ?, ?, ?)

            """, (

                vehicle_id,

                driver_id,

                odometer,

                remarks,

                team_leader

            ))


            inspection_id = cursor.lastrowid


            # ------------------------------------------------
            # CHECKLIST ITEMS
            # ------------------------------------------------

            for item_name, condition in checklist_results.items():


                cursor.execute("""
                    INSERT INTO inspection_items
                    (

                        inspection_id,

                        item_name,

                        condition

                    )

                    VALUES (?, ?, ?)

                """, (

                    inspection_id,

                    item_name,

                    condition

                ))


            # ------------------------------------------------
            # DEFECTS
            # ------------------------------------------------

            for index, item_name in enumerate(CHECKLIST):


                condition = checklist_results[
                    item_name
                ]


                if condition != "Defective":

                    continue


                description = request.form.get(
                    f"defect_description_{index}",
                    ""
                )


                severity = request.form.get(
                    f"defect_severity_{index}",
                    "Minor"
                )


                photo = request.files.get(
                    f"defect_photo_{index}"
                )


                photo_filename = None


                # --------------------------------------------
                # SAVE PHOTO
                # --------------------------------------------

                if (
                    photo
                    and
                    photo.filename
                    and
                    allowed_file(
                        photo.filename
                    )
                ):


                    original_filename = secure_filename(
                        photo.filename
                    )


                    photo_filename = (

                        f"inspection_"
                        f"{inspection_id}_"
                        f"item_"
                        f"{index}_"
                        f"{original_filename}"

                    )


                    filepath = os.path.join(

                        app.config[
                            "UPLOAD_FOLDER"
                        ],

                        photo_filename

                    )


                    photo.save(filepath)


                # --------------------------------------------
                # SAVE DEFECT
                # --------------------------------------------

                cursor.execute("""
                    INSERT INTO defects
                    (

                        inspection_id,

                        item_name,

                        description,

                        severity,

                        photo_path

                    )

                    VALUES (?, ?, ?, ?, ?)

                """, (

                    inspection_id,

                    item_name,

                    description,

                    severity,

                    photo_filename

                ))


            connection.commit()


        except Exception as error:


            connection.rollback()

            connection.close()


            return f"""

                <h1>
                    Submission Error
                </h1>

                <p>
                    {error}
                </p>

                <a href="/">
                    Return to inspection
                </a>

            """


        connection.close()


        return redirect(
            url_for(
                "submission_success",
                inspection_id=inspection_id
            )
        )


    return render_template(

        "index.html",

        checklist=CHECKLIST

    )


# ============================================================
# SUCCESS PAGE (separate GET route — prevents duplicate
# submissions if the driver refreshes)
# ============================================================

@app.route("/success/<int:inspection_id>")
def submission_success(inspection_id):

    connection = get_connection()
    cursor = connection.cursor()

    cursor.execute("""

        SELECT

            vehicles.plate_number,

            drivers.name AS driver_name

        FROM inspections

        JOIN vehicles
            ON inspections.vehicle_id = vehicles.id

        JOIN drivers
            ON inspections.driver_id = drivers.id

        WHERE inspections.id = ?

    """, (inspection_id,))

    result = cursor.fetchone()

    connection.close()

    if result is None:
        return "Inspection not found", 404

    return render_template(
        "success.html",
        inspection_id=inspection_id,
        plate=result["plate_number"],
        driver=result["driver_name"]
    )


# ============================================================
# SUPERVISOR DASHBOARD
# ============================================================

@app.route("/supervisor")
def supervisor():


    connection = get_connection()

    cursor = connection.cursor()


    search = request.args.get(
        "search",
        ""
    ).strip()


    plate = request.args.get(
        "plate",
        ""
    ).strip()


    status = request.args.get(
        "status",
        ""
    ).strip()


    query = """

    SELECT

        inspections.id,

        vehicles.plate_number,

        drivers.name AS driver_name,

        inspections.odometer,

        inspections.inspection_date,

        inspections.status,

        inspections.team_leader,

        inspections.supervisor_name,

        inspections.supervisor_date,

        (

            SELECT COUNT(*)

            FROM defects

            WHERE defects.inspection_id = inspections.id

            AND defects.item_name IN (
                "Battery",
                "Brakes",
                "License",
                "Lights",
                "Oil, Engine",
                "OR / CR",
                "Water",
                "Wheels",
                "Windshield (Glass)",
                "Fluids",
                "Air (Brakes)",
                "Clutch",
                "Transmission",
                "Steering",
                "Seat Belts"
            )

        ) AS critical_defect_count

    FROM inspections

    JOIN vehicles

        ON inspections.vehicle_id =
           vehicles.id

    JOIN drivers

        ON inspections.driver_id =
           drivers.id

    WHERE 1 = 1

    """


    parameters = []


    # --------------------------------------------------------
    # SEARCH
    # --------------------------------------------------------

    if search:


        query += """

            AND (

                vehicles.plate_number LIKE ?

                OR

                drivers.name LIKE ?

            )

        """


        search_value = f"%{search}%"


        parameters.extend([

            search_value,

            search_value

        ])


    # --------------------------------------------------------
    # PLATE FILTER
    # --------------------------------------------------------

    if plate:


        query += """

            AND vehicles.plate_number = ?

        """


        parameters.append(plate)


    # --------------------------------------------------------
    # STATUS FILTER
    # --------------------------------------------------------

    if status:


        query += """

            AND inspections.status = ?

        """


        parameters.append(status)


    query += """

        ORDER BY
            inspections.inspection_date DESC

    """


    cursor.execute(

        query,

        parameters

    )


    inspections = cursor.fetchall()


    # --------------------------------------------------------
    # VEHICLES
    # --------------------------------------------------------

    cursor.execute("""

        SELECT plate_number

        FROM vehicles

        ORDER BY plate_number

    """)


    plates = cursor.fetchall()


    connection.close()


    return render_template(

        "supervisor.html",

        inspections=inspections,

        plates=plates,

        search=search,

        selected_plate=plate,

        selected_status=status

    )


# ============================================================
# SUPERVISOR INSPECTION DETAIL
# ============================================================

@app.route(
    "/supervisor/inspection/<int:inspection_id>"
)
def inspection_detail(inspection_id):


    connection = get_connection()

    cursor = connection.cursor()


    # --------------------------------------------------------
    # INSPECTION
    # --------------------------------------------------------

    cursor.execute("""

        SELECT

            inspections.id,

            vehicles.plate_number,

            drivers.name AS driver_name,

            inspections.odometer,

            inspections.remarks,

            inspections.team_leader,

            inspections.inspection_date,

            inspections.status,

            inspections.supervisor_name,

            inspections.supervisor_remarks,

            inspections.supervisor_date

        FROM inspections

        JOIN vehicles

            ON inspections.vehicle_id =
               vehicles.id

        JOIN drivers

            ON inspections.driver_id =
               drivers.id

        WHERE inspections.id = ?

    """, (inspection_id,))


    inspection = cursor.fetchone()


    if inspection is None:


        connection.close()


        return """

            <h1>
                Inspection Not Found
            </h1>

            <a href="/supervisor">
                Back to Dashboard
            </a>

        """


    # --------------------------------------------------------
    # CHECKLIST
    # --------------------------------------------------------

    cursor.execute("""

        SELECT

            item_name,

            condition

        FROM inspection_items

        WHERE inspection_id = ?

        ORDER BY id

    """, (inspection_id,))


    items = cursor.fetchall()


    # --------------------------------------------------------
    # DEFECTS
    # --------------------------------------------------------

    cursor.execute("""

        SELECT

            item_name,

            description,

            severity,

            photo_path

        FROM defects

        WHERE inspection_id = ?

        ORDER BY id

    """, (inspection_id,))


    defects = cursor.fetchall()


    connection.close()


    return render_template(

        "inspection_detail.html",

        inspection=inspection,

        items=items,

        defects=defects

    )


# ============================================================
# SUPERVISOR ACKNOWLEDGMENT
# ============================================================

@app.route(
    "/supervisor/inspection/<int:inspection_id>/review",
    methods=["POST"]
)
def review_inspection(inspection_id):


    action = request.form.get(
        "action"
    )


    supervisor_name = request.form.get(
        "supervisor_name"
    )


    supervisor_remarks = request.form.get(
        "supervisor_remarks"
    )


    if not supervisor_name:


        return """

            <h1>
                Supervisor Name Required
            </h1>

            <p>
                Please enter your name before
                reviewing the inspection.
            </p>

            <a href="/supervisor">
                Back to Dashboard
            </a>

        """


    # --------------------------------------------------------
    # DETERMINE STATUS
    # --------------------------------------------------------

    if action == "acknowledge":

        new_status = "Verified"


    elif action == "return":

        new_status = "Requires Correction"


    else:

        return """

            <h1>
                Invalid Review
            </h1>

            <a href="/supervisor">
                Back to Dashboard
            </a>

        """


    connection = get_connection()

    cursor = connection.cursor()


    cursor.execute("""

        UPDATE inspections

        SET

            status = ?,

            supervisor_name = ?,

            supervisor_remarks = ?,

            supervisor_date =
                CURRENT_TIMESTAMP

        WHERE id = ?

    """, (

        new_status,

        supervisor_name,

        supervisor_remarks,

        inspection_id

    ))


    connection.commit()

    connection.close()


    return redirect(

        url_for(

            "inspection_detail",

            inspection_id=inspection_id

        )

    )


# ============================================================
# INSPECTION STATUS (used for live polling on success.html)
# ============================================================

@app.route("/inspection_status/<int:inspection_id>")
def inspection_status(inspection_id):

    connection = get_connection()
    cursor = connection.cursor()

    cursor.execute("""

        SELECT

            status,

            supervisor_name,

            supervisor_remarks

        FROM inspections

        WHERE id = ?

    """, (inspection_id,))

    inspection = cursor.fetchone()

    connection.close()

    if inspection is None:

        return jsonify({
            "found": False
        })

    return jsonify({
        "found": True,
        "status": inspection["status"],
        "supervisor_name": inspection["supervisor_name"],
        "supervisor_remarks": inspection["supervisor_remarks"]
    })


# ============================================================
# EXPORT INSPECTIONS TO EXCEL
# ============================================================

@app.route("/supervisor/export")
def export_inspections():

    connection = get_connection()
    cursor = connection.cursor()

    cursor.execute("""

        SELECT

            inspections.id,

            vehicles.plate_number,

            drivers.name AS driver_name,

            inspections.odometer,

            inspections.inspection_date,

            inspections.status,

            inspections.team_leader,

            inspections.supervisor_name,

            inspections.supervisor_date,

            inspections.remarks

        FROM inspections

        JOIN vehicles
            ON inspections.vehicle_id = vehicles.id

        JOIN drivers
            ON inspections.driver_id = drivers.id

        ORDER BY inspections.inspection_date DESC

    """)

    rows = cursor.fetchall()
    connection.close()

    # --------------------------------------------------------
    # BUILD THE EXCEL FILE IN MEMORY
    # --------------------------------------------------------

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Inspections"

    headers = [
        "Inspection ID",
        "Plate Number",
        "Driver",
        "Odometer",
        "Inspection Date",
        "Status",
        "Team Leader (Driver-Submitted)",
        "Reviewed By",
        "Review Date",
        "Remarks"
    ]

    sheet.append(headers)

    for row in rows:
        sheet.append([
            row["id"],
            row["plate_number"],
            row["driver_name"],
            row["odometer"],
            row["inspection_date"],
            row["status"],
            row["team_leader"],
            row["supervisor_name"],
            row["supervisor_date"],
            row["remarks"]
        ])

    # Auto-fit column widths roughly
    for index, header in enumerate(headers, start=1):
        column_letter = get_column_letter(index)
        sheet.column_dimensions[column_letter].width = max(
            len(str(header)) + 4,
            18
        )

    # --------------------------------------------------------
    # SEND AS A DOWNLOADABLE FILE
    # --------------------------------------------------------

    file_stream = io.BytesIO()
    workbook.save(file_stream)
    file_stream.seek(0)

    # Timestamped filename so repeat exports don't collide
    filename = (
        "pretrip_inspections_"
        + datetime.now().strftime("%Y%m%d_%H%M")
        + ".xlsx"
    )

    return send_file(
        file_stream,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-officedocument"
            ".spreadsheetml.sheet"
        )
    )


# ============================================================
# PHOTO SERVER
# ============================================================

@app.route("/uploads/<path:filename>")
def uploaded_file(filename):

    # Handle older records that stored:
    # uploads/filename.jpg

    if filename.startswith("uploads/"):
        filename = filename[len("uploads/"):]

    return send_from_directory(
        os.path.join(
            app.root_path,
            app.config["UPLOAD_FOLDER"]
        ),
        filename
    )


# ============================================================
# SUPERVISOR DELETE
# ============================================================

@app.route(
    "/supervisor/inspection/<int:inspection_id>/delete",
    methods=["POST"]
)
def delete_inspection(inspection_id):

    connection = get_connection()
    cursor = connection.cursor()

    try:

        # Delete checklist items
        cursor.execute("""
            DELETE FROM inspection_items
            WHERE inspection_id = ?
        """, (inspection_id,))

        # Delete defects
        cursor.execute("""
            DELETE FROM defects
            WHERE inspection_id = ?
        """, (inspection_id,))

        # Delete the inspection itself
        cursor.execute("""
            DELETE FROM inspections
            WHERE id = ?
        """, (inspection_id,))

        connection.commit()

    except Exception as error:

        connection.rollback()
        connection.close()

        return f"""
        <h1>Delete Failed</h1>

        <p>{error}</p>

        <a href="/supervisor">
            Back to Dashboard
        </a>
        """

    connection.close()

    return redirect(
        url_for("supervisor")
    )


# ============================================================
# START
# ============================================================

if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=5000,
        debug=True,
        threaded=True
    )