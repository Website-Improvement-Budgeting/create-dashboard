import os
import hmac
import hashlib
import secrets
import threading
import time
import refresh_budget_harian as nrm_refresh
import integrated_refresh as integrated
import snapshot_budget_bulanan as snapshot_bulanan
import refresh_tren_pnl as tren_pnl
from refresh_master_data import MasterError
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from flask import send_file

import bcrypt
import psycopg2

from dotenv import load_dotenv
from flask import Flask, flash, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

from database import get_db_connection

from flask import request, jsonify, session
from psycopg2.extras import RealDictCursor
from approval_engine_silog import execute_approval, budget_plan, ApprovalEngineError

# konfigurasi aplikasi
load_dotenv()

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("FLASK_SECRET_KEY")

if not app.config["SECRET_KEY"]:
    raise RuntimeError("FLASK_SECRET_KEY belum diatur di .env")


# verifikasi password akun
def verify_password(input_password, stored_password):

    if not isinstance(stored_password, str):
        return False

    # password dengan hash werkzeug
    if stored_password.startswith(("scrypt:", "pbkdf2:")):
        return check_password_hash(stored_password, input_password)

    # password dengan hash bcrypt
    if stored_password.startswith(("$2a$", "$2b$", "$2y$")):
        try:
            return bcrypt.checkpw(
                input_password.encode("utf-8"),
                stored_password.encode("utf-8")
            )
        except ValueError:
            return False

    # dukungan password plaintext dari data pengujian lama
    return hmac.compare_digest(input_password, stored_password)



# ringkasan budget sesuai biro, tahun, dan entity
def get_pengusul_budget_summary(user_id, budget_year, entity_id=None):

    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    COALESCE(SUM(bm.current_budget), 0),
                    COALESCE(SUM(bm.consumable_budget), 0),
                    COALESCE(SUM(bm.consumed_budget), 0),
                    COALESCE(SUM(bm.available_amount), 0)

                FROM public.budget_master AS bm

                JOIN public.biro AS b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id

                WHERE b.biro_code = (
                    SELECT b_user.biro_code

                    FROM public.users AS u

                    JOIN public.biro AS b_user
                        ON u.biro_id = b_user.biro_id
                       AND u.entity_id = b_user.entity_id

                    WHERE u.user_id = %s
                      AND u.role = 'Pengusul'
                )

                AND bm.budget_year = %s

                AND (%s::integer IS NULL OR bm.entity_id = %s)
                """,
                (
                    user_id,
                    budget_year,
                    entity_id,
                    entity_id
                )
            )

            current, consumable, consumed, available = cursor.fetchone()

        return {
            "current_budget": current,
            "consumable_budget": consumable,
            "consumed_budget": consumed,
            "available_amount": available
        }

    finally:
        conn.close()


# mengambil periode tahun berdasarkan kode biro lintas entity
def get_budget_years(user_id):

    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT DISTINCT bm.budget_year

                FROM public.budget_master AS bm

                JOIN public.biro AS b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id

                WHERE b.biro_code = (
                    SELECT b_user.biro_code

                    FROM public.users AS u

                    JOIN public.biro AS b_user
                        ON u.biro_id = b_user.biro_id
                       AND u.entity_id = b_user.entity_id

                    WHERE u.user_id = %s
                      AND u.role = 'Pengusul'
                )

                AND bm.budget_year IS NOT NULL

                ORDER BY bm.budget_year DESC
                """,
                (user_id,)
            )

            return [row[0] for row in cursor.fetchall()]

    finally:
        conn.close()


# grafik penggunaan per commitment item
def get_pengusul_commitment_chart(user_id, budget_year, entity_id=None):

    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:

            # cari kolom nama commitment item yang tersedia
            cursor.execute(
                """
                SELECT column_name
                FROM information_schema.columns
                WHERE table_schema = 'public'
                  AND table_name = 'commitment_item'
                """
            )

            available_columns = {
                row[0]
                for row in cursor.fetchall()
            }

            # pilih nama kolom yang tersedia dalam database
            if "commitment_item_name" in available_columns:
                name_expression = "ci.commitment_item_name"

            elif "ci_name" in available_columns:
                name_expression = "ci.ci_name"

            elif "description" in available_columns:
                name_expression = "ci.description"

            elif "commitment_item_description" in available_columns:
                name_expression = "ci.commitment_item_description"

            else:
                name_expression = "''"

            query = f"""
                SELECT
                    ci.commitment_item_code,
                    {name_expression} AS commitment_item_name,
                    COALESCE(
                        SUM(bm.consumed_budget),
                        0
                    ) AS total_consumed

                FROM public.budget_master AS bm

                JOIN public.biro AS b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id

                JOIN public.commitment_item AS ci
                    ON bm.commitment_item_id = ci.commitment_item_id

                WHERE b.biro_code = (
                    SELECT b_user.biro_code

                    FROM public.users AS u

                    JOIN public.biro AS b_user
                        ON u.biro_id = b_user.biro_id
                       AND u.entity_id = b_user.entity_id

                    WHERE u.user_id = %s
                      AND u.role = 'Pengusul'
                )

                AND bm.budget_year = %s

                AND (
                    %s::integer IS NULL
                    OR bm.entity_id = %s
                )

                GROUP BY
                ci.commitment_item_id,
                    ci.commitment_item_code

                ORDER BY total_consumed DESC
                LIMIT 10
            """

            cursor.execute(
                query,
                (
                    user_id,
                    budget_year,
                    entity_id,
                    entity_id
                )
            )

            rows = cursor.fetchall()

        return [
            {
                "label": str(code),
                "name": str(name or ""),
                "amount": float(amount)
            }
            for code, name, amount in rows
        ]

    finally:
        conn.close()


# halaman login
@app.route("/", methods=["GET", "POST"])
def login():

    if request.method == "GET":
        return render_template("login.html")

    username = request.form.get("username", "").strip()
    password = request.form.get("password", "")

    if not username or not password:
        flash("Username dan password wajib diisi", "danger")
        return redirect(url_for("login"))

    conn = None

    try:
        conn = get_db_connection()

        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    user_id,
                    username,
                    password,
                    role,
                    entity_id,
                    biro_id

                FROM public.users

                WHERE LOWER(username) = LOWER(%s)
                LIMIT 1
                """,
                (username,)
            )

            user = cursor.fetchone()

        if not user or not verify_password(password, user[2]):
            flash("Username atau password tidak sesuai", "danger")
            return redirect(url_for("login"))

        user_id, db_username, _, role, entity_id, biro_id = user

        if role not in ("Pengusul", "Approval"):
            flash("Role pengguna tidak dikenali", "danger")
            return redirect(url_for("login"))

        if role == "Pengusul":

            if entity_id is None or biro_id is None:
                flash("Identitas Biro belum tersedia", "danger")
                return redirect(url_for("login"))

            # validasi relasi biro akun sebelum masuk ke website
            with conn.cursor() as cursor:
                cursor.execute(
                    """
                    SELECT 1
                    FROM public.biro
                    WHERE biro_id = %s
                      AND entity_id = %s
                    """,
                    (biro_id, entity_id)
                )

                if cursor.fetchone() is None:
                    flash("Identitas Biro tidak ditemukan", "danger")
                    return redirect(url_for("login"))

        # simpan session pengguna
        session.clear()

        session.update({
            "user_id": user_id,
            "username": db_username,
            "role": role,
            "entity_id": entity_id,
            "biro_id": biro_id
        })

    except psycopg2.Error:
        app.logger.exception("Gagal melakukan login")
        flash("Login gagal diproses", "danger")
        return redirect(url_for("login"))

    finally:
        if conn is not None:
            conn.close()

    # pengusul masuk ke profil, approval masuk ke dashboard
    if role == "Pengusul":
        return redirect(url_for("profil"))

    if role == "Approval":
        return redirect(url_for("profil_approval"))

    return redirect(url_for("login"))


# registrasi akun approval
@app.route("/register-approval", methods=["GET", "POST"])
def register_approval():

    if request.method == "GET":
        return render_template("register_approval.html")

    username = request.form.get("username", "").strip()
    password = request.form.get("password", "")
    confirm_password = request.form.get("confirm_password", "")
    approval_code = request.form.get("approval_code", "")

    if not username or len(username) > 255:
        flash("Username wajib diisi dan maksimal 255 karakter", "danger")
        return redirect(url_for("register_approval"))

    if len(password) < 8:
        flash("Password minimal 8 karakter", "danger")
        return redirect(url_for("register_approval"))

    if password != confirm_password:
        flash("Konfirmasi password tidak sesuai", "danger")
        return redirect(url_for("register_approval"))

    # validasi kode registrasi approval
    valid_code = os.getenv("APPROVAL_CODE")

    if not valid_code:
        raise RuntimeError("APPROVAL_CODE belum diatur di .env")

    if not hmac.compare_digest(approval_code, valid_code):
        flash("Kode Approval tidak sesuai", "danger")
        return redirect(url_for("register_approval"))

    conn = None

    try:
        conn = get_db_connection()

        with conn:
            with conn.cursor() as cursor:

                # cek username yang sudah terdaftar
                cursor.execute(
                    """
                    SELECT 1

                    FROM public.users

                    WHERE LOWER(username) = LOWER(%s)
                    LIMIT 1
                    """,
                    (username,)
                )

                if cursor.fetchone():
                    flash("Username sudah digunakan", "danger")
                    return redirect(url_for("register_approval"))

                # simpan akun approval baru
                cursor.execute(
                    """
                    INSERT INTO public.users (
                        username,
                        password,
                        role,
                        entity_id,
                        biro_id
                    )

                    VALUES (%s, %s, 'Approval', NULL, NULL)
                    """,
                    (
                        username,
                        generate_password_hash(password)
                    )
                )

        flash("Registrasi berhasil! Silakan login.", "success")
        return redirect(url_for("login"))

    except psycopg2.errors.UniqueViolation:
        flash("Username sudah digunakan", "danger")
        return redirect(url_for("register_approval"))

    except psycopg2.Error:
        app.logger.exception("Registrasi approval gagal")
        flash("Registrasi gagal diproses", "danger")
        return redirect(url_for("register_approval"))

    finally:
        if conn is not None:
            conn.close()


# halaman profil pengusul
@app.route("/profil")
def profil():

    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))

    if session.get("role") != "Pengusul":
        return redirect(url_for("dashboard"))

    conn = None

    try:
        conn = get_db_connection()

        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    u.username,
                    u.role,
                    b.biro_code,
                    b.biro_name

                FROM public.users AS u

                JOIN public.biro AS b
                    ON u.biro_id = b.biro_id
                   AND u.entity_id = b.entity_id

                WHERE u.user_id = %s
                  AND u.role = 'Pengusul'
                """,
                (session["user_id"],)
            )

            result = cursor.fetchone()

        if result is None:
            session.clear()
            flash("Akun Pengusul tidak ditemukan", "danger")
            return redirect(url_for("login"))

        user = {
            "username": result[0],
            "role": result[1],
            "biro_code": result[2],
            "biro_name": result[3]
        }

        return render_template(
            "profil_pengusul.html",
            user=user
        )

    except psycopg2.Error:
        app.logger.exception("Gagal mengambil profil pengusul")
        flash("Data profil gagal dimuat", "danger")
        return redirect(url_for("dashboard"))

    finally:
        if conn is not None:
            conn.close()


# ubah password pengusul
@app.route("/ubah-password", methods=["POST"])
def ubah_password():

    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))

    if session.get("role") != "Pengusul":
        return redirect(url_for("dashboard"))

    password_lama = request.form.get("password_lama", "")
    password_baru = request.form.get("password_baru", "")
    konfirmasi = request.form.get("konfirmasi_password", "")

    if not password_lama or not password_baru or not konfirmasi:
        flash("Semua kolom password wajib diisi", "danger")
        return redirect(url_for("profil"))

    if len(password_baru) < 8:
        flash("Password baru minimal 8 karakter", "danger")
        return redirect(url_for("profil"))

    if password_baru != konfirmasi:
        flash("Konfirmasi password baru tidak sesuai", "danger")
        return redirect(url_for("profil"))

    if password_baru == password_lama:
        flash("Password baru harus berbeda dari password lama", "danger")
        return redirect(url_for("profil"))

    conn = None

    try:
        conn = get_db_connection()

        with conn:
            with conn.cursor() as cursor:

                cursor.execute(
                    """
                    SELECT password

                    FROM public.users

                    WHERE user_id = %s
                      AND role = 'Pengusul'

                    FOR UPDATE
                    """,
                    (session["user_id"],)
                )

                result = cursor.fetchone()

                if not result or not verify_password(
                    password_lama,
                    result[0]
                ):
                    flash("Password lama tidak sesuai", "danger")
                    return redirect(url_for("profil"))

                # simpan password baru
                cursor.execute(
                    """
                    UPDATE public.users
                    SET password = %s
                    WHERE user_id = %s
                      AND role = 'Pengusul'
                    """,
                    (
                        generate_password_hash(password_baru),
                        session["user_id"]
                    )
                )

        flash("Password berhasil diperbarui", "success")
        return redirect(url_for("profil"))

    except psycopg2.Error:
        app.logger.exception("Gagal mengubah password")
        flash("Password gagal diperbarui", "danger")
        return redirect(url_for("profil"))

    finally:
        if conn is not None:
            conn.close()



# mengambil daftar entity yang dimiliki biro pengusul
def get_pengusul_entity_options(user_id):

    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT DISTINCT
                    ue.entity_id,
                    ue.unit_entity

                FROM public.biro AS b

                JOIN public.unit_entity AS ue
                    ON b.entity_id = ue.entity_id

                WHERE b.biro_code = (
                    SELECT b_user.biro_code

                    FROM public.users AS u

                    JOIN public.biro AS b_user
                        ON u.biro_id = b_user.biro_id
                       AND u.entity_id = b_user.entity_id

                    WHERE u.user_id = %s
                      AND u.role = 'Pengusul'
                )

                ORDER BY ue.unit_entity
                """,
                (user_id,)
            )

            rows = cursor.fetchall()

        return [
            {
                "entity_id": row[0],
                "unit_entity": row[1]
            }
            for row in rows
        ]

    finally:
        conn.close()



# mengambil lima commitment item dengan penggunaan terbesar
def get_pengusul_top5_details(user_id, budget_year, entity_id=None):

    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:

            # membaca nama kolom pada tabel commitment item
            cursor.execute(
                """
                SELECT column_name
                FROM information_schema.columns
                WHERE table_schema = 'public'
                  AND table_name = 'commitment_item'
                """
            )

            columns = {row[0] for row in cursor.fetchall()}

            # memilih kolom nama yang tersedia
            name_candidates = [
                "commitment_item_name",
                "ci_name",
                "description",
                "commitment_item_description"
            ]

            name_column = next(
                (col for col in name_candidates if col in columns),
                None
            )

            # nama kolom hanya dipilih dari daftar tetap di atas
            if name_column:
                name_expression = f"MAX(ci.{name_column})"
            else:
                name_expression = "''::text"

            cursor.execute(
                f"""
                SELECT
                    ci.commitment_item_code,
                    {name_expression} AS commitment_item_name,
                    COALESCE(SUM(bm.consumable_budget), 0) AS consumable,
                    COALESCE(SUM(bm.consumed_budget), 0) AS consumed,
                    COALESCE(SUM(bm.available_amount), 0) AS available

                FROM public.budget_master bm

                JOIN public.biro b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id

                JOIN public.commitment_item ci
                    ON bm.commitment_item_id = ci.commitment_item_id

                WHERE b.biro_code = (
                    SELECT user_biro.biro_code

                    FROM public.users u

                    JOIN public.biro user_biro
                        ON u.biro_id = user_biro.biro_id
                       AND u.entity_id = user_biro.entity_id

                    WHERE u.user_id = %s
                      AND u.role = 'Pengusul'
                )

                AND bm.budget_year = %s

                AND (
                    %s::integer IS NULL
                    OR bm.entity_id = %s
                )

                GROUP BY ci.commitment_item_code

                ORDER BY consumed DESC, ci.commitment_item_code
                LIMIT 5
                """,
                (
                    user_id,
                    budget_year,
                    entity_id,
                    entity_id
                )
            )

            rows = cursor.fetchall()

        return [
            {
                "commitment_item_code": str(code),
                "commitment_item_name": str(name or ""),
                "consumable_budget": consumable,
                "consumed_budget": consumed,
                "available_amount": available
            }
            for code, name, consumable, consumed, available in rows
        ]

    finally:
        conn.close()



# mengambil seluruh detail budget pengusul berdasarkan biro, tahun, unit entity
def get_pengusul_budget_detail(user_id, budget_year, entity_id=None):

    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    ci.commitment_item_code,

                    COALESCE(
                        NULLIF(TRIM(ci.commitment_item_name), ''),
                        'Nama belum tersedia'
                    ) AS commitment_item_name,

                    ue.entity_id,
                    ue.unit_entity,

                    COALESCE(
                        SUM(bm.current_budget), 0
                    ) AS current_budget,

                    COALESCE(
                        SUM(bm.consumable_budget), 0
                    ) AS consumable_budget,

                    COALESCE(
                        SUM(bm.consumed_budget), 0
                    ) AS consumed_budget,

                    COALESCE(
                        SUM(bm.available_amount), 0
                    ) AS available_amount,

                    CASE
                        WHEN SUM(
                            COALESCE(bm.consumable_budget, 0)
                        ) > 0
                        THEN ROUND(
                            SUM(COALESCE(bm.consumed_budget, 0))
                            * 100.0
                            / NULLIF(
                                SUM(COALESCE(bm.consumable_budget, 0)),
                                0
                            ),
                            1
                        )
                        ELSE NULL
                    END AS utilization

                FROM public.budget_master AS bm

                JOIN public.biro AS b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id

                JOIN public.commitment_item AS ci
                    ON bm.commitment_item_id = ci.commitment_item_id

                JOIN public.unit_entity AS ue
                    ON bm.entity_id = ue.entity_id

                WHERE b.biro_code = (
                    SELECT b_user.biro_code
                    FROM public.users AS u

                    JOIN public.biro AS b_user
                        ON u.biro_id = b_user.biro_id
                       AND u.entity_id = b_user.entity_id

                    WHERE u.user_id = %s
                      AND u.role = 'Pengusul'
                )

                AND bm.budget_year = %s

                AND (
                    %s::integer IS NULL
                    OR bm.entity_id = %s
                )

                GROUP BY
                    ci.commitment_item_id,
                    ci.commitment_item_code,
                    ci.commitment_item_name,
                    ue.entity_id,
                    ue.unit_entity

                ORDER BY
                    utilization DESC NULLS LAST,
                    consumed_budget DESC,
                    ci.commitment_item_code ASC,
                    ue.unit_entity ASC
                """,
                (
                    user_id,
                    budget_year,
                    entity_id,
                    entity_id
                )
            )

            rows = cursor.fetchall()

        budget_details = []

        for row in rows:
            (
                ci_code,
                ci_name,
                entity_id_result,
                unit_entity,
                current,
                consumable,
                consumed,
                available,
                utilization
            ) = row

            budget_details.append({
                "commitment_item_code": str(ci_code),
                "commitment_item_name": str(ci_name),
                "entity_id": entity_id_result,
                "unit_entity": str(unit_entity),
                "current_budget": current,
                "consumable_budget": consumable,
                "consumed_budget": consumed,
                "available_amount": available,
                "utilization": (
                    float(utilization)
                    if utilization is not None
                    else None
                )
            })

        return budget_details

    finally:
        conn.close()


# =========================================================
# DASHBOARD BUDGETING APPROVAL - DATA NRM
# Fungsi terpisah, tidak mengubah fungsi Pengusul
# =========================================================

def get_approval_budget_options():

    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:

            cursor.execute("""
                SELECT DISTINCT budget_year
                FROM public.budget_master
                WHERE budget_year IS NOT NULL
                ORDER BY budget_year DESC
            """)
            years = [row[0] for row in cursor.fetchall()]

            cursor.execute("""
                SELECT entity_id, unit_entity
                FROM public.unit_entity
                ORDER BY unit_entity
            """)
            entities = [
                {"id": row[0], "name": row[1]}
                for row in cursor.fetchall()
            ]

            cursor.execute("""
                SELECT DISTINCT
                    b.biro_id,
                    b.entity_id,
                    b.biro_code,
                    b.biro_name,
                    ue.unit_entity
                FROM public.biro b
                LEFT JOIN public.unit_entity ue
                    ON b.entity_id = ue.entity_id
                ORDER BY ue.unit_entity, b.biro_code
            """)
            biros = [
                {
                    "id": row[0],
                    "entity_id": row[1],
                    "code": row[2],
                    "name": row[3],
                    "entity": row[4]
                }
                for row in cursor.fetchall()
            ]

            cursor.execute("""
                SELECT DISTINCT
                    funds_center_id,
                    funds_center_code
                FROM public.funds_center
                WHERE funds_center_id IS NOT NULL
                ORDER BY funds_center_code
            """)
            funds_centers = [
                {"id": row[0], "code": row[1]}
                for row in cursor.fetchall()
            ]

            cursor.execute("""
                SELECT
                    commitment_item_id,
                    commitment_item_code,
                    commitment_item_name
                FROM public.commitment_item
                ORDER BY commitment_item_code
            """)
            commitment_items = [
                {"id": row[0], "code": row[1], "name": row[2]}
                for row in cursor.fetchall()
            ]

        return {
            "years": years,
            "entities": entities,
            "biros": biros,
            "funds_centers": funds_centers,
            "commitment_items": commitment_items
        }

    finally:
        conn.close()


def get_approval_budget_data(
    budget_year,
    budget_scope="all",
    entity_id="all",
    funds_center_id="all",
    commitment_item_id="all",
    biro_id="all"
):
    """
    Mengambil ringkasan dan analisis budget Approval.
    Agregasi disediakan untuk Entity, Biro, Funds Center, dan Commitment Item.
    Seluruh agregasi mengikuti filter tahun, scope, entity, funds center, CI, dan biro.
    """
    conn = get_db_connection()

    try:
        with conn.cursor() as cursor:
            where_sql = """
                WHERE bm.budget_year = %s
                  AND (%s = 'all' OR bm.budget_scope = %s)
                  AND (%s = 'all' OR bm.entity_id::text = %s)
                  AND (%s = 'all' OR bm.funds_center_id::text = %s)
                  AND (%s = 'all' OR bm.commitment_item_id::text = %s)
                  AND (%s = 'all' OR bm.biro_id::text = %s)
            """
            params = (
                budget_year,
                budget_scope, budget_scope,
                entity_id, entity_id,
                funds_center_id, funds_center_id,
                commitment_item_id, commitment_item_id,
                biro_id, biro_id
            )

            # -------------------------------------------------
            # 1. KPI SUMMARY
            # -------------------------------------------------
            cursor.execute(f"""
                SELECT
                    COALESCE(SUM(bm.current_budget), 0),
                    COALESCE(SUM(bm.consumable_budget), 0),
                    COALESCE(SUM(bm.consumed_budget), 0),
                    COALESCE(SUM(bm.available_amount), 0),
                    COALESCE(
                        SUM(bm.current_budget - bm.consumable_budget), 0
                    ),
                    COUNT(*)
                FROM public.budget_master bm
                {where_sql}
            """, params)

            row = cursor.fetchone()
            summary = {
                "current_budget": float(row[0] or 0),
                "consumable_budget": float(row[1] or 0),
                "consumed_budget": float(row[2] or 0),
                "available_amount": float(row[3] or 0),
                "approval_hold": float(row[4] or 0),
                "total_records": row[5] or 0
            }

            # -------------------------------------------------
            # 2. RINGKASAN BERDASARKAN BUDGET SCOPE
            # -------------------------------------------------
            cursor.execute(f"""
                SELECT
                    bm.budget_scope,
                    COUNT(*),
                    COALESCE(SUM(bm.current_budget), 0),
                    COALESCE(SUM(bm.consumable_budget), 0),
                    COALESCE(SUM(bm.consumed_budget), 0),
                    COALESCE(SUM(bm.available_amount), 0)
                FROM public.budget_master bm
                {where_sql}
                GROUP BY bm.budget_scope
                ORDER BY bm.budget_scope
            """, params)

            scope_summary = [
                {
                    "scope": r[0],
                    "records": r[1],
                    "current": float(r[2] or 0),
                    "consumable": float(r[3] or 0),
                    "consumed": float(r[4] or 0),
                    "available": float(r[5] or 0)
                }
                for r in cursor.fetchall()
            ]

            # -------------------------------------------------
            # HELPER: FORMAT HASIL AGREGASI DIMENSI
            # -------------------------------------------------
            def serialize_dimension(rows, id_key):
                result = []
                for item_id, label, current, consumable, consumed, available, hold in rows:
                    current = float(current or 0)
                    consumable = float(consumable or 0)
                    consumed = float(consumed or 0)
                    available = float(available or 0)
                    hold = float(hold or 0)

                    utilization = (
                        consumed / consumable * 100
                        if consumable > 0 else None
                    )
                    hold_ratio = (
                        hold / current * 100
                        if current > 0 else None
                    )

                    result.append({
                        id_key: item_id,
                        "label": str(label or "Tidak diketahui"),
                        "current_budget": current,
                        "consumable_budget": consumable,
                        "consumed_budget": consumed,
                        "available_amount": available,
                        "approval_hold": hold,
                        "utilization_rate": (
                            round(utilization, 2)
                            if utilization is not None else None
                        ),
                        "approval_hold_ratio": (
                            round(hold_ratio, 2)
                            if hold_ratio is not None else None
                        )
                    })

                # Urutan utama menggunakan nominal Consumed Budget terbesar.
                # Utilization tetap disimpan sebagai indikator pendamping.
                result.sort(
                    key=lambda x: x["consumed_budget"],
                    reverse=True
                )
                return result

            # -------------------------------------------------
            # 3. AGREGASI UNIT ENTITY
            # -------------------------------------------------
            cursor.execute(f"""
                SELECT
                    bm.entity_id,
                    COALESCE(ue.unit_entity, 'Tidak diketahui'),
                    COALESCE(SUM(bm.current_budget), 0),
                    COALESCE(SUM(bm.consumable_budget), 0),
                    COALESCE(SUM(bm.consumed_budget), 0),
                    COALESCE(SUM(bm.available_amount), 0),
                    COALESCE(
                        SUM(bm.current_budget - bm.consumable_budget), 0
                    )
                FROM public.budget_master bm
                LEFT JOIN public.unit_entity ue
                    ON bm.entity_id = ue.entity_id
                {where_sql}
                GROUP BY bm.entity_id, ue.unit_entity
            """, params)
            entity_utilization = serialize_dimension(
                cursor.fetchall(), "entity_id"
            )

            # -------------------------------------------------
            # 4. AGREGASI BIRO
            # Biro dibedakan berdasarkan biro_id dan entity_id.
            # -------------------------------------------------
            cursor.execute(f"""
                SELECT
                    b.biro_id,
                    CASE
                        WHEN b.biro_code IS NOT NULL AND b.biro_name IS NOT NULL
                            THEN b.biro_code || ' - ' || b.biro_name
                        WHEN b.biro_code IS NOT NULL THEN b.biro_code
                        WHEN b.biro_name IS NOT NULL THEN b.biro_name
                        ELSE 'Biro tidak teridentifikasi'
                    END,
                    COALESCE(SUM(bm.current_budget), 0),
                    COALESCE(SUM(bm.consumable_budget), 0),
                    COALESCE(SUM(bm.consumed_budget), 0),
                    COALESCE(SUM(bm.available_amount), 0),
                    COALESCE(
                        SUM(bm.current_budget - bm.consumable_budget), 0
                    )
                FROM public.budget_master bm
                LEFT JOIN public.biro b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id
                {where_sql}
                GROUP BY
                    b.biro_id, b.entity_id, b.biro_code, b.biro_name
            """, params)
            biro_utilization = serialize_dimension(
                cursor.fetchall(), "biro_id"
            )

            # -------------------------------------------------
            # 5. AGREGASI FUNDS CENTER
            # -------------------------------------------------
            cursor.execute(f"""
                SELECT
                    fc.funds_center_id,
                    COALESCE(fc.funds_center_code, 'Tanpa Funds Center'),
                    COALESCE(SUM(bm.current_budget), 0),
                    COALESCE(SUM(bm.consumable_budget), 0),
                    COALESCE(SUM(bm.consumed_budget), 0),
                    COALESCE(SUM(bm.available_amount), 0),
                    COALESCE(
                        SUM(bm.current_budget - bm.consumable_budget), 0
                    )
                FROM public.budget_master bm
                LEFT JOIN public.funds_center fc
                    ON bm.funds_center_id = fc.funds_center_id
                {where_sql}
                GROUP BY fc.funds_center_id, fc.funds_center_code
            """, params)
            funds_center_utilization = serialize_dimension(
                cursor.fetchall(), "funds_center_id"
            )

            # -------------------------------------------------
            # 6. AGREGASI COMMITMENT ITEM
            # -------------------------------------------------
            cursor.execute(f"""
                SELECT
                    ci.commitment_item_id,
                    CASE
                        WHEN ci.commitment_item_code IS NOT NULL
                             AND ci.commitment_item_name IS NOT NULL
                            THEN ci.commitment_item_code || ' - ' || ci.commitment_item_name
                        WHEN ci.commitment_item_code IS NOT NULL
                            THEN ci.commitment_item_code
                        WHEN ci.commitment_item_name IS NOT NULL
                            THEN ci.commitment_item_name
                        ELSE 'Commitment Item tidak teridentifikasi'
                    END,
                    COALESCE(SUM(bm.current_budget), 0),
                    COALESCE(SUM(bm.consumable_budget), 0),
                    COALESCE(SUM(bm.consumed_budget), 0),
                    COALESCE(SUM(bm.available_amount), 0),
                    COALESCE(
                        SUM(bm.current_budget - bm.consumable_budget), 0
                    )
                FROM public.budget_master bm
                LEFT JOIN public.commitment_item ci
                    ON bm.commitment_item_id = ci.commitment_item_id
                {where_sql}
                GROUP BY
                    ci.commitment_item_id,
                    ci.commitment_item_code,
                    ci.commitment_item_name
            """, params)
            commitment_item_utilization = serialize_dimension(
                cursor.fetchall(), "commitment_item_id"
            )

            # -------------------------------------------------
            # 7. TOP 5 COMMITMENT ITEM BERDASARKAN CONSUMED TERBESAR
            # -------------------------------------------------
            # Ranking memakai nominal consumed_budget, bukan utilization_rate.
            top5_commitment_items = sorted(
                commitment_item_utilization,
                key=lambda item: float(item.get("consumed_budget") or 0),
                reverse=True
            )

            # -------------------------------------------------
            # 8. DATA VISUALISASI DAN KOMPATIBILITAS FRONTEND LAMA
            # -------------------------------------------------
            entity_chart = [
                {
                    "label": item["label"],
                    "value": item["consumed_budget"]
                }
                for item in entity_utilization
            ]

            funds_center_chart = [
                {
                    "label": item["label"],
                    "value": item["consumed_budget"]
                }
                for item in funds_center_utilization
            ]

            commitment_item_chart = [
                {
                    "label": item["label"],
                    "value": item["consumed_budget"]
                }
                for item in commitment_item_utilization
            ]

            # Dataset khusus untuk stacked bar Ringkasan Budget.
            # Secara konsep: Current Budget = Consumed + Available + Approval Hold.
            entity_budget_composition = [
                {
                    "label": item["label"],
                    "current_budget": item["current_budget"],
                    "consumable_budget": item["consumable_budget"],
                    "consumed_budget": item["consumed_budget"],
                    "available_amount": item["available_amount"],
                    "approval_hold": item["approval_hold"],
                    "utilization_rate": item["utilization_rate"]
                }
                for item in entity_utilization
            ]

            # -------------------------------------------------
            # 8. DETAIL BUDGET MONITORING PER ENTITY, BIRO, DAN CI
            # -------------------------------------------------
            cursor.execute(f"""
                SELECT
                    COALESCE(ue.unit_entity, 'Tidak diketahui') AS unit_entity,
                    COALESCE(b.biro_code, '-') AS biro_code,
                    COALESCE(b.biro_name, 'Biro tidak diketahui') AS biro_name,
                    COALESCE(ci.commitment_item_code::text, '-') AS commitment_item_code,
                    COALESCE(ci.commitment_item_name, 'Nama belum tersedia') AS commitment_item_name,
                    COALESCE(SUM(bm.current_budget), 0) AS current_budget,
                    COALESCE(SUM(bm.consumable_budget), 0) AS consumable_budget,
                    COALESCE(SUM(bm.consumed_budget), 0) AS consumed_budget,
                    COALESCE(SUM(bm.available_amount), 0) AS available_amount,
                    COALESCE(SUM(bm.current_budget - bm.consumable_budget), 0) AS approval_hold
                FROM public.budget_master bm
                LEFT JOIN public.unit_entity ue
                    ON bm.entity_id = ue.entity_id
                LEFT JOIN public.biro b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id
                LEFT JOIN public.commitment_item ci
                    ON bm.commitment_item_id = ci.commitment_item_id
                {where_sql}
                GROUP BY
                    ue.unit_entity,
                    b.biro_code,
                    b.biro_name,
                    ci.commitment_item_code,
                    ci.commitment_item_name
                ORDER BY SUM(bm.consumed_budget) DESC,
                         ue.unit_entity,
                         ci.commitment_item_code
            """, params)

            budget_monitoring = []
            for row in cursor.fetchall():
                current, consumable, consumed, available, hold = (
                    float(row[5] or 0),
                    float(row[6] or 0),
                    float(row[7] or 0),
                    float(row[8] or 0),
                    float(row[9] or 0)
                )
                budget_monitoring.append({
                    "unit_entity": str(row[0] or "Tidak diketahui"),
                    "biro_code": str(row[1] or "-"),
                    "biro_name": str(row[2] or "Biro tidak diketahui"),
                    "commitment_item_code": str(row[3] or "-"),
                    "commitment_item_name": str(row[4] or "Nama belum tersedia"),
                    "current_budget": current,
                    "consumable_budget": consumable,
                    "consumed_budget": consumed,
                    "available_amount": available,
                    "approval_hold": hold,
                    "utilization_rate": (
                        round(consumed / consumable * 100, 2)
                        if consumable > 0 else None
                    ),
                    "budget_release_rate": (
                        round(consumable / current * 100, 2)
                        if current > 0 else None
                    )
                })

            # -------------------------------------------------
            # 9. DATA VISUALISASI DAN KOMPATIBILITAS FRONTEND
            # -------------------------------------------------
            visualization_data = {
                # Key lama tetap dipertahankan agar frontend yang sudah ada
                # tidak langsung rusak.
                "entity": entity_chart,
                "entity_utilization": entity_utilization,
                "entity_budget_composition": entity_budget_composition,
                "budget_attention": entity_utilization,
                "funds_center": funds_center_chart,
                "commitment_item": commitment_item_chart,

                # Dataset analisis untuk tab Analisis Anggaran.
                "dimension_analysis": {
                    "entity": entity_utilization,
                    "biro": biro_utilization,
                    "funds_center": funds_center_utilization,
                    "commitment_item": commitment_item_utilization
                },
                "top5_commitment_items": top5_commitment_items,
                "budget_monitoring": budget_monitoring
            }

        return {
            "summary": summary,
            "scope_summary": scope_summary,
            "visualization_data": visualization_data
        }

    finally:
        conn.close()


# ============================================================
# BUDGET DETAIL APPROVAL
# Halaman terpisah dari Dashboard Budgetting.
# Tidak mengubah alur maupun query Budget Detail Pengusul.
# ============================================================

def get_approval_budget_detail(
    budget_year,
    budget_scope="all",
    entity_ids=None,
    biro_ids=None,
    funds_center_ids=None,
    commitment_item_ids=None,
    keyword=""
):
    """Mengambil seluruh detail budget Approval tanpa membatasi jumlah baris."""
    conn = get_db_connection()
    try:
        conditions = ["bm.budget_year = %s"]
        params = [budget_year]

        # Filter multiselect: setiap filter dapat berisi lebih dari satu ID.
        entity_ids = [str(x) for x in (entity_ids or [])]
        biro_ids = [str(x) for x in (biro_ids or [])]
        funds_center_ids = [str(x) for x in (funds_center_ids or [])]
        commitment_item_ids = [str(x) for x in (commitment_item_ids or [])]

        if budget_scope != "all":
            conditions.append("bm.budget_scope = %s")
            params.append(budget_scope)
        if entity_ids:
            conditions.append("bm.entity_id::text = ANY(%s)")
            params.append(entity_ids)
        if biro_ids:
            conditions.append("bm.biro_id::text = ANY(%s)")
            params.append(biro_ids)
        if funds_center_ids:
            conditions.append("bm.funds_center_id::text = ANY(%s)")
            params.append(funds_center_ids)
        if commitment_item_ids:
            conditions.append("bm.commitment_item_id::text = ANY(%s)")
            params.append(commitment_item_ids)

        if keyword:
            conditions.append("""(
                COALESCE(ue.unit_entity, '') ILIKE %s
                OR COALESCE(b.biro_code, '') ILIKE %s
                OR COALESCE(b.biro_name, '') ILIKE %s
                OR COALESCE(fc.funds_center_code, '') ILIKE %s
                OR COALESCE(ci.commitment_item_code, '') ILIKE %s
                OR COALESCE(ci.commitment_item_name, '') ILIKE %s
                OR COALESCE(bm.budget_scope, '') ILIKE %s
                OR bm.budget_id::text ILIKE %s
            )""")
            pattern = f"%{keyword}%"
            params.extend([pattern] * 8)

        where_sql = " WHERE " + " AND ".join(conditions)

        with conn.cursor() as cursor:
            cursor.execute(f"""
                SELECT COUNT(*)
                FROM public.budget_master bm
                LEFT JOIN public.unit_entity ue
                    ON bm.entity_id = ue.entity_id
                LEFT JOIN public.biro b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id
                LEFT JOIN public.funds_center fc
                    ON bm.funds_center_id = fc.funds_center_id
                LEFT JOIN public.commitment_item ci
                    ON bm.commitment_item_id = ci.commitment_item_id
                {where_sql}
            """, params)
            total_rows = cursor.fetchone()[0] or 0

            # Ambil SEMUA baris yang sesuai filter. Pagination dilakukan di browser.
            cursor.execute(f"""
                SELECT
                    bm.budget_id,
                    ue.unit_entity,
                    bm.budget_scope,
                    b.biro_code,
                    b.biro_name,
                    fc.funds_center_code,
                    ci.commitment_item_code,
                    ci.commitment_item_name,
                    bm.current_budget,
                    bm.consumable_budget,
                    bm.consumed_budget,
                    bm.available_amount,
                    CASE
                        WHEN COALESCE(bm.consumable_budget, 0) > 0
                        THEN ROUND(
                            COALESCE(bm.consumed_budget, 0) * 100.0
                            / NULLIF(bm.consumable_budget, 0), 1
                        )
                        ELSE NULL
                    END AS utilization
                FROM public.budget_master bm
                LEFT JOIN public.unit_entity ue
                    ON bm.entity_id = ue.entity_id
                LEFT JOIN public.biro b
                    ON bm.biro_id = b.biro_id
                   AND bm.entity_id = b.entity_id
                LEFT JOIN public.funds_center fc
                    ON bm.funds_center_id = fc.funds_center_id
                LEFT JOIN public.commitment_item ci
                    ON bm.commitment_item_id = ci.commitment_item_id
                {where_sql}
                ORDER BY
                    ue.unit_entity NULLS LAST,
                    b.biro_code NULLS LAST,
                    fc.funds_center_code NULLS LAST,
                    ci.commitment_item_code NULLS LAST,
                    bm.budget_id
            """, params)

            rows = cursor.fetchall()

        details = []
        for row in rows:
            details.append({
                "budget_id": row[0],
                "entity": row[1] or "-",
                "scope": row[2] or "-",
                "biro_code": row[3] or "-",
                "biro_name": row[4] or "-",
                "biro": (
                    f"{row[3]} - {row[4]}" if row[3] and row[4]
                    else str(row[3] or row[4] or "-")
                ),
                "funds_center": row[5] or "-",
                "commitment_item": row[6] or "-",
                "commitment_name": row[7] or "-",
                "current": float(row[8] or 0),
                "consumable": float(row[9] or 0),
                "consumed": float(row[10] or 0),
                "available": float(row[11] or 0),
                "utilization": float(row[12]) if row[12] is not None else None
            })

        return {
            "details": details,
            "page": 1,
            "per_page": total_rows,
            "total_rows": total_rows,
            "total_pages": 1
        }
    finally:
        conn.close()


@app.route("/budget-detail-approval", methods=["GET"])
def budget_detail_approval():
    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))

    if session.get("role") != "Approval":
        return redirect(url_for("dashboard"))

    try:
        options = get_approval_budget_options()
        if not options["years"]:
            flash("Data budget NRM belum tersedia", "warning")
            return redirect(url_for("profil_approval"))

        selected_year = request.args.get("year", type=int)
        if selected_year not in options["years"]:
            selected_year = options["years"][0]

        selected_scope = request.args.get("scope", "all")
        if selected_scope not in ("all", "FC_CI", "CI_ONLY"):
            selected_scope = "all"

        # getlist memungkinkan beberapa checkbox dipilih sekaligus.
        selected_entities = request.args.getlist("entity_id")
        selected_biros = request.args.getlist("biro_id")
        selected_fcs = request.args.getlist("funds_center_id")
        selected_cis = request.args.getlist("commitment_item_id")

        keyword = request.args.get("q", "").strip()[:100]
        valid_entities = {str(x["id"]) for x in options["entities"]}
        valid_biros = {str(x["id"]) for x in options["biros"]}
        valid_fcs = {str(x["id"]) for x in options["funds_centers"]}
        valid_cis = {str(x["id"]) for x in options["commitment_items"]}

        # Buang ID yang tidak dikenal agar query hanya memakai opsi sah.
        selected_entities = [x for x in selected_entities if x in valid_entities]
        selected_biros = [x for x in selected_biros if x in valid_biros]
        selected_fcs = [x for x in selected_fcs if x in valid_fcs]
        selected_cis = [x for x in selected_cis if x in valid_cis]

        result = get_approval_budget_detail(
            budget_year=selected_year,
            budget_scope=selected_scope,
            entity_ids=selected_entities,
            biro_ids=selected_biros,
            funds_center_ids=selected_fcs,
            commitment_item_ids=selected_cis,
            keyword=keyword
        )

        return render_template(
            "budget_detail_approval.html",
            username=session.get("username", ""),
            budget_years=options["years"],
            entity_options=options["entities"],
            biro_options=options["biros"],
            funds_center_options=options["funds_centers"],
            commitment_item_options=options["commitment_items"],
            selected_year=selected_year,
            selected_scope=selected_scope,
            selected_entities=selected_entities,
            selected_biros=selected_biros,
            selected_fcs=selected_fcs,
            selected_cis=selected_cis,
            keyword=keyword,
            budget_details=result["details"],
            page=result["page"],
            per_page=result["per_page"],
            total_rows=result["total_rows"],
            total_pages=result["total_pages"]
        )
    except psycopg2.Error:
        app.logger.exception("Gagal memuat Budget Detail Approval")
        flash("Data Budget Detail Approval gagal dimuat", "danger")
        return redirect(url_for("dashboard"))



# Read-only metrics untuk Tab Monitoring Approval.
# Tidak mengubah saldo, status request, maupun shared approval engine.
def build_dashboard_approval_monitor(rows, budget_year, as_of=None, entity_options=()):
    """Read-only V15: statuses, calendar-day activity, decisions and rejection notes (WIB)."""
    from calendar import monthrange
    from datetime import date, datetime, timezone
    from zoneinfo import ZoneInfo
    from statistics import median
    from decimal import Decimal

    jakarta = ZoneInfo("Asia/Jakarta")
    today = as_of or datetime.now(jakarta).date()
    year = int(budget_year)

    def local_date(value):
        if isinstance(value, datetime):
            if value.tzinfo is None:
                value = value.replace(tzinfo=timezone.utc)
            return value.astimezone(jakarta).date()
        return value if isinstance(value, date) else None

    def group(label, entity=""):
        return dict(label=label, entity=entity, approved=0, pending=0, rejected=0,
                    approved_amount=Decimal("0"), pending_amount=Decimal("0"),
                    rejected_amount=Decimal("0"))

    def bucket(days, limits):
        return next((i for i, limit in enumerate(limits) if days <= limit), len(limits))

    result = dict(total=0, total_amount=Decimal("0"), pending=0, approved=0, rejected=0,
                  pending_amount=Decimal("0"), approved_amount=Decimal("0"),
                  rejected_amount=Decimal("0"), shortage_count=0, sufficient=0,
                  open_needed=0, reallocation_review=0, unmapped=0, pending_rows=[],
                  unknown_status=0, missing_request_date=0, missing_decision_date=0,
                  missing_pending_date=0, trend_outside_year=0, duplicate_requests=0)
    entities, biros = {}, {}
    for item in entity_options:
        entities[str(item["id"])] = group(str(item["name"]).upper())
    months = [dict(month=i, incoming=0, resolved=0, approved=0, rejected=0,
                   incoming_amount=Decimal("0"), resolved_amount=Decimal("0"),
                   approved_amount=Decimal("0"), rejected_amount=Decimal("0"))
              for i in range(1, 13)]
    daily = [[dict(day=d, incoming=0, resolved=0, approved=0, rejected=0,
                   incoming_amount=Decimal("0"), resolved_amount=Decimal("0"),
                   approved_amount=Decimal("0"), rejected_amount=Decimal("0"),
                   future=date(year, m, d) > today)
              for d in range(1, monthrange(year, m)[1] + 1)]
             for m in range(1, 13)]
    processing, aging, approved_processing = [], [], []
    rejection_notes = {}
    missing_rejection_notes = 0
    processing_counts = [0]*5
    aging_counts = [0]*3
    seen_request_ids = set()
    first_submission = None
    for row in rows:
        request_id = row.get("request_id")
        if request_id is not None:
            if request_id in seen_request_ids:
                result["duplicate_requests"] += 1
                continue
            seen_request_ids.add(request_id)
        status = str(row.get("request_status") or "").strip().lower()
        if status not in ("approved", "pending", "rejected"):
            result["unknown_status"] += 1
            continue
        value = Decimal(str(row.get("request_amount") or 0))
        result["total"] += 1
        result["total_amount"] += value
        result[status] += 1
        result[status+"_amount"] += value
        eid = str(row.get("entity_id") or "unknown")
        bid = str(row.get("biro_id") or "unknown")
        ename = str(row.get("unit_entity") or "ENTITY TIDAK TERIDENTIFIKASI").upper()
        bname = str(row.get("biro_name") or "BIRO TIDAK TERIDENTIFIKASI").upper()
        for g in (entities.setdefault(eid, group(ename)),
                  biros.setdefault((eid,bid), group(bname,ename))):
            g[status] += 1
            g[status+"_amount"] += value
        submitted = local_date(row.get("request_date"))
        if not submitted or submitted > today:
            submitted = None
            result["missing_request_date"] += 1
        if submitted and submitted.year <= year:
            if first_submission is None or submitted < first_submission:
                first_submission = submitted
        if submitted and submitted.year == year:
            m = months[submitted.month-1]
            m["incoming"] += 1
            m["incoming_amount"] += value
            d = daily[submitted.month-1][submitted.day-1]
            d["incoming"] += 1
            d["incoming_amount"] += value
        elif submitted:
            result["trend_outside_year"] += 1
        if status == "rejected":
            # One recorded Reject instruction per request; group only identical
            # phrases after whitespace/case normalization. Never infer a reason.
            note = " ".join(str(row.get("rejection_instruction") or "").split())
            if note and note.casefold() not in {"-", "—", "n/a", "null", "none"}:
                key = note.casefold()
                entry = rejection_notes.setdefault(key, {"label": note, "count": 0})
                entry["count"] += 1
            else:
                missing_rejection_notes += 1
        if status != "pending":
            decided = local_date(row.get("decision_date"))
            if not submitted or not decided or decided < submitted or decided > today:
                result["missing_decision_date"] += 1
                continue
            days = (decided-submitted).days
            processing.append(days)
            if status == "approved":
                approved_processing.append(days)
            processing_counts[bucket(days,(1,3,7,14))] += 1
            if decided.year == year:
                m = months[decided.month-1]
                m["resolved"] += 1
                m["resolved_amount"] += value
                m[status] += 1
                m[status+"_amount"] += value
                d = daily[decided.month-1][decided.day-1]
                d["resolved"] += 1
                d["resolved_amount"] += value
                d[status] += 1
                d[status+"_amount"] += value
            else:
                result["trend_outside_year"] += 1
            continue
        days = (today-submitted).days if submitted else None
        if days is not None:
            aging.append(days)
            aging_counts[bucket(days,(1,3))] += 1
        else:
            result["missing_pending_date"] += 1
        condition, condition_class = "Perlu Review", "review"
        if row.get("mapping_status") != "Oke" or row.get("budget_id") is None:
            result["unmapped"] += 1
            condition = "Mapping Perlu Review"
        else:
            try:
                plan = budget_plan(value, row["available_amount"], row["current_budget"], row["consumable_budget"])
                if plan["shortage"] > 0:
                    result["shortage_count"] += 1
                if plan["mode"] == "approve":
                    result["sufficient"] += 1
                    condition, condition_class = "Budget Cukup", "ok"
                elif plan["mode"] == "open":
                    result["open_needed"] += 1
                    condition, condition_class = "Potensi Open Budget", "open"
                else:
                    result["reallocation_review"] += 1
                    condition = "Perlu Realokasi / Review"
            except (ApprovalEngineError, ValueError, TypeError, ArithmeticError):
                result["reallocation_review"] += 1
        result["pending_rows"].append(dict(request_id=row["request_id"], request_date=submitted,
            request_amount=value, unit_entity=ename, biro_name=bname, aging=days,
            condition=condition, condition_class=condition_class))
    result["pending_rows"].sort(key=lambda r: (r["aging"] is None, -(r["aging"] or 0), int(r["request_id"])))
    # Retain the union of the global top 20 by age and by amount, not just
    # the oldest 20. Stable amount sorting keeps age and request ID as tie-breakers.
    age_top = result["pending_rows"][:20]
    amount_top = sorted(result["pending_rows"], key=lambda r: r["request_amount"], reverse=True)[:20]
    age_ids = {r["request_id"] for r in age_top}
    result["pending_rows"] = age_top + [r for r in amount_top if r["request_id"] not in age_ids]
    result["priority_amount_supported"] = True
    result["processing"] = dict(average=sum(processing)/len(processing) if processing else None,
        median=median(processing) if processing else None, count=len(processing),
        buckets=[dict(label=l, count=c) for l,c in zip(("0–1 Hari","2–3 Hari","4–7 Hari","8–14 Hari",">14 Hari"),processing_counts)])
    result["approval_duration"] = dict(
        average=sum(approved_processing)/len(approved_processing) if approved_processing else None,
        count=len(approved_processing))
    # Start at the earliest valid submission in the filtered request set,
    # bounded by the selected calendar year; include zero-activity days.
    period_start = max(date(year, 1, 1), first_submission) if first_submission else None
    period_end = min(today, date(year, 12, 31))
    elapsed_days = max(0, (period_end - period_start).days + 1) if period_start else 0
    incoming_events = sum(m["incoming"] for m in months)
    resolved_events = sum(m["resolved"] for m in months)
    result["activity"] = dict(days=elapsed_days,
        start=period_start, end=period_end if elapsed_days else None,
        incoming=incoming_events, resolved=resolved_events,
        incoming_average=incoming_events/elapsed_days if elapsed_days else None,
        resolved_average=resolved_events/elapsed_days if elapsed_days else None)
    ranked_notes = sorted(rejection_notes.values(), key=lambda g: (-g["count"], g["label"].casefold()))
    shown_notes = ranked_notes[:12]
    max_frequency = ranked_notes[0]["count"] if ranked_notes else 1
    for item in shown_notes:
        item["display"] = item["label"] if len(item["label"]) <= 55 else item["label"][:52].rstrip() + "…"
        item["size"] = 0.95 + 1.05 * (item["count"] / max_frequency) ** 0.5
        item["color"] = ("#cf173a" if item["count"] == max_frequency else
                         "#2764bb" if item["count"] / max_frequency >= 0.5 else "#62738a")
    result["rejection_analysis"] = dict(
        notes=shown_notes, recorded=sum(g["count"] for g in ranked_notes),
        missing=missing_rejection_notes, remaining=sum(g["count"] for g in ranked_notes[12:]),
        unique=len(ranked_notes))
    result["aging"] = dict(oldest=max(aging) if aging else None, median=median(aging) if aging else None,
        count=len(aging), buckets=[dict(label=l,count=c) for l,c in zip(("0–1 Hari","2–3 Hari",">3 Hari"),aging_counts)])
    # JSON-safe monetary values: preserve exact decimal strings until chart presentation.
    def serial(g):
        return {k:str(v) if isinstance(v,Decimal) else v for k,v in g.items()}
    result["chart_data"] = dict(
        trend=[dict(serial(m), future=(year>today.year or (year==today.year and m["month"]>today.month)))
               for m in months],
        daily_trend=[[serial(d) for d in days] for days in daily],
        entities=[serial(g) for g in entities.values()],
        biros=[serial(g) for g in biros.values()])
    result["as_of"] = today.isoformat()
    return result


def get_dashboard_approval_monitor(budget_year, entity_id="all", biro_id="all", scope="all", fc="all", ci="all", entity_options=()):
    from psycopg2.extras import RealDictCursor

    # Same fiscal-year and requester-side filter semantics as the existing monitoring.
    where = ["(bm.budget_year = %s OR (bm.budget_id IS NULL AND EXTRACT(YEAR FROM br.request_date AT TIME ZONE 'Asia/Jakarta') = %s))"]
    params = [budget_year, budget_year]
    if entity_id != "all":
        where.append("br.entity_id = %s")
        params.append(int(entity_id))
    if biro_id != "all":
        where.append("u.biro_id = %s")
        params.append(int(biro_id))
    for column, value in (("budget_scope", scope), ("funds_center_id", fc), ("commitment_item_id", ci)):
        if value != "all":
            where.append(f"bm.{column}::text = %s")
            params.append(str(value))
    clause = " AND ".join(where)
    conn = get_db_connection()
    try:
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute(f"""
                SELECT br.request_id, br.request_status, br.request_date, br.request_amount,
                       br.mapping_status, br.budget_id, br.entity_id, u.biro_id,
                       ue.unit_entity, b.biro_name, bm.current_budget,
                       bm.consumable_budget, bm.available_amount, latest_decision.decision_date,
                       CASE WHEN LOWER(br.request_status) = 'rejected'
                            THEN latest_decision.instruction END AS rejection_instruction
                FROM public.budget_request br
                LEFT JOIN public.budget_master bm ON bm.budget_id = br.budget_id
                JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id = br.entity_id
                LEFT JOIN public.biro b ON b.biro_id = u.biro_id AND b.entity_id = br.entity_id
                LEFT JOIN LATERAL (
                    SELECT ad.decision_date, ad.instruction
                    FROM public.approval_decision ad
                    WHERE ad.request_id = br.request_id
                      AND ((LOWER(br.request_status) = 'approved'
                            AND ad.decision IN ('Approve', 'Open Budget', 'Approve with Reallocation'))
                        OR (LOWER(br.request_status) = 'rejected' AND ad.decision = 'Reject'))
                    ORDER BY ad.decision_date DESC NULLS LAST, ad.approval_id DESC
                    LIMIT 1
                ) latest_decision ON TRUE
                WHERE {clause}
                ORDER BY br.request_date ASC NULLS LAST, br.request_id ASC
            """, params)
            rows = cursor.fetchall()
        selected_options = [e for e in entity_options if entity_id == "all" or str(e["id"]) == str(entity_id)]
        return build_dashboard_approval_monitor(rows, budget_year, entity_options=selected_options)
    finally:
        conn.close()


# Budget Overview — read-only view model; tidak mengubah agregasi lama.
def build_budget_overview(summary, visualization_data):
    from math import isclose

    def ratio(numerator, denominator):
        return numerator / denominator * 100 if denominator > 0 else None

    def composition_valid(row):
        parts = (row["consumed_budget"], row["available_amount"], row["approval_hold"])
        return (row["current_budget"] > 0 and all(value >= 0 for value in parts)
                and isclose(sum(parts), row["current_budget"], rel_tol=1e-12, abs_tol=0.02))

    current = summary["current_budget"]
    opened = summary["consumable_budget"]
    consumed = summary["consumed_budget"]
    entities = sorted(
        (dict(row) for row in visualization_data["entity_budget_composition"]),
        key=lambda row: (-row["current_budget"], row["label"])
    )
    scale = max((row["current_budget"] for row in entities), default=0)
    for row in entities:
        row["contribution"] = ratio(row["current_budget"], current)
        row["utilization_rate"] = ratio(row["consumed_budget"], row["consumable_budget"])
        row["composition_valid"] = composition_valid(row)
        row["bar_width"] = ratio(row["current_budget"], scale) if row["composition_valid"] else 0
    return {
        "has_data": bool(summary["total_records"]),
        "absorption": ratio(consumed, current),
        "utilization": ratio(consumed, opened),
        "release_rate": ratio(opened, current),
        "composition_valid": composition_valid(summary),
        "entities": entities,
        "max_entity_budget": scale,
    }


def get_budget_overview_movement(year, entity_id="all", biro_id="all",
                                 scope="all", fc="all", ci="all"):
    """Nominal alokasi Approved, dihitung sekali per transaksi.
    Cakupan mengikuti Approval Monitoring lama (sisi request/target),
    bukan net movement atau realokasi keluar dari donor.
    """
    result = {"open_budget_amount": None, "reallocation_amount": None}
    conn = None
    where = ["(bm.budget_year = %s OR (bm.budget_id IS NULL AND EXTRACT(YEAR FROM br.request_date AT TIME ZONE 'Asia/Jakarta') = %s))"]
    params = [year, year]
    if entity_id != "all":
        where.append("br.entity_id = %s")
        params.append(int(entity_id))
    if biro_id != "all":
        where.append("u.biro_id = %s")
        params.append(int(biro_id))
    for column, value in (("budget_scope", scope), ("funds_center_id", fc), ("commitment_item_id", ci)):
        if value != "all":
            where.append(f"bm.{column}::text = %s")
            params.append(str(value))
    try:
        conn = get_db_connection()
        with conn.cursor() as cur:
            cur.execute(f"""
                SELECT
                    COALESCE(SUM(ba.amount) FILTER (WHERE ba.allocation_type = 'Open Budget'), 0),
                    COALESCE(SUM(ba.amount) FILTER (WHERE ba.allocation_type IN ('Reallocation FC_CI', 'Reallocation CI_Only')), 0)
                FROM public.budget_allocation ba
                JOIN public.budget_request br ON br.request_id = ba.request_id
                LEFT JOIN public.budget_master bm ON bm.budget_id = br.budget_id
                JOIN public.users u ON u.user_id = br.user_id
                WHERE {" AND ".join(where)} AND br.request_status = 'Approved'
            """, params)
            opened, reallocated = cur.fetchone()
            result.update(open_budget_amount=opened, reallocation_amount=reallocated)
    except psycopg2.Error:
        app.logger.exception("Gagal membaca Budget Movement untuk Budget Overview")
    finally:
        if conn is not None:
            conn.close()
    return result


# Dashboard Executive Overview: SELECT-only, tidak mengubah approval engine.

def build_budget_performance_control(positions):
    """Agregasi read-only per budget_id, tanpa netting antar rincian anggaran."""
    from collections import defaultdict
    zero = Decimal("0")
    def number(value):
        return Decimal(str(value)) if value is not None else zero
    def totals():
        return dict(current=zero, consumable=zero, consumed=zero, available=zero,
                    hold=zero, pending=zero, shortage=zero, covered=zero,
                    potential_open=zero, remaining=zero, count=0)
    def ratio(n, d):
        return n * 100 / d if d > 0 else None

    overall = totals()
    entities = {}
    bureau_labels = {}
    cells = defaultdict(totals)
    priority = []
    consumed_by_ci = {}
    concentration_by_bureau = {}
    affected = set()
    unassigned = zero
    preexisting_deficit = zero
    for position in positions:
        (bid, eid, bi, entity, bureau, scope, fc_code, ci_code, ci_name,
         current, consumable, consumed, available, pending) = position[:14]
        pending_requests = int(position[14] or 0) if len(position) > 14 else None
        current, consumable, consumed, available, pending = map(
            number, (current, consumable, consumed, available, pending))
        hold = current - consumable
        # Sama dengan Budget Overview, termasuk saldo available yang negatif.
        shortage = max(zero, pending - available)
        demand = max(zero, pending)
        covered = min(demand, max(zero, available))
        deficit = max(zero, -available)
        # Hold terlebih dahulu harus menutup saldo negatif, jika ada.
        potential_open = min(demand - covered, max(zero, hold - deficit))
        remaining = demand - covered - potential_open
        preexisting_deficit += deficit
        ekey = str(eid)
        ename = str(entity or ("Entity " + ekey))
        bname = str(bureau or ("Tanpa Biro" if bi is None else "Biro " + str(bi))).strip()
        bkey = " ".join(bname.split()).casefold()
        bureau_labels.setdefault(bkey, bname)
        ent = entities.setdefault(ekey, dict(totals(), key=ekey, label=ename))
        cell = cells[(bkey, ekey)]
        ci_key = str(ci_code or "—")
        ci_total = consumed_by_ci.setdefault(ci_key, dict(code=ci_key, name=ci_name or "Commitment Item tidak teridentifikasi", consumed=zero, breakdown={}))
        ci_total["consumed"] += consumed
        owner_key = (ekey, str(bi) if bi is not None else bkey)
        detail = ci_total["breakdown"].setdefault(owner_key, dict(entity=ename, bureau=bname, consumed=zero))
        detail["consumed"] += consumed
        for g in (overall, ent, cell):
            for key, val in (("current", current), ("consumable", consumable),
                             ("consumed", consumed), ("available", available), ("hold", hold),
                             ("pending", demand), ("shortage", shortage), ("covered", covered),
                             ("potential_open", potential_open), ("remaining", remaining)):
                g[key] += val
            g["count"] += 1
        if shortage > 0:
            concentration = concentration_by_bureau.setdefault(owner_key, dict(entity=ename, bureau=bname, shortage=zero, details=[]))
            concentration["shortage"] += shortage
            concentration["details"].append(dict(budget_id=str(bid), commitment_item=ci_code or "—", commitment_name=ci_name or "", funds_center=("—" if scope == "CI_ONLY" else fc_code or "—"), shortage=shortage))
            if bi is not None and bureau is not None:
                affected.add((eid, bi))
            else:
                unassigned += shortage
            action = ("Open Budget" if hold >= shortage else
                      "Open Budget + Review" if hold > 0 else "Realokasi / Review")
            priority.append(dict(budget_id=str(bid), entity=ename, bureau=bname,
                                 budget_scope=scope or "—",
                                 funds_center=("—" if scope == "CI_ONLY" else fc_code or "—"),
                                 commitment_item=ci_code or "—", commitment_name=ci_name or "",
                                 available=available, pending=pending, pending_requests=pending_requests, shortage=shortage,
                                 hold=hold, action=action, deficit=deficit,
                                 current=current, consumable=consumable, consumed=consumed,
                                 potential_open=max(zero, min(shortage, hold)),
                                 remaining_shortage=shortage-max(zero, min(shortage, hold)),
                                 entity_key=ekey,
                                 bureau_key=bkey))
    entity_rows = sorted(entities.values(), key=lambda e: (-e["current"], e["label"].casefold()))
    matrix = []
    for bkey, name in sorted(bureau_labels.items(), key=lambda kv: kv[1].casefold()):
        data = []
        for e in entity_rows:
            cell = cells.get((bkey, e["key"]))
            if cell is not None:
                cell.update(utilization=ratio(cell["consumed"], cell["consumable"]),
                            absorption=ratio(cell["consumed"], cell["current"]))
            data.append(cell)
        matrix.append(dict(label=name, key=bkey, cells=data))
    max_shortage = max((c["shortage"] for c in cells.values()), default=zero)
    for e in entity_rows:
        for key in ("covered", "potential_open", "remaining"):
            e[key + "_pct"] = ratio(e[key], e["pending"])
    priority.sort(key=lambda r: (-r["shortage"], r["entity"], r["bureau"], r["budget_id"]))
    ranking = sorted((v for v in consumed_by_ci.values() if v["consumed"] > 0),
                     key=lambda v: (-v["consumed"], v["code"]))[:20]
    for item in ranking:
        item["share"] = ratio(item["consumed"], overall["consumed"])
        item["bar_pct"] = min(Decimal("100"), item["share"]) if item["share"] is not None else zero
        item["breakdown"] = sorted(item["breakdown"].values(), key=lambda d: (-d["consumed"], d["entity"], d["bureau"]))
    concentration = sorted(concentration_by_bureau.values(), key=lambda d: (-d["shortage"], d["entity"], d["bureau"]))
    for item in concentration:
        item["share"] = ratio(item["shortage"], overall["shortage"])
        item["details"].sort(key=lambda d: (-d["shortage"], d["budget_id"]))
    coverage_entities = sorted(entity_rows, key=lambda e: (-e["remaining"], -e["pending"], e["label"].casefold()))
    largest = priority[0] if priority else None
    if largest is not None:
        largest["share"] = ratio(largest["shortage"], overall["shortage"])
    return dict(has_data=bool(positions), pending=overall["pending"], shortage=overall["shortage"],
                covered=overall["covered"], potential_open=overall["potential_open"],
                remaining=overall["remaining"],
                covered_pct=ratio(overall["covered"], overall["pending"]),
                potential_open_pct=ratio(overall["potential_open"], overall["pending"]),
                remaining_pct=ratio(overall["remaining"], overall["pending"]),
                ranking=ranking, total_consumed=overall["consumed"], concentration=concentration, coverage_entities=coverage_entities,
                shortage_pct=ratio(overall["shortage"], overall["pending"]), largest=largest,
                other_shortage=overall["shortage"] - (largest["shortage"] if largest else zero),
                movement=dict(open_count=None, reallocation_count=None, open_amount=None,
                              reallocation_amount=None, open_bureaus=[], reallocation_bureaus=[]),
                coverage=ratio(overall["covered"], overall["pending"]), impacted=len(affected),
                risk_count=len(priority), entities=entity_rows, matrix=matrix,
                priority=priority, max_shortage=max_shortage, unassigned=unassigned,
                preexisting_deficit=preexisting_deficit)


def build_pc_movement(rows):
    """Jumlah Biro unik Entity+Biro penerima; volume alokasi bersumber dari Approved."""
    groups = {"open": {}, "reallocation": {}}
    for kind, entity_id, biro_id, entity, bureau, amount in rows:
        if kind == "Open Budget":
            group = groups["open"]
        elif kind in ("Reallocation FC_CI", "Reallocation CI_Only"):
            group = groups["reallocation"]
        else:
            continue
        if entity_id is None or biro_id is None or not bureau or amount is None or amount <= 0:
            continue
        key = (entity_id, biro_id)
        item = group.setdefault(key, dict(label=f"{entity or 'Entity ' + str(entity_id)} · {bureau}", amount=Decimal("0")))
        item["amount"] += Decimal(str(amount))
    result = {}
    for kind, group in groups.items():
        result[kind + "_count"] = len(group)
        result[kind + "_amount"] = sum((r["amount"] for r in group.values()), Decimal("0"))
        result[kind + "_bureaus"] = sorted(group.values(), key=lambda r: (-r["amount"], r["label"]))
    return result


def get_budget_performance_control(year, entity_id="all", biro_id="all", scope="all", fc="all", ci="all"):
    """Snapshot posisi + Pending Demand valid; filter mengikuti pemilik anggaran."""
    conn = get_db_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                WITH positions AS (
                    SELECT bm.budget_id, bm.entity_id, bm.biro_id, bm.budget_scope,
                           bm.funds_center_id, bm.commitment_item_id,
                           bm.current_budget, bm.consumable_budget, bm.consumed_budget,
                           bm.available_amount
                    FROM public.budget_master bm
                    WHERE bm.budget_year = %s
                      AND (%s = 'all' OR bm.entity_id::text = %s)
                      AND (%s = 'all' OR bm.biro_id::text = %s)
                      AND (%s = 'all' OR bm.budget_scope = %s)
                      AND (%s = 'all' OR bm.funds_center_id::text = %s)
                      AND (%s = 'all' OR bm.commitment_item_id::text = %s)
                ), demand AS (
                    SELECT br.budget_id, SUM(br.request_amount) AS pending, COUNT(DISTINCT br.request_id) AS pending_requests
                    FROM public.budget_request br
                    JOIN positions p ON p.budget_id = br.budget_id
                    WHERE br.request_status = 'Pending' AND br.mapping_status = 'Oke'
                    GROUP BY br.budget_id
                )
                SELECT p.budget_id, p.entity_id, p.biro_id, ue.unit_entity, b.biro_name,
                       p.budget_scope, fc.funds_center_code, ci.commitment_item_code,
                       ci.commitment_item_name, p.current_budget, p.consumable_budget,
                       p.consumed_budget, p.available_amount, COALESCE(d.pending, 0), COALESCE(d.pending_requests, 0)
                FROM positions p
                LEFT JOIN demand d ON d.budget_id = p.budget_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id = p.entity_id
                LEFT JOIN public.biro b ON b.biro_id = p.biro_id AND b.entity_id = p.entity_id
                LEFT JOIN public.funds_center fc ON fc.funds_center_id = p.funds_center_id
                LEFT JOIN public.commitment_item ci ON ci.commitment_item_id = p.commitment_item_id
                ORDER BY p.budget_id
            """, (year, entity_id, entity_id, biro_id, biro_id, scope, scope, fc, fc, ci, ci))
            result = build_budget_performance_control(cur.fetchall())
            try:
                # Penerima = pemilik target_budget_id, bukan donor atau Biro pengusul.
                # Filter tahun/scope/entity/FC/CI/Biro mengikuti budget target.
                cur.execute("""
                    SELECT ba.allocation_type, t.entity_id, t.biro_id, ue.unit_entity,
                           b.biro_name, SUM(ba.amount)
                    FROM public.budget_allocation ba
                    JOIN public.budget_request br ON br.request_id = ba.request_id
                    JOIN public.budget_master t ON t.budget_id = ba.target_budget_id
                    JOIN public.biro b ON b.biro_id = t.biro_id AND b.entity_id = t.entity_id
                    LEFT JOIN public.unit_entity ue ON ue.entity_id = t.entity_id
                    WHERE br.request_status = 'Approved'
                      AND ba.amount > 0
                      AND ba.allocation_type IN ('Open Budget', 'Reallocation FC_CI', 'Reallocation CI_Only')
                      AND t.budget_year = %s
                      AND (%s = 'all' OR t.entity_id::text = %s)
                      AND (%s = 'all' OR t.biro_id::text = %s)
                      AND (%s = 'all' OR t.budget_scope = %s)
                      AND (%s = 'all' OR t.funds_center_id::text = %s)
                      AND (%s = 'all' OR t.commitment_item_id::text = %s)
                    GROUP BY ba.allocation_type, t.entity_id, t.biro_id, ue.unit_entity, b.biro_name
                """, (year, entity_id, entity_id, biro_id, biro_id, scope, scope, fc, fc, ci, ci))
                result["movement"] = build_pc_movement(cur.fetchall())
            except psycopg2.Error:
                app.logger.exception("Gagal membaca Biro penerima alokasi untuk Performance & Control")
            return result
    finally:
        conn.close()


def get_executive_overview(year, entity_id, biro_id, scope="all", fc="all", ci="all", include_trend=True):
    from zoneinfo import ZoneInfo
    from collections import defaultdict
    now = datetime.now(ZoneInfo("Asia/Jakarta"))
    result = {
        "as_of": now.strftime("%d/%m/%Y %H:%M WIB"),
        "risk": {"status": "no-data", "biro_count": None, "shortage": None, "unassigned": 0, "rows": [], "total_positions": 0},
        "approval": {"status": "no-data", "pending": None, "oldest_days": None, "late": None},

    }
    conn = get_db_connection()
    try:
        with conn.cursor() as cur:
            # Risiko dihitung per budget_id. Biro adalah pemilik pos, bukan biro pengusul.
            cur.execute("""
                WITH positions AS (
                    SELECT bm.budget_id, bm.entity_id, bm.biro_id, bm.available_amount,
                           bm.current_budget, bm.consumable_budget, bm.consumed_budget
                    FROM public.budget_master bm
                    WHERE bm.budget_year = %s
                      AND (%s = 'all' OR bm.entity_id::text = %s)
                      AND (%s = 'all' OR bm.biro_id::text = %s)
                      AND (%s = 'all' OR bm.budget_scope = %s)
                      AND (%s = 'all' OR bm.funds_center_id::text = %s)
                      AND (%s = 'all' OR bm.commitment_item_id::text = %s)
                ), demand AS (
                    SELECT br.budget_id, SUM(br.request_amount) AS pending
                    FROM public.budget_request br
                    JOIN positions p ON p.budget_id = br.budget_id
                    WHERE br.request_status = 'Pending' AND br.mapping_status = 'Oke'
                    GROUP BY br.budget_id
                )
                SELECT p.budget_id, p.entity_id, p.biro_id, ue.unit_entity, b.biro_name,
                       p.available_amount, COALESCE(d.pending,0),
                       GREATEST(COALESCE(d.pending,0)-p.available_amount,0),
                       GREATEST(COALESCE(d.pending,0)-(p.current_budget-p.consumed_budget),0),
                       p.consumable_budget, p.consumed_budget
                FROM positions p LEFT JOIN demand d ON d.budget_id=p.budget_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id=p.entity_id
                LEFT JOIN public.biro b ON b.biro_id=p.biro_id AND b.entity_id=p.entity_id
                ORDER BY 8 DESC, p.budget_id
            """, (year, entity_id, entity_id, biro_id, biro_id, scope, scope, fc, fc, ci, ci))
            positions = cur.fetchall()
            groups = defaultdict(lambda: {"shortage": Decimal("0"), "pending": Decimal("0"),
                                          "available": Decimal("0"), "beyond": Decimal("0"), "positions": 0})
            risky_biros = set()
            total_shortage = Decimal("0")
            unassigned = Decimal("0")
            warn = False
            for bid, eid, bi, entity, name, available, pending, shortage, beyond, consumable, consumed in positions:
                total_shortage += shortage
                if shortage > 0:
                    if bi is not None and name is not None:
                        risky_biros.add((eid, bi))
                    else:
                        unassigned += shortage
                if consumable > 0 and consumed / consumable >= Decimal("0.9"):
                    warn = True
                if shortage <= 0:
                    continue
                key = (eid, bi)
                g = groups[key]
                g.update(entity=entity or "—", biro=name or "Tanpa Biro")
                g["available"] += available
                g["pending"] += pending
                g["shortage"] += shortage
                g["beyond"] += beyond
                g["positions"] += 1
            risk = result["risk"]
            if positions:
                risk.update(status="critical" if total_shortage > 0 else "warning" if warn else "normal",
                            biro_count=len(risky_biros), shortage=total_shortage, unassigned=unassigned,
                            total_positions=len(positions))
                risk["rows"] = sorted(groups.values(), key=lambda g:g["shortage"], reverse=True)
            # Filter Biro approval mengacu pada pengguna (konsisten dengan monitor lama).
            cur.execute("""
                SELECT COUNT(*),
                    MAX(GREATEST((CURRENT_TIMESTAMP AT TIME ZONE 'Asia/Jakarta')::date -
                        (br.request_date AT TIME ZONE 'Asia/Jakarta')::date, 0)),
                    COUNT(*) FILTER (WHERE (CURRENT_TIMESTAMP AT TIME ZONE 'Asia/Jakarta')::date -
                        (br.request_date AT TIME ZONE 'Asia/Jakarta')::date > 3)
                FROM public.budget_request br
                LEFT JOIN public.budget_master bm ON bm.budget_id=br.budget_id
                JOIN public.users u ON u.user_id=br.user_id
                WHERE br.request_status='Pending'
                  AND (bm.budget_year=%s OR (bm.budget_id IS NULL AND
                       EXTRACT(YEAR FROM br.request_date AT TIME ZONE 'Asia/Jakarta')=%s))
                  AND (%s='all' OR br.entity_id::text=%s)
                  AND (%s='all' OR u.biro_id::text=%s)
                  AND (%s='all' OR bm.budget_scope=%s)
                  AND (%s='all' OR bm.funds_center_id::text=%s)
                  AND (%s='all' OR bm.commitment_item_id::text=%s)
            """, (year, year, entity_id, entity_id, biro_id, biro_id, scope, scope, fc, fc, ci, ci))
            count, oldest, late = cur.fetchone()
            result["approval"].update(pending=count, oldest_days=oldest, late=late,
                status="warning" if late else "normal")
    finally:
        conn.close()

    if include_trend:
        result["trend"] = get_dashboard_trend_data(year, entity_id, biro_id, scope, fc, ci)
    return result


def get_dashboard_trend_data(year, entity_id, biro_id, scope="all", fc="all", ci="all"):
    """Read-only PNL/RKAP query; also used by the local chart filter."""
    from zoneinfo import ZoneInfo
    now = datetime.now(ZoneInfo("Asia/Jakarta"))
    trend = {"status": "no-data", "rows": [], "labels": [], "rkap": [], "pnl": [], "ratio": None,
                  "rkap_total": None, "pnl_total": None, "last_month": None, "variance": None,
                  "note": "Belum ada data PNL atau RKAP aktif untuk filter ini.", "coverage_note": "",
                  "variance_note": "Belum dapat dibandingkan: cut-off historis Consumed Budget belum terverifikasi."}
    trend.update(rkap_monthly=[], pnl_monthly=[], delta=None)
    # Dimensi trend hanya Entity dan CI. Jangan memperluas filter secara diam-diam.
    if biro_id != "all" or scope != "all" or fc != "all":
        trend["note"] = "PNL/RKAP tidak memiliki dimensi Biro, Scope, atau Funds Center. Pilih Semua untuk menampilkan grafik."
        trend["variance_note"] = "Cakupan filter tidak sebanding."
        return trend

    # Koneksi terpisah: kegagalan sumber trend tidak menghilangkan KPI/risk lainnya.
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor() as cur:
            # Pilih versi per bulan DAN jenis data, bukan menjumlahkan semua versi.
            # Pointer periode aktif diprioritaskan jika jenisnya sesuai. Jika tidak
            # ada pointer yang sesuai, gunakan versi ACTIVE terbaru untuk jenis itu.
            # ARCHIVED tanpa pointer, DRAFT, VALIDATED, FAILED tidak dipakai.
            cur.execute("""
                WITH import_months AS (
                    SELECT DISTINCT tm.fiscal_year, tm.month, tm.trend_import_id
                    FROM public.budget_trend_monthly tm
                    WHERE tm.fiscal_year=%s
                    UNION
                    SELECT ap.fiscal_year, ap.month, ap.trend_import_id
                    FROM public.budget_trend_active_period ap
                    WHERE ap.fiscal_year=%s
                ), candidates AS (
                    SELECT im.fiscal_year, im.month, im.trend_import_id,
                           ti.update_type, ti.update_scope, metric.name AS metric,
                           (ap.trend_import_id IS NOT NULL) AS is_pointer,
                           ROW_NUMBER() OVER (
                               PARTITION BY im.fiscal_year, im.month, metric.name
                               ORDER BY (ap.trend_import_id IS NOT NULL) DESC,
                                        ti.version_number DESC, ti.uploaded_at DESC,
                                        ti.trend_import_id DESC
                           ) AS rn
                    FROM import_months im
                    JOIN public.budget_trend_import ti
                      ON ti.trend_import_id=im.trend_import_id
                     AND ti.fiscal_year=im.fiscal_year
                    LEFT JOIN public.budget_trend_active_period ap
                      ON ap.fiscal_year=im.fiscal_year AND ap.month=im.month
                     AND ap.trend_import_id=im.trend_import_id
                    CROSS JOIN (VALUES ('RKAP'), ('REALIZATION')) AS metric(name)
                    WHERE (ti.status='ACTIVE' OR
                          (ti.status='ARCHIVED' AND ap.trend_import_id IS NOT NULL))
                      AND (ti.update_type='BOTH' OR ti.update_type=metric.name)
                      AND (ti.update_scope='FULL_YEAR' OR ti.reporting_month=im.month)
                )
                SELECT c.month, c.metric, c.trend_import_id, c.update_type,
                       c.update_scope, c.is_pointer, COUNT(tm.trend_monthly_id),
                       SUM(CASE WHEN c.metric='RKAP' THEN tm.rkap_amount
                                ELSE tm.realization_amount END)
                FROM candidates c
                LEFT JOIN public.budget_trend_monthly tm
                  ON tm.trend_import_id=c.trend_import_id
                  AND tm.fiscal_year=c.fiscal_year AND tm.month=c.month
                  AND (%s='all' OR tm.entity_id::text=%s)
                  AND (%s='all' OR tm.commitment_item_id::text=%s)
                WHERE c.rn=1
                GROUP BY c.month, c.metric, c.trend_import_id, c.update_type,
                         c.update_scope, c.is_pointer
                ORDER BY c.month, c.metric
            """, (year, year, entity_id, entity_id, ci, ci))
            rows = cur.fetchall()
    except psycopg2.Error:
        app.logger.exception("Gagal membaca periode aktif PNL/RKAP untuk Executive Overview")
        trend["note"] = "Data PNL/RKAP belum dapat dimuat."
        return trend
    finally:
        if conn is not None:
            conn.close()

    # Nilai nominal per bulan dijumlahkan menjadi akumulasi.
    # Grafik menunjukkan bulan yang memiliki data; tidak mengisi bulan kosong
    # dengan nol. RKAP dapat tampil sampai akhir tahun, PNL sampai bulan berjalan
    # jika ada impor aktual. Rasio resmi hanya menggunakan bulan selesai dan
    # cakupan berurutan dari Januari pada kedua seri.
    max_actual = 12 if year < now.year else now.month if year == now.year else 0
    max_closed = 12 if year < now.year else now.month - 1 if year == now.year else 0
    names = ["Jan","Feb","Mar","Apr","Mei","Jun","Jul","Agu","Sep","Okt","Nov","Des"]
    series = {"RKAP": {}, "REALIZATION": {}}
    source = {}
    for month, metric, import_id, typ, update_scope, pointer, count, value in rows:
        source[(month, metric)] = (import_id, typ, update_scope, pointer, count)
        if count and value is not None and (metric == "RKAP" or month <= max_actual):
            series[metric][month] = value

    for month in range(1, 13):
        if not any((month, metric) in source for metric in series):
            continue
        plan_src = source.get((month, "RKAP"))
        actual_src = source.get((month, "REALIZATION"))
        trend["rows"].append({
            "month": names[month-1],
            "rkap_source": (f"#{plan_src[0]} · {plan_src[1]}" if plan_src else None),
            "pnl_source": (f"#{actual_src[0]} · {actual_src[1]}" if actual_src else None),
            "rkap_records": plan_src[4] if plan_src else 0,
            "pnl_records": actual_src[4] if actual_src else 0,
            "rkap": series["RKAP"].get(month),
            "pnl": series["REALIZATION"].get(month),
            "paired": month <= max_closed and month in series["RKAP"] and month in series["REALIZATION"]
        })

    available_months = set(series["RKAP"]) | set(series["REALIZATION"])
    if not available_months:
        return trend

    plot_end = max(available_months)
    trend["labels"] = names[:plot_end]
    trend["rkap_monthly"] = [float(series["RKAP"][month]) if month in series["RKAP"] else None for month in range(1,plot_end+1)]
    trend["pnl_monthly"] = [float(series["REALIZATION"][month]) if month in series["REALIZATION"] else None for month in range(1,plot_end+1)]
    incomplete = []
    for metric, key in (("RKAP", "rkap"), ("REALIZATION", "pnl")):
        data = series[metric]
        running = Decimal("0")
        for month in range(1, plot_end+1):
            if month in data:
                running += data[month]
                trend[key].append(float(running))
            else:
                trend[key].append(None)
        if data and any(month not in data for month in range(1,max(data)+1)):
            incomplete.append("RKAP" if metric == "RKAP" else "PNL")

    # Total dan rasio hanya sampai bulan selesai terakhir yang sama, tanpa gap.
    rkap_sum = pnl_sum = Decimal("0")
    for month in range(1, max_closed+1):
        if month not in series["RKAP"] or month not in series["REALIZATION"]:
            break
        rkap_sum += series["RKAP"][month]
        pnl_sum += series["REALIZATION"][month]
        trend["last_month"] = month
    if trend["last_month"]:
        ratio = float(pnl_sum / rkap_sum * 100) if rkap_sum > 0 else None
        trend.update(rkap_total=rkap_sum, pnl_total=pnl_sum, ratio=ratio,
                     status="critical" if ratio is not None and ratio > 110 else
                            "warning" if ratio is not None and ratio < 90 else "no-data")
        trend["delta"] = pnl_sum - rkap_sum
        trend["ratio_period"] = f"Jan–{names[trend['last_month']-1]} {year}"
    if incomplete:
        trend["coverage_note"] = "Akumulasi termasuk bulan yang tersedia saja; data " + " dan ".join(incomplete) + " belum lengkap."
    elif not series["RKAP"] or not series["REALIZATION"]:
        trend["coverage_note"] = "Salah satu seri belum memiliki data aktif."
    trend["note"] = ("Nominal bulanan dari versi aktif per jenis data; " 
                     "rasio menggunakan bulan selesai yang sama dan berurutan sejak Januari.")
    return trend


def build_budget_movement_metrics(rows, year, as_of=None):
    """Aggregate the selected allocation ledger for Budget Movement V2 only."""
    from calendar import monthrange
    from zoneinfo import ZoneInfo

    year = int(year)
    today = as_of or datetime.now(ZoneInfo("Asia/Jakarta")).date()
    zero = Decimal("0")
    rows = list(rows)
    opened = [r for r in rows if r["kind"] == "open"]
    moved = [r for r in rows if r["kind"] == "reallocation"]

    def nominal(items):
        return sum((Decimal(r["amount"]) for r in items), zero)

    def bureaux(sides):
        return {(s["entity_id"], s["biro_id"]) for s in sides
                if s.get("entity_id") and s.get("biro_id")}

    def summary(items, transfer=False):
        receivers = bureaux(r["target"] for r in items)
        senders = bureaux(r["source"] for r in items) if transfer else set()
        return dict(amount=str(nominal(items)), requests=len({r["request"] for r in items}),
                    bureaus=len(receivers | senders), receivers=len(receivers), senders=len(senders))

    def group_key(s, dim):
        if dim == "entity":
            return (s.get("entity_id"),)
        if dim == "biro":
            return (s.get("entity_id"), s.get("biro_id"))
        if dim == "ci":
            return (s.get("commitment_item_id"),)
        if dim == "fc":
            return (s.get("funds_center_id"),)
        return (s.get("budget_id"),)

    def group_labels(s, dim):
        def label(k):
            return str(s.get(k) or "Tidak Teridentifikasi").upper()
        if dim == "entity":
            return label("entity"), ""
        if dim == "biro":
            return label("biro"), label("entity")
        if dim == "ci":
            return label("ci"), ""
        if dim == "fc":
            return label("fc"), ""
        return label("biro"), " · ".join((label("entity"), s.get("fc") or "—", s.get("ci") or "—"))

    def grouped(dim):
        groups = {}
        def add(s, r, kind):
            if not s.get("match"):
                return
            key = group_key(s, dim)
            if key not in groups:
                label, sublabel = group_labels(s, dim)
                groups[key] = dict(label=label, sublabel=sublabel, open=zero,
                                   incoming=zero, outgoing=zero, row_ids=set())
            g = groups[key]
            g[kind] += Decimal(r["amount"])
            g["row_ids"].add(r["id"])
        for r in opened:
            add(r["target"], r, "open")
        for r in moved:
            add(r["target"], r, "incoming")
            add(r["source"], r, "outgoing")
        return [dict(label=g["label"], sublabel=g["sublabel"],
                     open=str(g["open"]), incoming=str(g["incoming"]), outgoing=str(g["outgoing"]),
                     received=str(g["open"] + g["incoming"]),
                     change=str(g["open"] + g["incoming"] - g["outgoing"]),
                     row_ids=sorted(g["row_ids"])) for g in groups.values()]

    def bucket(period, future):
        return dict(period=period, future=future, open_amount=zero, reallocation_amount=zero,
                    open_requests=set(), reallocation_requests=set())

    monthly = [bucket(m, date(year, m, 1) > today) for m in range(1, 13)]
    daily = [[bucket(d, date(year, m, d) > today)
              for d in range(1, monthrange(year, m)[1] + 1)] for m in range(1, 13)]
    outside, missing_sides = 0, 0
    for r in rows:
        if not r["target"].get("budget_id") or (r["kind"] == "reallocation" and not r["source"].get("budget_id")):
            missing_sides += 1
        try:
            dt = date.fromisoformat(r["date"] or "")
        except (ValueError, TypeError):
            dt = None
        if dt is None or dt.year != year or dt > today:
            outside += 1
            continue
        kind = r["kind"]
        for b in (monthly[dt.month - 1], daily[dt.month - 1][dt.day - 1]):
            b[kind + "_amount"] += Decimal(r["amount"])
            b[kind + "_requests"].add(r["request"])

    def serialize(b):
        return {k: str(v) if isinstance(v, Decimal) else len(v) if isinstance(v, set) else v
                for k, v in b.items()}

    incoming_open = nominal(r for r in opened if r["target"].get("match"))
    incoming_transfer = nominal(r for r in moved if r["target"].get("match"))
    outgoing_transfer = nominal(r for r in moved if r["source"].get("match"))
    return dict(
        summary=dict(open=summary(opened), reallocation=summary(moved, True)),
        groups={d: grouped(d) for d in ("entity", "biro", "ci", "fc", "detail")},
        totals=dict(open=str(incoming_open), incoming=str(incoming_transfer),
                    outgoing=str(outgoing_transfer), received=str(incoming_open + incoming_transfer),
                    change=str(incoming_open + incoming_transfer - outgoing_transfer)),
        trend=[serialize(b) for b in monthly],
        daily_trend=[[serialize(b) for b in month] for month in daily],
        as_of=today.isoformat(), invalid_trend_dates=outside, missing_sides=missing_sides,
        cross_filter_count=sum(1 for r in moved if bool(r["source"].get("match")) != bool(r["target"].get("match")))
    )


def get_budget_movement(year, entity_id="all", biro_id="all", scope="all", fc="all", ci="all"):
    """Read-only allocation ledger. A transfer is selected once if either endpoint matches.
    Date is the latest applicable approval decision, not a fabricated allocation timestamp.
    """
    from zoneinfo import ZoneInfo
    from datetime import timezone
    filters = (entity_id, biro_id, scope, fc, ci)
    def endpoint(alias):
        return ' AND '.join([f'{alias}.budget_year = %s'] + [
            f'(%s = \'all\' OR {alias}.{col}::text = %s)' for col in
            ('entity_id','biro_id','budget_scope','funds_center_id','commitment_item_id')])
    def params():
        return [year] + [str(v) for value in filters for v in (value,value)]
    def fields(a, prefix):
        return ', '.join(f'{a}.{col} AS {prefix}_{col}' for col in
                         ('budget_id','entity_id','biro_id','commitment_item_id','funds_center_id'))
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute(f'''
                SELECT ba.allocation_id, ba.request_id, ba.allocation_type, ba.amount,
                       d.decision_date, {fields('t','t')}, {fields('s','s')},
                       te.unit_entity AS t_entity, se.unit_entity AS s_entity,
                       tb.biro_name AS t_biro, sb.biro_name AS s_biro,
                       tc.commitment_item_code AS t_ci, sc.commitment_item_code AS s_ci,
                       tf.funds_center_code AS t_fc, sf.funds_center_code AS s_fc,
                       ({endpoint('t')}) AS t_match, ({endpoint('s')}) AS s_match
                FROM public.budget_allocation ba
                JOIN public.budget_request br ON br.request_id=ba.request_id
                LEFT JOIN public.budget_master t ON t.budget_id=ba.target_budget_id
                LEFT JOIN public.budget_master s ON s.budget_id=ba.source_budget_id
                LEFT JOIN public.unit_entity te ON te.entity_id=t.entity_id
                LEFT JOIN public.unit_entity se ON se.entity_id=s.entity_id
                LEFT JOIN public.biro tb ON tb.biro_id=t.biro_id AND tb.entity_id=t.entity_id
                LEFT JOIN public.biro sb ON sb.biro_id=s.biro_id AND sb.entity_id=s.entity_id
                LEFT JOIN public.commitment_item tc ON tc.commitment_item_id=t.commitment_item_id
                LEFT JOIN public.commitment_item sc ON sc.commitment_item_id=s.commitment_item_id
                LEFT JOIN public.funds_center tf ON tf.funds_center_id=t.funds_center_id
                LEFT JOIN public.funds_center sf ON sf.funds_center_id=s.funds_center_id
                LEFT JOIN LATERAL (
                    SELECT ad.decision_date FROM public.approval_decision ad
                    WHERE ad.request_id=ba.request_id
                      AND ad.decision IN ('Approve','Open Budget','Approve with Reallocation')
                    ORDER BY ad.decision_date DESC NULLS LAST, ad.approval_id DESC LIMIT 1
                ) d ON TRUE
                WHERE br.request_status='Approved' AND ba.amount>0
                  AND ba.allocation_type IN ('Open Budget','Reallocation FC_CI','Reallocation CI_Only')
                  AND (t.budget_year=%s OR s.budget_year=%s)
                ORDER BY ba.allocation_id
            ''', params()+params()+[year,year])
            rows = cur.fetchall()
        result=[]
        for r in rows:
            opened = r['allocation_type']=='Open Budget'
            if not (r['t_match'] or (not opened and r['s_match'])):
                continue
            dt=r['decision_date']
            if isinstance(dt,datetime):
                if dt.tzinfo is None: dt=dt.replace(tzinfo=timezone.utc)
                dt=dt.astimezone(ZoneInfo('Asia/Jakarta')).date()
            def side(p):
                return {k: str(r[p+'_'+k]) if r[p+'_'+k] is not None else None for k in
                        ('budget_id','entity_id','biro_id','commitment_item_id','funds_center_id','entity','biro','ci','fc')} | {'match':bool(r[p+'_match'])}
            result.append(dict(id=str(r['allocation_id']), request=str(r['request_id']),
                               kind='open' if opened else 'reallocation', amount=str(r['amount']),
                               date=dt.isoformat() if isinstance(dt,date) else None,
                               target=side('t'), source=side('s')))
        return dict(ok=True, rows=result, metrics=build_budget_movement_metrics(result, year))
    except psycopg2.Error:
        app.logger.exception('Gagal membaca Budget Movement')
        return dict(ok=False, rows=[])
    finally:
        if conn is not None: conn.close()


def get_budget_pnl_comparison(year, entity_id='all', biro_id='all', ci='all'):
    """Read-only source preview. Comparison requires an explicitly verified NRM cut-off."""
    from zoneinfo import ZoneInfo
    from collections import defaultdict
    now = datetime.now(ZoneInfo('Asia/Jakarta'))
    cutoff = os.getenv('SILOG_NRM_CUTOFF', '').strip()
    closed = 12 if year < now.year else now.month - 1 if year == now.year else 0
    verified = cutoff in [f'{year}-{m:02d}' for m in range(1, closed+1)]
    end = int(cutoff[-2:]) if verified else closed
    result = dict(nrm=None, pnl=None, gap=None, pct=None, absolute=None, rows=[], entities=[], cis=[],
                  comparable=False, period=None, note='', missing=0, error=False)
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor() as cur:
            cur.execute('''SELECT bm.entity_id, bm.commitment_item_id, ue.unit_entity,
                ci.commitment_item_code, COUNT(*), COUNT(bm.consumed_budget), SUM(bm.consumed_budget)
                FROM public.budget_master bm
                LEFT JOIN public.unit_entity ue ON ue.entity_id=bm.entity_id
                LEFT JOIN public.commitment_item ci ON ci.commitment_item_id=bm.commitment_item_id
                WHERE bm.budget_year=%s AND (%s='all' OR bm.entity_id::text=%s)
                AND (%s='all' OR bm.biro_id::text=%s) AND (%s='all' OR bm.commitment_item_id::text=%s)
                GROUP BY bm.entity_id,bm.commitment_item_id,ue.unit_entity,ci.commitment_item_code''',
                (year,entity_id,entity_id,biro_id,biro_id,ci,ci))
            nrm = {(e,c):(name,code, val if count==valid else None) for e,c,name,code,count,valid,val in cur.fetchall()}
            if nrm and all(v[2] is not None for v in nrm.values()):
                result['nrm'] = sum(v[2] for v in nrm.values())
            if biro_id != 'all':
                result['note']='PNL belum memiliki dimensi Biro. Hanya nominal NRM untuk Biro terpilih ditampilkan.'
                result['rows']=[dict(entity=v[0],ci=v[1],nrm=v[2],pnl=None,gap=None,pct=None) for v in nrm.values()]
                return result
            cur.execute('''WITH import_months AS (
                SELECT DISTINCT fiscal_year,month,trend_import_id FROM public.budget_trend_monthly WHERE fiscal_year=%s
                UNION SELECT fiscal_year,month,trend_import_id FROM public.budget_trend_active_period WHERE fiscal_year=%s
            ), candidates AS (
                SELECT im.*, ROW_NUMBER() OVER(PARTITION BY im.fiscal_year,im.month
                  ORDER BY (ap.trend_import_id IS NOT NULL) DESC,ti.version_number DESC,ti.uploaded_at DESC,ti.trend_import_id DESC) rn
                FROM import_months im JOIN public.budget_trend_import ti ON ti.trend_import_id=im.trend_import_id AND ti.fiscal_year=im.fiscal_year
                LEFT JOIN public.budget_trend_active_period ap ON ap.fiscal_year=im.fiscal_year AND ap.month=im.month AND ap.trend_import_id=im.trend_import_id
                WHERE (ti.status='ACTIVE' OR (ti.status='ARCHIVED' AND ap.trend_import_id IS NOT NULL))
                  AND ti.update_type IN ('BOTH','REALIZATION') AND (ti.update_scope='FULL_YEAR' OR ti.reporting_month=im.month)
                  AND im.month BETWEEN 1 AND %s
            ) SELECT c.month,tm.entity_id,tm.commitment_item_id,ue.unit_entity,ci.commitment_item_code,
                COUNT(*),COUNT(tm.realization_amount),SUM(tm.realization_amount)
                FROM candidates c JOIN public.budget_trend_monthly tm ON tm.trend_import_id=c.trend_import_id AND tm.fiscal_year=c.fiscal_year AND tm.month=c.month
                LEFT JOIN public.unit_entity ue ON ue.entity_id=tm.entity_id
                LEFT JOIN public.commitment_item ci ON ci.commitment_item_id=tm.commitment_item_id
                WHERE c.rn=1 AND (%s='all' OR tm.entity_id::text=%s) AND (%s='all' OR tm.commitment_item_id::text=%s)
                GROUP BY c.month,tm.entity_id,tm.commitment_item_id,ue.unit_entity,ci.commitment_item_code''',
                (year,year,end,entity_id,entity_id,ci,ci))
            monthly=defaultdict(dict); labels={}
            for m,e,c,name,code,count,valid,val in cur.fetchall():
                monthly[e,c][m]=val if count==valid else None
                labels[e,c]=(name,code)
        months=set(range(1,end+1))
        pnl={k:sum(v.values()) if set(v)==months and all(x is not None for x in v.values()) else None for k,v in monthly.items()}
        if pnl and all(v is not None for v in pnl.values()): result['pnl']=sum(pnl.values())
        result['period']=f'Jan–{end:02d}/{year}' if end else None
        keys=set(nrm)|set(pnl)
        result['missing']=sum(k not in nrm or nrm[k][2] is None or pnl.get(k) is None or None in k for k in keys)
        result['comparable']=bool(keys and verified and not result['missing'])
        result['note']=('Cut-off NRM belum terverifikasi. Nominal sumber ditampilkan terpisah; selisih belum dihitung.' if not verified else
                        'Data pasangan Entity + CI belum lengkap; selisih ditahan.' if result['missing'] else
                        'Tidak ada data pada cakupan ini.' if not keys else f'Cut-off terkonfirmasi: {cutoff}.')
        for k in sorted(keys,key=str):
            name,code,n=nrm.get(k,(*labels.get(k,(None,None)),None)); p=pnl.get(k)
            g=n-p if result['comparable'] else None
            result['rows'].append(dict(entity=name or 'Tidak teridentifikasi',ci=code or 'Tidak teridentifikasi',nrm=n,pnl=p,gap=g,pct=g*100/abs(p) if g is not None and p else None))
        if result['comparable']:
            g=result['nrm']-result['pnl']; result.update(gap=g,pct=g*100/abs(result['pnl']) if result['pnl'] else None,absolute=sum(abs(r['gap']) for r in result['rows']))
        for field,out in [('entity','entities'),('ci','cis')]:
            groups=defaultdict(list)
            for r in result['rows']: groups[r[field]].append(r)
            for label,rs in groups.items():
                def total(k): return sum(r[k] for r in rs) if all(r[k] is not None for r in rs) else None
                result[out].append(dict(label=label,nrm=total('nrm'),pnl=total('pnl'),gap=total('gap')))
            result[out].sort(key=lambda r:(-abs(r['gap']) if r['gap'] is not None else 0,r['label']))
        return result
    except psycopg2.Error:
        app.logger.exception('Gagal membaca sumber Budgetting vs PNL')
        return dict(nrm=None,pnl=None,gap=None,pct=None,absolute=None,rows=[],entities=[],cis=[],comparable=False,period=None,note='Data sumber gagal dimuat.',missing=0,error=True)
    finally:
        if conn is not None: conn.close()


# halaman dashboard berdasarkan role
# ---- Waktu Refresh Data Budget terakhir (hanya untuk tampilan) ----
REFRESH_STATUS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "refresh_status.json")
BULAN_INDONESIA = ("Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
                   "Agustus", "September", "Oktober", "November", "Desember")


def simpan_waktu_refresh(waktu):
    try:
        import json
        with open(REFRESH_STATUS_FILE, "w", encoding="utf-8") as f:
            json.dump({"last_refresh_at": waktu.isoformat()}, f)
    except Exception:
        app.logger.warning("Gagal mencatat waktu refresh", exc_info=True)


def baca_waktu_refresh():
    try:
        import json
        with open(REFRESH_STATUS_FILE, encoding="utf-8") as f:
            waktu = datetime.fromisoformat(json.load(f)["last_refresh_at"])
        return f"Data {waktu.day} {BULAN_INDONESIA[waktu.month - 1]} {waktu.year}, {waktu:%H.%M} WIB"
    except Exception:
        return None


@app.route("/dashboard")
def dashboard():

    # Validasi login
    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))

    role = session.get("role")

    # dashboard approval
    if role == "Approval":

        try:
            # Ambil pilihan filter Approval
            options = get_approval_budget_options()

            if not options["years"]:
                flash(
                    "Data budget NRM belum tersedia",
                    "warning"
                )
                return redirect(url_for("profil_approval"))

            # Filter tahun
            selected_year = request.args.get(
                "year",
                type=int
            )

            if selected_year not in options["years"]:
                selected_year = options["years"][0]

            # Filter budget scope
            selected_scope = request.args.get(
                "scope",
                "all"
            )

            if selected_scope not in (
                "all",
                "FC_CI",
                "CI_ONLY"
            ):
                selected_scope = "all"

            # Filter entity
            selected_entity = request.args.get(
                "entity_id",
                "all"
            )

            # Filter funds center
            selected_fc = request.args.get(
                "funds_center_id",
                "all"
            )

            # Filter commitment item
            selected_ci = request.args.get(
                "commitment_item_id",
                "all"
            )

            # Filter biro
            selected_biro = request.args.get(
                "biro_id",
                "all"
            )

            # Validasi pilihan filter entity
            valid_entities = {
                str(item["id"])
                for item in options["entities"]
            }

            # Validasi pilihan filter funds center
            valid_fcs = {
                str(item["id"])
                for item in options["funds_centers"]
            }

            # Validasi pilihan filter commitment item
            valid_cis = {
                str(item["id"])
                for item in options["commitment_items"]
            }

            valid_biros = {
                str(item["id"])
                for item in options["biros"]
            }

            if (
                selected_entity != "all"
                and selected_entity not in valid_entities
            ):
                selected_entity = "all"

            if (
                selected_fc != "all"
                and selected_fc not in valid_fcs
            ):
                selected_fc = "all"

            if (
                selected_ci != "all"
                and selected_ci not in valid_cis
            ):
                selected_ci = "all"

            if (
                selected_biro != "all"
                and selected_biro not in valid_biros
            ):
                selected_biro = "all"

            # Filter Biro harus konsisten dengan Entity.
            if selected_entity != "all" and selected_biro != "all" and not any(
                str(item["id"]) == selected_biro and str(item["entity_id"]) == selected_entity
                for item in options["biros"]
            ):
                selected_biro = "all"

            active_tab = request.args.get("tab", "overview")
            if active_tab in ("anggaran", "risk"):
                active_tab = "performance"
            if active_tab not in ("overview", "performance", "realization", "risk", "approval", "movement", "planning", "reconciliation"):
                active_tab = "overview"

            # Budgetting vs PNL; alias planning/realization dipertahankan untuk menu lama.
            if active_tab in ("planning", "realization", "reconciliation"):
                return render_template(
                    "dashboard_budget_tren.html",
                    username=session.get("username"),
                    budget_years=options["years"],
                    entity_options=options["entities"],
                    biro_options=options["biros"],
                    commitment_item_options=options["commitment_items"],
                    selected_year=selected_year,
                    selected_entity=selected_entity,
                    selected_biro=selected_biro,
                    selected_ci=selected_ci,
                    active_tab="reconciliation",
                    comparison=get_budget_pnl_comparison(selected_year, selected_entity, selected_biro, selected_ci)
                )

            # Ambil data dashboard Approval
            dashboard_data = get_approval_budget_data(
                budget_year=selected_year,
                budget_scope=selected_scope,
                entity_id=selected_entity,
                funds_center_id=selected_fc,
                commitment_item_id=selected_ci,
                biro_id=selected_biro
            )

            approval_monitor = (
                get_dashboard_approval_monitor(selected_year, selected_entity, selected_biro, selected_scope, selected_fc, selected_ci, entity_options=options["entities"])
                if active_tab == "approval" else None
            )
            executive = (
                get_executive_overview(selected_year, selected_entity, selected_biro,
                                       selected_scope, selected_fc, selected_ci,
                                       include_trend=(active_tab == "realization"))
                if active_tab in ("overview", "risk", "realization") else None
            )
            performance_control = (
                get_budget_performance_control(selected_year, selected_entity, selected_biro,
                                               selected_scope, selected_fc, selected_ci)
                if active_tab == "performance" else None
            )
            budget_overview = None
            if active_tab == "overview":
                budget_overview = build_budget_overview(
                    dashboard_data["summary"], dashboard_data["visualization_data"]
                )
                budget_overview["movement"] = get_budget_overview_movement(
                    selected_year, selected_entity, selected_biro, selected_scope,
                    selected_fc, selected_ci
                )

            budget_movement = get_budget_movement(selected_year, selected_entity, selected_biro, selected_scope, selected_fc, selected_ci) if active_tab == "movement" else None

            # Tampilkan dashboard Approval
            return render_template(
                "dashboard_approval.html",

                username=session.get("username"),

                # Data pilihan filter
                budget_years=options["years"],
                entity_options=options["entities"],
                funds_center_options=options["funds_centers"],
                commitment_item_options=options["commitment_items"],
                biro_options=options["biros"],

                # Filter yang sedang digunakan
                selected_year=selected_year,
                selected_scope=selected_scope,
                selected_entity=selected_entity,
                selected_fc=selected_fc,
                selected_ci=selected_ci,
                selected_biro=selected_biro,

                # Data dashboard
                active_tab=active_tab,
                budget_overview=budget_overview,
                performance_control=performance_control,
                executive=executive,
                approval_monitor=approval_monitor,
                budget_movement=budget_movement,
                summary=dashboard_data["summary"],
                scope_summary=dashboard_data["scope_summary"],
                visualization_data=dashboard_data["visualization_data"],
                data_as_of=baca_waktu_refresh()
            )

        except psycopg2.Error:
            app.logger.exception(
                "Gagal memuat Dashboard Budgeting Approval"
            )

            flash(
                "Dashboard Budgeting Approval gagal dimuat",
                "danger"
            )

            return redirect(url_for("profil_approval"))

    # validasi role pengusul
    if role != "Pengusul":
        session.clear()
        return redirect(url_for("login"))

    user_id = session["user_id"]

    try:

        # Daftar periode yang tersedia
        budget_years = get_budget_years(user_id)

        if not budget_years:
            flash(
                "Data budget untuk Biro ini belum tersedia",
                "warning"
            )
            return redirect(url_for("profil"))

        # Filter tahun
        selected_year = request.args.get(
            "year",
            type=int
        )

        if selected_year not in budget_years:
            selected_year = budget_years[0]

        # Daftar entity sesuai kode biro
        entity_options = get_pengusul_entity_options(user_id)

        # Filter entity
        selected_entity_id = request.args.get(
            "entity_id",
            "all"
        )

        allowed_entity_ids = {
            str(item["entity_id"])
            for item in entity_options
        }

        if selected_entity_id != "all":

            if selected_entity_id not in allowed_entity_ids:
                flash(
                    "Unit Entity tidak valid",
                    "danger"
                )
                return redirect(url_for("dashboard"))

        # Ubah entity ID menjadi integer atau None
        entity_filter = (
            None
            if selected_entity_id == "all"
            else int(selected_entity_id)
        )

        # Ringkasan budget
        budget_summary = get_pengusul_budget_summary(
            user_id,
            selected_year,
            entity_filter
        )

        # Mengambil lima commitment item terbesar
        top5_details = get_pengusul_top5_details(
            user_id,
            selected_year,
            entity_filter
        )

        # Tampilkan dashboard Pengusul
        return render_template(
            "dashboard_pengusul.html",

            username=session.get("username"),

            budget_summary=budget_summary,

            budget_years=budget_years,

            selected_year=selected_year,

            entity_options=entity_options,

            selected_entity_id=selected_entity_id,

            top5_details=top5_details,

            data_as_of=baca_waktu_refresh()
        )

    except psycopg2.Error:

        app.logger.exception(
            "Gagal memuat dashboard pengusul"
        )

        flash(
            "Dashboard gagal dimuat",
            "danger"
        )

        return redirect(url_for("profil"))


# halaman budget detail pengusul
@app.route("/budget-detail")
def budget_detail_pengusul():

    # Validasi login
    if not session.get("user_id"):
        flash(
            "Silakan login terlebih dahulu",
            "warning"
        )
        return redirect(url_for("login"))

    # khusus role pengusul
    if session.get("role") != "Pengusul":
        return redirect(url_for("dashboard"))

    user_id = session["user_id"]

    try:

        # 1. ambil tahun yang tersedia
        budget_years = get_budget_years(user_id)

        if not budget_years:
            flash(
                "Data budget untuk Biro ini belum tersedia",
                "warning"
            )
            return redirect(url_for("dashboard"))

        # 2. filter tahun
        selected_year = request.args.get(
            "year",
            type=int
        )

        if selected_year not in budget_years:
            selected_year = budget_years[0]

        # 3. ambil entity yang diizinkan
        entity_options = get_pengusul_entity_options(
            user_id
        )

        allowed_entity_ids = {
            str(item["entity_id"])
            for item in entity_options
        }

        # 4. filter unit entity
        selected_entity_id = request.args.get(
            "entity_id",
            "all"
        )

        if selected_entity_id != "all":

            if selected_entity_id not in allowed_entity_ids:

                flash(
                    "Unit Entity tidak valid",
                    "danger"
                )

                return redirect(
                    url_for("budget_detail_pengusul")
                )

        entity_filter = (
            None
            if selected_entity_id == "all"
            else int(selected_entity_id)
        )

        # 5. ambil detail budget
        budget_details = get_pengusul_budget_detail(
            user_id,
            selected_year,
            entity_filter
        )

        # 6. tampilkan halaman
        return render_template(
            "budget_detail_pengusul.html",
            username=session.get("username"),
            budget_details=budget_details,
            budget_years=budget_years,
            selected_year=selected_year,
            entity_options=entity_options,
            selected_entity_id=selected_entity_id,
            csrf_token=pengajuan_csrf_token()
        )

    except psycopg2.Error:

        app.logger.exception(
            "Gagal memuat Budget Detail Pengusul"
        )

        flash(
            "Data Budget Detail gagal dimuat",
            "danger"
        )

        return redirect(url_for("dashboard"))


# ============================================================
# ASISTEN BUDGET (rule-based, hanya baca) - Budget Detail Pengusul
# ============================================================
# Tidak memakai AI eksternal dan tidak menulis ke database.
# Teks pengguna tidak pernah dipakai untuk menyusun SQL: tahun, entity,
# dan Commitment Item dicocokkan ke master data biro pengguna sendiri,
# lalu data diambil lewat get_pengusul_budget_detail(). Riwayat chat
# tidak disimpan.
import asisten_budget
from collections import deque as _asisten_deque

ASISTEN_BATAS_PER_MENIT = 20
_asisten_log_akses = {}
_asisten_lock = threading.Lock()


def _asisten_lolos_rate_limit(user_id):
    sekarang = time.monotonic()
    with _asisten_lock:
        antrian = _asisten_log_akses.setdefault(user_id, _asisten_deque())
        while antrian and sekarang - antrian[0] > 60:
            antrian.popleft()
        if len(antrian) >= ASISTEN_BATAS_PER_MENIT:
            return False
        antrian.append(sekarang)
        return True


def _asisten_rentang_gl(kode_list):
    """Rentang GL per kode CI dari master_ci (hanya baca, kode sudah tervalidasi)."""
    kode_list = [k for k in kode_list if str(k).isalnum()][:20]
    if not kode_list:
        return {}
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT ci.commitment_item_code, mci.from_gl_account, mci.to_gl_account
                FROM public.master_ci AS mci
                JOIN public.commitment_item AS ci
                    ON ci.commitment_item_id = mci.target_commitment_item_id
                WHERE ci.commitment_item_code = ANY(%s)
                """,
                (kode_list,)
            )
            rows = cursor.fetchall()
    finally:
        conn.close()
    kumpulan = {}
    for kode, dari, sampai in rows:
        kumpulan.setdefault(str(kode), []).append((str(dari), str(sampai)))
    return {k: asisten_budget.format_rentang_gl(v) for k, v in kumpulan.items()}


def _asisten_int_atau_none(nilai):
    try:
        return int(str(nilai).strip())
    except (TypeError, ValueError):
        return None


@app.route("/api/asisten-budget", methods=["POST"])
def api_asisten_budget():
    guard = pengajuan_api_guard()
    if guard:
        return guard

    user_id = session["user_id"]
    if not _asisten_lolos_rate_limit(user_id):
        return jsonify({"error": "Terlalu banyak pertanyaan. Coba lagi dalam 1 menit."}), 429

    data = request.get_json(silent=True) or {}
    pesan = str(data.get("message") or "").strip()
    if len(pesan) > asisten_budget.MAKS_PANJANG_PESAN:
        return jsonify({
            "error": f"Pertanyaan maksimal {asisten_budget.MAKS_PANJANG_PESAN} karakter."
        }), 400

    try:
        tahun_tersedia = get_budget_years(user_id)
        if not tahun_tersedia:
            return jsonify({"status": "info", "text": "Data budget untuk biro Anda belum tersedia."})
        entities = get_pengusul_entity_options(user_id)
        id_entity_valid = {str(e["entity_id"]) for e in entities}

        def entity_aman(nilai):
            nilai = None if nilai in (None, "") else str(nilai)
            if nilai is None or nilai == "all" or nilai in id_entity_valid:
                return nilai
            return None

        def tahun_aman(nilai):
            nilai = _asisten_int_atau_none(nilai)
            return nilai if nilai in tahun_tersedia else None

        pilihan_mentah = data.get("selection") or {}
        if not isinstance(pilihan_mentah, dict):
            pilihan_mentah = {}
        kode_ci = str(pilihan_mentah.get("ci_code") or "").strip()
        pilihan = {
            "year": tahun_aman(pilihan_mentah.get("year")),
            "entity_id": entity_aman(pilihan_mentah.get("entity_id")),
            "ci_code": kode_ci if kode_ci.isalnum() and len(kode_ci) <= 20 else None,
        }
        pilihan = {k: v for k, v in pilihan.items() if v is not None}

        konteks = data.get("context") or {}
        if not isinstance(konteks, dict):
            konteks = {}
        konteks_halaman = {
            "year": tahun_aman(konteks.get("year")),
            "entity_id": entity_aman(konteks.get("entity_id")),
        }

        cache_rows = {}

        def ambil_rows(tahun):
            if tahun not in cache_rows:
                cache_rows[tahun] = get_pengusul_budget_detail(user_id, tahun, None)
            return cache_rows[tahun]

        def buat_url(tahun, entity_id, q):
            params = {"year": tahun, "entity_id": entity_id or "all"}
            if q:
                params["q"] = q
            return url_for("budget_detail_pengusul", **params)

        hasil = asisten_budget.jawab_pertanyaan(
            pesan,
            pilihan,
            konteks_halaman,
            tahun_tersedia,
            entities,
            ambil_rows,
            baca_waktu_refresh(),
            buat_url,
            ambil_gl=_asisten_rentang_gl,
        )
        return jsonify(hasil)

    except psycopg2.Error:
        app.logger.exception("Asisten Budget gagal membaca data")
        return jsonify({"error": "Data budget gagal dimuat. Coba lagi."}), 500
    except Exception:
        app.logger.exception("Asisten Budget gagal memproses pertanyaan")
        return jsonify({"error": "Pertanyaan gagal diproses. Coba kalimat lain."}), 500


# ============================================================
# PENGAJUAN BUDGET - MAPPING, LOOKUP, SHORTAGE, PENDING
# ============================================================
# Pengiriman request tidak mengubah budget_master.
# Tanggal pengajuan tidak lagi diisi pengusul. request_date (timestamp
# lengkap jam:menit:detik) dicatat otomatis oleh database saat submit
# (NOW()), dan transaction_date diisi tanggal sistem hari ini (WIB),
# yang juga dipakai untuk menentukan budget_year.


def pengajuan_system_date():
    from zoneinfo import ZoneInfo
    return datetime.now(ZoneInfo("Asia/Jakarta")).date()


class PengajuanValidationError(Exception):
    def __init__(self, message, status_code=400):
        super().__init__(message)
        self.status_code = status_code


def pengajuan_csrf_token():
    if "pengajuan_csrf" not in session:
        session["pengajuan_csrf"] = secrets.token_urlsafe(32)
    return session["pengajuan_csrf"]


def pengajuan_api_guard():
    if not session.get("user_id"):
        return jsonify({"error": "Silakan login terlebih dahulu"}), 401
    if session.get("role") != "Pengusul":
        return jsonify({"error": "Akses ditolak"}), 403
    if request.method == "POST":
        expected = session.get("pengajuan_csrf", "")
        supplied = request.headers.get("X-CSRFToken", "")
        if not expected or not supplied or not hmac.compare_digest(expected, supplied):
            return jsonify({"error": "Token keamanan tidak valid. Muat ulang halaman."}), 403
    return None


def pengajuan_parse_amount(raw):
    try:
        value = Decimal(str(raw).strip())
    except (InvalidOperation, TypeError, ValueError):
        raise PengajuanValidationError("Nominal pengajuan tidak valid.")
    if not value.is_finite() or value <= 0 or value != value.to_integral_value():
        raise PengajuanValidationError("Nominal harus berupa Rupiah bulat positif.")
    if value > Decimal("999999999999999"):
        raise PengajuanValidationError("Nominal terlalu besar.")
    return value


def pengajuan_parse_input(payload, require_details=False, default_pic=None):
    if not isinstance(payload, dict):
        raise PengajuanValidationError("Format data pengajuan tidak valid.")
    try:
        entity_id = int(payload.get("entity_id"))
    except (TypeError, ValueError):
        raise PengajuanValidationError("Unit Entity wajib dipilih.")
    if entity_id <= 0:
        raise PengajuanValidationError("Unit Entity tidak valid.")
    inputs = {
        "profit_center": str(payload.get("profit_center") or "").strip(),
        "cost_center": str(payload.get("cost_center") or "").strip(),
        "gl_account": str(payload.get("gl_account") or "").strip(),
    }
    if any(not value or len(value) > 100 for value in inputs.values()):
        raise PengajuanValidationError("Pilih kode Profit Center, Cost Center, dan GL Account yang valid.")
    # Tanggal selalu mengikuti sistem; nilai "tanggal" dari payload
    # (mis. dari form/Excel versi lama) diabaikan.
    transaction_date = pengajuan_system_date()
    result = {
        "entity_id": entity_id,
        "transaction_date": transaction_date,
        "request_amount": pengajuan_parse_amount(payload.get("request_amount")),
        **inputs,
    }
    if require_details:
        # PIC tidak lagi diinput maupun disimpan (pengajuan langsung diteruskan
        # ke GM biro). Kolom pic di database dibiarkan NULL untuk data baru;
        # data lama tetap tersimpan tetapi tidak ditampilkan.
        pic = None
        description = str(payload.get("keterangan") or "").strip()
        if not description or len(description) > 2000:
            raise PengajuanValidationError("Keterangan wajib diisi, maksimal 2000 karakter.")
        result.update(pic=pic, description=description)
    return result


def pengajuan_get_biro(cursor, user_id, entity_id):
    # Id biro akun dapat merujuk satu entity saja, tetapi akses lintas
    # entity di aplikasi ini didasarkan pada kode biro yang sama.
    cursor.execute("""
        SELECT b_target.biro_id, b_target.entity_id, b_target.biro_code
        FROM public.users u
        JOIN public.biro b_user
          ON b_user.biro_id = u.biro_id AND b_user.entity_id = u.entity_id
        JOIN public.biro b_target ON b_target.biro_code = b_user.biro_code
        WHERE u.user_id = %s AND u.role = 'Pengusul'
          AND b_target.entity_id = %s
        ORDER BY b_target.biro_id
        LIMIT 2
    """, (user_id, entity_id))
    rows = cursor.fetchall()
    if not rows:
        raise PengajuanValidationError("Unit Entity tidak termasuk akses biro Anda.", 403)
    if len(rows) != 1:
        raise PengajuanValidationError("Data biro pada Entity ambigu. Hubungi administrator.", 409)
    return rows[0]





def pengajuan_get_mapping(cursor, data):
    """
    Mapping menggunakan rentang From-To.
    FUND dan FUNDS CENTER mendukung kode alfanumerik.
    COMMITMENT ITEM menggunakan perbandingan numerik.
    """

    queries = (
        (
            "fund",
            """
            SELECT
                mf.target_fund_id AS id,
                f.fund_code AS code
            FROM public.master_fund mf
            JOIN public.fund f
                ON f.fund_id = mf.target_fund_id
            WHERE
                TRIM(mf.from_profit_center::text)
                    ~ '^[A-Za-z0-9]+$'
                AND TRIM(mf.to_profit_center::text)
                    ~ '^[A-Za-z0-9]+$'
                AND (
                    UPPER(TRIM(%s::text)) COLLATE "C"
                ) BETWEEN (
                    UPPER(TRIM(mf.from_profit_center::text)) COLLATE "C"
                ) AND (
                    UPPER(TRIM(mf.to_profit_center::text)) COLLATE "C"
                )
            LIMIT 2
            """,
            data["profit_center"],
            "alphanumeric",
        ),
        (
            "funds_center",
            """
            SELECT
                mfc.target_funds_center_id AS id,
                fc.funds_center_code AS code
            FROM public.master_fc mfc
            JOIN public.funds_center fc
                ON fc.funds_center_id =
                   mfc.target_funds_center_id
            WHERE
                TRIM(mfc.from_cost_center::text)
                    ~ '^[A-Za-z0-9]+$'
                AND TRIM(mfc.to_cost_center::text)
                    ~ '^[A-Za-z0-9]+$'
                AND (
                    UPPER(TRIM(%s::text)) COLLATE "C"
                ) BETWEEN (
                    UPPER(TRIM(mfc.from_cost_center::text)) COLLATE "C"
                ) AND (
                    UPPER(TRIM(mfc.to_cost_center::text)) COLLATE "C"
                )
            LIMIT 2
            """,
            data["cost_center"],
            "alphanumeric",
        ),
        (
            "commitment_item",
            """
            SELECT
                mci.target_commitment_item_id AS id,
                ci.commitment_item_code AS code,
                ci.commitment_item_name AS name
            FROM public.master_ci mci
            JOIN public.commitment_item ci
                ON ci.commitment_item_id =
                   mci.target_commitment_item_id
            WHERE
                TRIM(mci.from_gl_account::text)
                    ~ '^[0-9]+$'
                AND TRIM(mci.to_gl_account::text)
                    ~ '^[0-9]+$'
                AND %s::numeric BETWEEN
                    TRIM(mci.from_gl_account::text)::numeric
                    AND
                    TRIM(mci.to_gl_account::text)::numeric
            LIMIT 2
            """,
            data["gl_account"],
            "numeric",
        ),
    )

    mapped = {}
    missing = []

    for key, sql, input_value, input_type in queries:
        normalized_input = str(input_value).strip()

        if input_type == "numeric":
            valid_input = (
                normalized_input.isascii()
                and normalized_input.isdigit()
            )
        else:
            valid_input = (
                normalized_input.isascii()
                and normalized_input.isalnum()
            )

        if not valid_input:
            missing.append(key)
            continue

        cursor.execute(sql, (normalized_input,))
        rows = cursor.fetchall()

        if len(rows) > 1:
            raise PengajuanValidationError(
                "Mapping master ambigu: " + key,
                409
            )

        if not rows:
            missing.append(key)
        else:
            mapped[key] = rows[0]

    if missing:
        raise PengajuanValidationError(
            "Mapping tidak ditemukan: " + ", ".join(missing),
            422
        )

    return mapped




def pengajuan_public_mapping(mapped):
    return {
        "mapping_status": "Oke",

        "mapped_fund": {
            "id": mapped["fund"]["id"],
            "code": mapped["fund"]["code"],
        },

        "mapped_funds_center": {
            "id": mapped["funds_center"]["id"],
            "code": mapped["funds_center"]["code"],
        },

        "mapped_commitment_item": {
            "id": mapped["commitment_item"]["id"],
            "code": mapped["commitment_item"]["code"],
            "name": (
                mapped["commitment_item"]["name"]
                or "Nama belum tersedia"
            ),
        },
    }


def pengajuan_find_budget(cursor, biro_id, entity_id, budget_year, mapped):
    common = (biro_id, entity_id, budget_year, mapped["commitment_item"]["id"])
    base = """
        SELECT bm.budget_id, bm.budget_scope, bm.current_budget,
               bm.consumable_budget, bm.consumed_budget, bm.available_amount
        FROM public.budget_master bm
        WHERE bm.biro_id = %s AND bm.entity_id = %s
          AND bm.budget_year = %s AND bm.commitment_item_id = %s
    """
    cursor.execute(base + """
        AND bm.funds_center_id = %s AND UPPER(bm.budget_scope) = 'FC_CI'
        LIMIT 2
    """, common + (mapped["funds_center"]["id"],))
    rows = cursor.fetchall()
    if len(rows) > 1:
        raise PengajuanValidationError("Sumber budget FC_CI ambigu.", 409)
    if rows:
        return rows[0]
    cursor.execute(base + """
        AND UPPER(bm.budget_scope) = 'CI_ONLY'
        LIMIT 2
    """, common)
    rows = cursor.fetchall()
    if len(rows) > 1:
        raise PengajuanValidationError("Sumber budget CI_ONLY ambigu.", 409)
    return rows[0] if rows else None




def pengajuan_check(cursor, user_id, data):
    # ==========================================
    # 1. IDENTIFIKASI BIRO PENGUSUL
    # ==========================================
    biro = pengajuan_get_biro(
        cursor,
        user_id,
        data["entity_id"]
    )

    # ==========================================
    # 2. MAPPING MASTER
    # ==========================================
    mapped = pengajuan_get_mapping(
        cursor,
        data
    )

    # ==========================================
    # 3. PENCARIAN BUDGET
    # ==========================================
    budget = pengajuan_find_budget(
        cursor,
        biro["biro_id"],
        data["entity_id"],
        data["transaction_date"].year,
        mapped
    )

    # Jika sumber budget tidak ditemukan.
    if budget is None:
        return {
            "mapped": mapped,
            "budget": None,
            "shortage": None,
            "budget_status": "Review",
            "message": (
                "Mapping berhasil, tetapi sumber budget "
                "tidak ditemukan. Perlu pemeriksaan Approval."
            ),
        }

    # ==========================================
    # 4. VALIDASI AVAILABLE BUDGET
    # ==========================================
    if budget["available_amount"] is None:
        raise PengajuanValidationError(
            "Available Amount pada sumber budget belum tersedia.",
            422
        )

    available = Decimal(
        str(budget["available_amount"])
    )

    if not available.is_finite() or available < 0:
        raise PengajuanValidationError(
            "Available Budget tidak valid.",
            422
        )

    request_amount = data["request_amount"]

    # ==========================================
    # 5. HITUNG SHORTAGE
    # ==========================================
    shortage = max(
        Decimal("0"),
        request_amount - available
    )

    # ==========================================
    # 6. TENTUKAN STATUS BUDGET
    # ==========================================
    budget_status = (
        "Review"
        if shortage > 0
        else "Budget Cukup"
    )

    message = (
        "Budget kurang, pengajuan memerlukan review Approval."
        if shortage > 0
        else "Budget mencukupi, pengajuan dapat direview Approval."
    )

    return {
        "mapped": mapped,
        "budget": budget,
        "shortage": shortage,
        "budget_status": budget_status,
        "message": message,
    }


@app.route("/pengajuan-budget", methods=["GET"])
def pengajuan_budget():
    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))
    if session.get("role") != "Pengusul":
        return redirect(url_for("dashboard"))
    try:
        safe_biro = pengajuan_safe_biro(session["user_id"])
        return render_template(
            "pengajuan_budget_pengusul.html",
            username=session.get("username", ""),
            entity_options=get_pengusul_entity_options(session["user_id"]),
            csrf_token=pengajuan_csrf_token(),
            excel_name_example=pengajuan_excel_filename_example(
                safe_biro, pengajuan_next_excel_seq(session["user_id"], safe_biro)
            ),
        )
    except psycopg2.Error:
        app.logger.exception("Gagal memuat Pengajuan Budget")
        flash("Halaman Pengajuan Budget gagal dimuat", "danger")
        return redirect(url_for("dashboard"))


@app.route("/api/pengajuan/master-options", methods=["GET"])
def pengajuan_master_options():
    guard = pengajuan_api_guard()
    if guard is not None:
        return guard
    master_type = request.args.get("type", "").strip()
    keyword = request.args.get("q", "").strip()
    config = {
        "fund": ("master_fund", "from_profit_center"),
        "fc": ("master_fc", "from_cost_center"),
        "ci": ("master_ci", "from_gl_account"),
    }
    if master_type not in config:
        return jsonify({"error": "Jenis master tidak valid"}), 400
    if len(keyword) < 2:
        return jsonify({"results": []})
    if len(keyword) > 100:
        return jsonify({"error": "Kata pencarian terlalu panjang"}), 400
    table, column = config[master_type]  # whitelist, bukan input bebas
    sql = f"""
        SELECT DISTINCT {column} AS code FROM public.{table}
        WHERE {column} ILIKE %s ORDER BY code LIMIT 30
    """
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute(sql, (f"%{keyword}%",))
            rows = cursor.fetchall()
        return jsonify({"results": [
            {"id": row["code"], "text": row["code"]} for row in rows
        ]})
    except psycopg2.Error:
        app.logger.exception("Gagal memuat Master Mapping")
        return jsonify({"error": "Data master gagal dimuat"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/pengajuan/mapping", methods=["POST"])
def pengajuan_mapping():
    guard = pengajuan_api_guard()
    if guard is not None:
        return guard
    payload = request.get_json(silent=True) or {}
    data = {
        "profit_center": str(payload.get("profit_center") or "").strip(),
        "cost_center": str(payload.get("cost_center") or "").strip(),
        "gl_account": str(payload.get("gl_account") or "").strip(),
    }
    if any(not v or len(v) > 100 for v in data.values()):
        return jsonify({"error": "Semua kode master harus valid"}), 400
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            mapped = pengajuan_get_mapping(cursor, data)
        return jsonify(pengajuan_public_mapping(mapped))
    except PengajuanValidationError as exc:
        return jsonify({"error": str(exc), "mapping_status": "Not Found"}), exc.status_code
    except psycopg2.Error:
        app.logger.exception("Gagal mapping")
        return jsonify({"error": "Mapping gagal diproses"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/pengajuan/shortage", methods=["POST"])
def pengajuan_shortage():
    guard = pengajuan_api_guard()
    if guard is not None:
        return guard
    conn = None
    try:
        data = pengajuan_parse_input(request.get_json(silent=True) or {})
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            result = pengajuan_check(cursor, session["user_id"], data)
        return jsonify({
            "budget_found": result["budget"] is not None,
            "budget_status": result["budget_status"],
            "shortage_amount": str(result["shortage"]) if result["shortage"] is not None else None,
            "message": result["message"],
        })
    except PengajuanValidationError as exc:
        return jsonify({"error": str(exc), "shortage_amount": None}), exc.status_code
    except psycopg2.Error:
        app.logger.exception("Gagal hitung shortage")
        return jsonify({"error": "Shortage gagal dihitung"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/pengajuan/periksa", methods=["POST"])
def pengajuan_periksa():
    guard = pengajuan_api_guard()
    if guard is not None:
        return guard
    conn = None
    try:
        data = pengajuan_parse_input(
            request.get_json(silent=True) or {}, require_details=True,
            default_pic=session.get("username"),
        )
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            result = pengajuan_check(cursor, session["user_id"], data)
        return jsonify({
            **pengajuan_public_mapping(result["mapped"]),
            "budget_found": result["budget"] is not None,
            "budget_scope": result["budget"]["budget_scope"] if result["budget"] else None,
            "budget_status": result["budget_status"],
            "shortage_amount": str(result["shortage"]) if result["shortage"] is not None else None,
            "can_submit": result["budget"] is not None,
            "message": result["message"],
        })
    except PengajuanValidationError as exc:
        return jsonify({"error": str(exc), "can_submit": False}), exc.status_code
    except psycopg2.Error:
        app.logger.exception("Gagal periksa budget")
        return jsonify({"error": "Pemeriksaan budget gagal"}), 500
    finally:
        if conn is not None:
            conn.close()



@app.route("/api/pengajuan/submit", methods=["POST"])
def pengajuan_submit():
    # ==========================================
    # 1. VALIDASI AKSES
    # ==========================================
    guard = pengajuan_api_guard()
    if guard is not None:
        return guard

    # Upload lampiran belum tersedia.
    if request.files:
        return jsonify({
            "success": False,
            "error": "Upload lampiran belum tersedia"
        }), 422

    payload = request.get_json(silent=True) or {}

    if payload.get("lampiran") or payload.get("attachment"):
        return jsonify({
            "success": False,
            "error": "Upload lampiran belum tersedia"
        }), 422

    conn = None

    try:
        # ==========================================
        # 2. VALIDASI INPUT PENGAJUAN
        # ==========================================
        data = pengajuan_parse_input(
            payload,
            require_details=True,
            default_pic=session.get("username"),
        )

        conn = get_db_connection()

        # Seluruh proses penyimpanan berada dalam
        # satu transaksi database.
        with conn:
            with conn.cursor(
                cursor_factory=RealDictCursor
            ) as cursor:

                # ==================================
                # 3. MAPPING DAN PEMERIKSAAN BUDGET
                # ==================================
                result = pengajuan_check(
                    cursor,
                    session["user_id"],
                    data
                )

                mapped = result["mapped"]
                budget = result["budget"]

                # Sumber budget wajib ditemukan.
                if budget is None:
                    raise PengajuanValidationError(
                        "Sumber budget tidak ditemukan. "
                        "Pengajuan belum dapat dikirim.",
                        422
                    )

                # ==================================
                # 4. VALIDASI NILAI BUDGET
                # ==================================
                current = budget["current_budget"]
                consumable = budget["consumable_budget"]
                available = budget["available_amount"]

                if (
                    current is None
                    or consumable is None
                    or available is None
                ):
                    raise PengajuanValidationError(
                        "Data Current, Consumable, atau "
                        "Available Budget belum lengkap.",
                        422
                    )

                current = Decimal(str(current))
                consumable = Decimal(str(consumable))
                available = Decimal(str(available))

                if current < 0 or consumable < 0 or available < 0:
                    raise PengajuanValidationError(
                        "Nilai budget tidak boleh negatif.",
                        422
                    )

                if consumable > current:
                    raise PengajuanValidationError(
                        "Consumable Budget melebihi Current Budget.",
                        422
                    )

                # Approval Hold merupakan bagian Current
                # Budget yang belum menjadi Consumable.
                approval_hold = current - consumable

                # ==================================
                # 5. VALIDASI STATUS
                # ==================================
                mapping_status = "Oke"

                budget_status = result["budget_status"]

                allowed_budget_status = {
                    "Budget Cukup",
                    "Review"
                }

                if budget_status not in allowed_budget_status:
                    raise PengajuanValidationError(
                        "Status budget tidak sesuai dengan "
                        "standar database.",
                        422
                    )

                request_status = "Pending"

                # ==================================
                # 6. SIMPAN PENGAJUAN
                # ==================================
                cursor.execute("""
                    INSERT INTO public.budget_request (
                        user_id,
                        entity_id,
                        request_date,
                        transaction_date,
                        pic,

                        input_profit_center,
                        input_cost_center,
                        input_gl_account,

                        request_amount,
                        request_description,

                        mapped_fund_id,
                        mapped_funds_center_id,
                        mapped_commitment_item_id,

                        budget_id,
                        budget_scope,

                        available_amount_snapshot,
                        shortage_amount,
                        approval_hold_amount_snapshot,

                        mapping_status,
                        budget_status,
                        request_status
                    )
                    VALUES (
                        %s, %s, NOW(), %s, %s,
                        %s, %s, %s,
                        %s, %s,
                        %s, %s, %s,
                        %s, %s,
                        %s, %s, %s,
                        %s, %s, %s
                    )
                    RETURNING request_id, request_date,
                              transaction_date
                """, (
                    session["user_id"],
                    data["entity_id"],
                    data["transaction_date"],
                    data["pic"],

                    data["profit_center"],
                    data["cost_center"],
                    data["gl_account"],

                    data["request_amount"],
                    data["description"],

                    mapped["fund"]["id"],
                    mapped["funds_center"]["id"],
                    mapped["commitment_item"]["id"],

                    budget["budget_id"],
                    budget["budget_scope"],

                    available,
                    result["shortage"],
                    approval_hold,

                    mapping_status,
                    budget_status,
                    request_status
                ))

                saved = cursor.fetchone()

        # ==========================================
        # 7. RESPONS API BERHASIL
        # ==========================================
        return jsonify({
            "success": True,

            "request_id": saved["request_id"],

            "request_date": (
                saved["request_date"].isoformat()
                if saved["request_date"] else None
            ),

            "transaction_date": (
                saved["transaction_date"].isoformat()
                if saved["transaction_date"] else None
            ),

            "mapping_status": mapping_status,
            "budget_status": budget_status,
            "request_status": request_status,

            "budget_scope": budget["budget_scope"],

            "request_amount": str(data["request_amount"]),
            "available_amount_snapshot": str(available),
            "shortage_amount": (
                str(result["shortage"])
                if result["shortage"] is not None
                else None
            ),

            "message": (
                "Pengajuan berhasil dikirim "
                "dan menunggu keputusan Approval"
            )
        }), 201

    # ==============================================
    # 8. PENANGANAN ERROR
    # ==============================================
    except PengajuanValidationError as exc:

        if conn is not None:
            conn.rollback()

        return jsonify({
            "success": False,
            "error": str(exc)
        }), exc.status_code

    except psycopg2.Error:

        if conn is not None:
            conn.rollback()

        app.logger.exception(
            "Gagal menyimpan pengajuan budget"
        )

        return jsonify({
            "success": False,
            "error": "Pengajuan gagal disimpan"
        }), 500

    except Exception:

        if conn is not None:
            conn.rollback()

        app.logger.exception(
            "Terjadi kesalahan pada proses pengajuan"
        )

        return jsonify({
            "success": False,
            "error": "Terjadi kesalahan saat memproses pengajuan"
        }), 500

    finally:

        if conn is not None:
            conn.close()



# =====================================================
# IMPORT EXCEL PENGAJUAN BUDGET (BATCH)
# =====================================================

# Kolom Tanggal dan PIC tidak lagi ada di template: tanggal dicatat
# otomatis oleh sistem, PIC tidak lagi disimpan.
PENGAJUAN_EXCEL_COLUMNS = [
    "Unit Entity", "Profit Center",
    "Cost Center", "GL Account", "Nominal Pengajuan", "Keterangan"
]

# Template lama (dengan kolom PIC, dan versi lebih lama lagi dengan
# "Tanggal Transaksi") tetap diterima, tetapi isi kolom Tanggal dan PIC
# diabaikan.
_PENGAJUAN_EXCEL_COLUMNS_DENGAN_PIC = [
    "Unit Entity", "PIC", "Profit Center",
    "Cost Center", "GL Account", "Nominal Pengajuan", "Keterangan"
]
PENGAJUAN_EXCEL_ACCEPTED_HEADERS = (
    PENGAJUAN_EXCEL_COLUMNS,
    _PENGAJUAN_EXCEL_COLUMNS_DENGAN_PIC,
    ["Tanggal Transaksi"] + _PENGAJUAN_EXCEL_COLUMNS_DENGAN_PIC,
)

def pengajuan_safe_name(value):
    """Nama aman untuk nama file: spasi jadi underscore, hanya huruf,
    angka, tanda minus, dan underscore yang dipertahankan."""
    import re
    text = re.sub(r"\s+", "_", str(value or "").strip())
    text = re.sub(r"[^A-Za-z0-9_-]", "", text)
    return re.sub(r"_+", "_", text).strip("_")


def pengajuan_safe_biro(user_id):
    """Nama biro pengusul untuk format nama file TANGGAL_NAMABIRO.
    Jika akun tidak memiliki biro, dipakai username."""
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                SELECT b.biro_name
                FROM public.users AS u
                LEFT JOIN public.biro AS b
                    ON u.biro_id = b.biro_id
                   AND u.entity_id = b.entity_id
                WHERE u.user_id = %s
            """, (user_id,))
            row = cursor.fetchone()
    finally:
        conn.close()
    biro = pengajuan_safe_name(row[0] if row else "")
    return biro or pengajuan_safe_name(session.get("username")) or "Pengusul"


def pengajuan_excel_filename_example(safe_biro, seq=1):
    return f"{pengajuan_system_date():%Y%m%d}_{safe_biro}_{seq}.xlsx"


def pengajuan_next_excel_seq(user_id, safe_biro):
    """Nomor urut template berikutnya untuk hari ini: nomor terbesar
    yang sudah pernah dikirim hari ini oleh akun ini + 1 (mulai dari 1).
    Tidak perlu tabel baru: dihitung dari budget_request_batch."""
    import re
    prefix = f"{pengajuan_system_date():%Y%m%d}_"
    pattern = re.compile(
        rf"^{re.escape(prefix)}{re.escape(safe_biro)}_(\d+)\.xlsx$", re.IGNORECASE
    )
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                SELECT uploaded_filename
                FROM public.budget_request_batch
                WHERE user_id = %s
                  AND uploaded_filename LIKE %s
            """, (user_id, prefix + "%"))
            names = [row[0] for row in cursor.fetchall()]
    finally:
        conn.close()
    used = [int(m.group(1)) for m in (pattern.match(n or "") for n in names) if m]
    return max(used, default=0) + 1


def pengajuan_excel_basename(filename):
    return str(filename or "").replace("\\", "/").rsplit("/", 1)[-1].strip()[:255]


def pengajuan_validate_excel_filename(filename, safe_biro, next_seq=1):
    """Nama file wajib persis TANGGAL_NAMABIRO_NOMOR.xlsx (sesuai template), dengan
    tanggal YYYYMMDD yang valid dan tidak melebihi hari ini (WIB).
    Mengembalikan basename yang sudah bersih."""
    import re
    error = (
        "Nama file harus sesuai template: TANGGAL_NAMABIRO_NOMOR.xlsx (contoh: "
        + pengajuan_excel_filename_example(safe_biro, next_seq)
        + "). Unduh template terbaru."
    )
    name = pengajuan_excel_basename(filename)
    match = re.match(r"^(\d{8})_(.+)_(\d+)\.xlsx$", name, re.IGNORECASE)
    if not match:
        raise PengajuanValidationError(error, 422)
    try:
        file_date = datetime.strptime(match.group(1), "%Y%m%d").date()
    except ValueError:
        raise PengajuanValidationError(error, 422)
    if file_date > pengajuan_system_date():
        raise PengajuanValidationError(
            "Tanggal pada nama file tidak boleh melebihi hari ini. " + error, 422
        )
    # Nama harus persis TANGGAL_NAMABIRO_NOMOR.xlsx seperti nama template.
    if match.group(2).casefold() != safe_biro.casefold() or int(match.group(3)) < 1:
        raise PengajuanValidationError(error, 422)
    return name


def pengajuan_check_excel_upload_name(user_id, filename):
    """Validasi format nama file + cegah double submit. Mengembalikan
    basename yang sudah bersih."""
    safe_biro = pengajuan_safe_biro(user_id)
    next_seq = pengajuan_next_excel_seq(user_id, safe_biro)
    name = pengajuan_validate_excel_filename(filename, safe_biro, next_seq)
    pengajuan_check_duplicate_filename(user_id, name, next_seq)
    return name


def pengajuan_check_duplicate_filename(user_id, filename, next_seq=None):
    """Tolak file yang namanya sama dengan batch yang pernah dikirim
    oleh pengusul yang sama (mencegah double submit)."""
    conn = get_db_connection()
    try:
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute("""
                SELECT bb.batch_id, MIN(br.request_date) AS sent_at
                FROM public.budget_request_batch bb
                LEFT JOIN public.budget_request br ON br.batch_id = bb.batch_id
                WHERE bb.user_id = %s
                  AND LOWER(bb.uploaded_filename) = LOWER(%s)
                GROUP BY bb.batch_id
                ORDER BY bb.batch_id DESC
                LIMIT 1
            """, (user_id, filename))
            row = cursor.fetchone()
    finally:
        conn.close()
    if row is None:
        return
    sent_at = row.get("sent_at")
    if sent_at is not None:
        from zoneinfo import ZoneInfo
        if getattr(sent_at, "tzinfo", None) is not None:
            sent_at = sent_at.astimezone(ZoneInfo("Asia/Jakarta"))
        waktu = f" pada {sent_at:%d/%m/%Y %H:%M}"
    else:
        waktu = ""
    raise PengajuanValidationError(
        f"File {filename} sudah pernah dikirim{waktu} "
        f"(batch {format_batch_code(row['batch_id'])}). "
        "Unduh template baru untuk pengajuan berikutnya"
        + (f" (nomor berikutnya: _{next_seq})." if next_seq else "."), 409
    )


def _pengajuan_excel_entity_id(entity_value, entity_lookup):
    key = str(entity_value or "").strip().casefold()
    if not key:
        raise PengajuanValidationError("Unit Entity wajib diisi.")
    if key not in entity_lookup:
        raise PengajuanValidationError("Unit Entity tidak dikenali atau bukan bagian dari akses biro Anda.")
    return entity_lookup[key]


def _pengajuan_bulk_row_payload(row, entity_lookup):
    return {
        "entity_id": _pengajuan_excel_entity_id(row.get("Unit Entity"), entity_lookup),
        # PIC tidak disimpan lagi; kolom PIC di file Excel lama diabaikan.
        "pic": None,
        "profit_center": str(row.get("Profit Center") or "").strip(),
        "cost_center": str(row.get("Cost Center") or "").strip(),
        "gl_account": str(row.get("GL Account") or "").strip(),
        "request_amount": str(row.get("Nominal Pengajuan") or "").strip(),
        "keterangan": str(row.get("Keterangan") or "").strip(),
    }


def _pengajuan_insert_one(cursor, user_id, payload, batch_id=None):
    data = pengajuan_parse_input(payload, require_details=True)
    result = pengajuan_check(cursor, user_id, data)
    mapped, budget = result["mapped"], result["budget"]
    if budget is None:
        raise PengajuanValidationError("Sumber budget tidak ditemukan. Pengajuan belum dapat dikirim.", 422)
    current = budget["current_budget"]
    consumable = budget["consumable_budget"]
    available = budget["available_amount"]
    if current is None or consumable is None or available is None:
        raise PengajuanValidationError("Data Current, Consumable, atau Available Budget belum lengkap.", 422)
    current, consumable, available = Decimal(str(current)), Decimal(str(consumable)), Decimal(str(available))
    if current < 0 or consumable < 0 or available < 0:
        raise PengajuanValidationError("Nilai budget tidak boleh negatif.", 422)
    if consumable > current:
        raise PengajuanValidationError("Consumable Budget melebihi Current Budget.", 422)
    if result["budget_status"] not in {"Budget Cukup", "Review"}:
        raise PengajuanValidationError("Status budget tidak sesuai dengan standar database.", 422)
    approval_hold = current - consumable
    cursor.execute("""
        INSERT INTO public.budget_request (
            batch_id,
            user_id, entity_id, request_date, transaction_date, pic,
            input_profit_center, input_cost_center, input_gl_account,
            request_amount, request_description,
            mapped_fund_id, mapped_funds_center_id, mapped_commitment_item_id,
            budget_id, budget_scope,
            available_amount_snapshot, shortage_amount, approval_hold_amount_snapshot,
            mapping_status, budget_status, request_status
        ) VALUES (
            %s,
            %s, %s, NOW(), %s, %s,
            %s, %s, %s,
            %s, %s,
            %s, %s, %s,
            %s, %s,
            %s, %s, %s,
            'Oke', %s, 'Pending'
        )
        RETURNING request_id
    """, (
        batch_id,
        user_id, data["entity_id"], data["transaction_date"], data["pic"],
        data["profit_center"], data["cost_center"], data["gl_account"],
        data["request_amount"], data["description"],
        mapped["fund"]["id"], mapped["funds_center"]["id"], mapped["commitment_item"]["id"],
        budget["budget_id"], budget["budget_scope"], available, result["shortage"], approval_hold,
        result["budget_status"]
    ))
    saved = cursor.fetchone()
    return {
        "request_id": saved["request_id"],
        "budget_status": result["budget_status"],
        "budget_scope": budget["budget_scope"],
        "shortage_amount": str(result["shortage"]) if result["shortage"] is not None else None,
        "request_amount": str(data["request_amount"]),
    }


@app.route("/pengajuan-budget/template-excel", methods=["GET"])
def pengajuan_template_excel():
    if not session.get("user_id") or session.get("role") != "Pengusul":
        return redirect(url_for("login"))
    # Nama file: TANGGAL_NAMABIRO, mis. 20261218_Biro_Keuangan.xlsx
    safe_biro = pengajuan_safe_biro(session["user_id"])
    download_name = pengajuan_excel_filename_example(
        safe_biro, pengajuan_next_excel_seq(session["user_id"], safe_biro)
    )
    wb = Workbook()
    ws = wb.active
    ws.title = "Data Pengajuan"
    ws.append(PENGAJUAN_EXCEL_COLUMNS)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:F2"
    widths = [28, 20, 20, 20, 22, 48]
    from openpyxl.styles import Font, PatternFill, Alignment
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
        cell = ws.cell(1, idx)
        cell.font = Font(bold=True, color="263445")
        cell.fill = PatternFill("solid", fgColor="DCEBD8")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    entities = get_pengusul_entity_options(session["user_id"])

    # Dropdown Unit Entity mengikuti hak akses entity milik pengusul.
    # Daftar disimpan pada sheet referensi tersembunyi agar pilihan
    # yang tersedia selalu berasal dari master SILOG, bukan ketikan bebas.
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.comments import Comment
    from openpyxl.workbook.defined_name import DefinedName

    ref_ws = wb.create_sheet("Referensi")
    entity_names = [
        str(item.get("unit_entity", "")).strip()
        for item in entities
        if item.get("unit_entity") and str(item.get("unit_entity")).strip()
    ]
    entity_names = list(dict.fromkeys(entity_names))

    if entity_names:
        for row_no, entity_name in enumerate(entity_names, start=1):
            ref_ws.cell(row=row_no, column=1, value=entity_name)

        entity_range = f"'Referensi'!$A$1:$A${len(entity_names)}"
        defined_name = DefinedName(
            name="DaftarUnitEntity",
            attr_text=entity_range
        )

        # Kompatibilitas beberapa versi openpyxl:
        # 3.x menggunakan DefinedNameDict.add(), sedangkan versi lama
        # menggunakan DefinedNameList.append() / definedName.append().
        names_collection = wb.defined_names
        if hasattr(names_collection, "add"):
            try:
                names_collection.add(defined_name)
            except (AttributeError, TypeError):
                if hasattr(names_collection, "append"):
                    names_collection.append(defined_name)
                elif hasattr(names_collection, "definedName"):
                    names_collection.definedName.append(defined_name)
                else:
                    raise RuntimeError(
                        "Versi openpyxl tidak mendukung pembuatan named range."
                    )
        elif hasattr(names_collection, "append"):
            names_collection.append(defined_name)
        elif hasattr(names_collection, "definedName"):
            names_collection.definedName.append(defined_name)
        else:
            raise RuntimeError(
                "Versi openpyxl tidak mendukung pembuatan named range."
            )

        entity_validation = DataValidation(
            type="list",
            formula1="=DaftarUnitEntity",
            allow_blank=False
        )
        entity_validation.errorTitle = "Unit Entity tidak valid"
        entity_validation.error = "Pilih Unit Entity dari daftar dropdown."
        entity_validation.promptTitle = "Pilih Unit Entity"
        entity_validation.prompt = "Gunakan pilihan yang tersedia pada dropdown."
        entity_validation.showErrorMessage = True
        entity_validation.showInputMessage = True
        ws.add_data_validation(entity_validation)
        entity_validation.add("A2:A1048576")
    else:
        # Jika pengusul tidak memiliki pilihan entity, jangan membuat
        # dropdown kosong yang memberi kesan data bisa dipilih.
        ws["A2"].comment = Comment(
            "Tidak ada Unit Entity yang tersedia untuk akun ini. Hubungi administrator.",
            "SILOG"
        )

    ref_ws.sheet_state = "hidden"

    # Contoh format pada baris input pertama; baris berikutnya tetap
    # mengikuti format tanggal/angka yang dibaca dari Excel saat import.
    ws["E2"].number_format = '#,##0'

    info = wb.create_sheet("Petunjuk")
    instructions = [
        ["PETUNJUK PENGISIAN TEMPLATE PENGAJUAN BUDGET"],
        ["Isi satu baris untuk satu pengajuan. Mulai pengisian pada baris kedua di sheet Data Pengajuan."],
        ["Tanggal Pengajuan", "Tidak perlu diisi. Tanggal dan jam pengajuan dicatat otomatis oleh sistem saat dikirim."],
        ["Unit Entity", "Pilih Unit Entity melalui dropdown pada kolom A di sheet Data Pengajuan. Pilihan mengikuti akses akun pengusul."],
        ["Profit Center / Cost Center / GL Account", "Isi kode master yang valid, sistem akan melakukan mapping ulang."],
        ["Nominal Pengajuan", "Isi angka Rupiah bulat positif tanpa mengetik Rp."],
        ["Keterangan", "Wajib diisi, maksimal 2.000 karakter."],
        ["Nama file", f"Wajib sesuai template: TANGGAL_NAMABIRO_NOMOR.xlsx (contoh: {download_name}). Nomor bertambah otomatis setiap kali template diunduh setelah ada pengajuan terkirim. File dengan nama yang sama tidak bisa dikirim dua kali."],
        ["Batas upload", "Tidak ada batas jumlah baris. Ukuran file maksimal 20 MB."],
        ["Catatan", "Import tidak melewati validasi. Setiap baris diperiksa mapping dan ketersediaan budget sebelum dikirim."]
    ]
    for row in instructions:
        info.append(row)
    info.column_dimensions["A"].width = 34
    info.column_dimensions["B"].width = 110
    info["A1"].font = Font(bold=True, color="18764E", size=14)
    for row in info.iter_rows(min_row=3, max_col=2):
        row[0].font = Font(bold=True)
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=download_name, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


import zipfile
from openpyxl.utils.exceptions import InvalidFileException


@app.route("/api/pengajuan/import/preview", methods=["POST"])
def pengajuan_import_preview():
    guard = pengajuan_api_guard()
    if guard is not None:
        return guard
    uploaded = request.files.get("file")
    if not uploaded or not uploaded.filename.lower().endswith(".xlsx"):
        return jsonify({"error": "Pilih file Excel berformat .xlsx"}), 400
    try:
        pengajuan_check_excel_upload_name(session["user_id"], uploaded.filename)
    except PengajuanValidationError as exc:
        return jsonify({"error": str(exc)}), exc.status_code
    except psycopg2.Error:
        app.logger.exception("Gagal memeriksa nama file import")
        return jsonify({"error": "Gagal memeriksa nama file ke database."}), 500
    raw = uploaded.read(20 * 1024 * 1024 + 1)
    if len(raw) > 20 * 1024 * 1024:
        return jsonify({"error": "Ukuran file maksimal 20 MB"}), 413
    try:
        wb = load_workbook(BytesIO(raw), read_only=True, data_only=True)
        ws = wb["Data Pengajuan"] if "Data Pengajuan" in wb.sheetnames else wb.active
        headers = [str(c.value or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1))]
        if headers not in PENGAJUAN_EXCEL_ACCEPTED_HEADERS:
            return jsonify({"error": "Header kolom tidak sesuai template SILOG. Unduh template terbaru."}), 422
        entity_options = get_pengusul_entity_options(session["user_id"])
        entity_lookup = {str(e["unit_entity"]).strip().casefold(): e["entity_id"] for e in entity_options}
        parsed = []
        for excel_row, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not any(v is not None and str(v).strip() for v in values):
                continue
            source = dict(zip(headers, values))
            item = {"row": excel_row, "payload": None, "status": "Gagal", "message": ""}
            try:
                payload = _pengajuan_bulk_row_payload(source, entity_lookup)
                data = pengajuan_parse_input(payload, require_details=True)
                conn = get_db_connection()
                try:
                    with conn.cursor(cursor_factory=RealDictCursor) as cursor:
                        checked = pengajuan_check(cursor, session["user_id"], data)
                    if checked["budget"] is None:
                        raise PengajuanValidationError("Sumber budget tidak ditemukan.", 422)
                    item.update({"payload": payload, "status": "Siap", "message": checked["message"], "budget_status": checked["budget_status"], "shortage_amount": str(checked["shortage"]) if checked["shortage"] is not None else None})
                finally:
                    conn.close()
            except PengajuanValidationError as exc:
                item["message"] = str(exc)
            except psycopg2.Error:
                app.logger.exception("Validasi baris import gagal")
                item["message"] = "Gagal memeriksa data ke database."
            parsed.append(item)
        if not parsed:
            return jsonify({"error": "File tidak berisi baris pengajuan"}), 422
        original_filename = str(uploaded.filename or "").replace("\\", "/").rsplit("/", 1)[-1][:255]
        return jsonify({"success": True, "filename": original_filename, "total": len(parsed), "ready": sum(1 for x in parsed if x["status"] == "Siap"), "failed": sum(1 for x in parsed if x["status"] != "Siap"), "rows": parsed})
    except (ValueError, KeyError, OSError, zipfile.BadZipFile, InvalidFileException, StopIteration):
        # File bukan Excel asli (mis. file lain yang diberi akhiran .xlsx)
        # atau sheet kosong tanpa header.
        return jsonify({"error": "File Excel tidak dapat dibaca. Pastikan menggunakan template SILOG."}), 422


def format_batch_code(batch_id):
    """Kode publik batch yang konsisten dengan format Request ID."""
    return None if batch_id is None else f"BXL-{int(batch_id):06d}"


@app.route("/api/pengajuan/import/submit", methods=["POST"])
def pengajuan_import_submit():
    guard = pengajuan_api_guard()
    if guard is not None:
        return guard

    payload = request.get_json(silent=True) or {}
    rows = payload.get("rows")
    if not isinstance(rows, list) or not rows:
        return jsonify({"error": "Data import tidak valid atau kosong"}), 400

    # Nama file wajib diawali tanggal dan belum pernah dikirim (cegah double submit).
    try:
        uploaded_filename = pengajuan_check_excel_upload_name(
            session["user_id"], payload.get("filename")
        )
    except PengajuanValidationError as exc:
        return jsonify({"success": False, "error": str(exc)}), exc.status_code
    except psycopg2.Error:
        app.logger.exception("Gagal memeriksa nama file import")
        return jsonify({"success": False, "error": "Gagal memeriksa nama file ke database."}), 500

    results = []
    batch_id = None
    batch_code = None

    for item in rows:
        excel_row = item.get("row") if isinstance(item, dict) else None
        row_payload = item.get("payload") if isinstance(item, dict) else None
        outcome = {"row": excel_row, "status": "Gagal", "message": ""}
        conn = None
        candidate_batch_id = batch_id
        candidate_batch_code = batch_code

        try:
            # Validasi bentuk payload sebelum membuka transaksi.
            pengajuan_parse_input(row_payload, require_details=True)
            conn = get_db_connection()

            # Satu transaksi per baris mempertahankan perilaku partial success.
            # Batch pertama dibuat di transaksi yang sama dengan request pertama
            # yang berhasil, sehingga tidak akan tertinggal batch kosong.
            with conn:
                with conn.cursor(cursor_factory=RealDictCursor) as cursor:
                    if candidate_batch_id is None:
                        candidate_batch_code = (
                            f"BXL-{date.today():%Y%m%d}-{secrets.token_hex(4).upper()}"
                        )
                        cursor.execute("""
                            INSERT INTO public.budget_request_batch (
                                batch_code, user_id, uploaded_filename
                            )
                            VALUES (%s, %s, %s)
                            RETURNING batch_id
                        """, (
                            candidate_batch_code,
                            session["user_id"],
                            uploaded_filename
                        ))
                        candidate_batch_id = cursor.fetchone()["batch_id"]

                    saved = _pengajuan_insert_one(
                        cursor,
                        session["user_id"],
                        row_payload,
                        batch_id=candidate_batch_id
                    )

            # Tetapkan batch di memori hanya setelah transaksi baris commit.
            batch_id = candidate_batch_id
            batch_code = candidate_batch_code
            outcome.update({
                "status": "Terkirim",
                "message": f"ID Pengajuan: {saved['request_id']} — berhasil dikirim.",
                **saved
            })

        except PengajuanValidationError as exc:
            outcome["message"] = str(exc)
        except psycopg2.Error:
            app.logger.exception("Gagal menyimpan baris import %s", excel_row)
            outcome["message"] = "Gagal menyimpan ke database."
        finally:
            if conn is not None:
                conn.close()

        results.append(outcome)

    sent = sum(1 for x in results if x["status"] == "Terkirim")
    failed = len(results) - sent
    return jsonify({
        "success": sent > 0,
        "batch_id": batch_id,
        "batch_code": format_batch_code(batch_id),
        "batch_code_original": batch_code,
        "filename": uploaded_filename,
        "total": len(results),
        "sent": sent,
        "failed": failed,
        "rows": results
    })



# halaman riwayat pengajuan
def format_rupiah_riwayat(value):
    if value is None:
        return "—"

    return "Rp" + f"{value:,.0f}".replace(",", ".")


def _pengusul_history_breakdown(item, allocations):
    """Mirror Approval history using historical amounts, never current balance."""
    approved = next((d for d in item["decisions"] if d["decision"] in
                     ("Approve", "Open Budget", "Approve with Reallocation")), None)
    if item["request_status"] != "Approved":
        return
    if approved is None:
        item["budget_note"] = "Keputusan historis tidak tersedia; rincian pemenuhan belum dapat dipastikan."
        return

    total = approved["amount"]
    decision = approved["decision"]
    def emit(activity, amount, sign=False):
        item["budget_breakdown"].append({
            "date": approved["decision_date"], "activity": activity,
            "amount": amount, "sign": sign
        })

    emit("Total Pengajuan Disetujui", total)
    if decision == "Approve":
        item["budget_note"] = "Pengajuan disetujui menggunakan Available Budget tanpa membuka atau memindahkan anggaran."
        return
    uses_reallocation = decision == "Approve with Reallocation"
    opened = allocations.get("open", Decimal("0") if uses_reallocation and "reallocation" in allocations else None)
    moved = allocations.get("reallocation") if uses_reallocation else Decimal("0")
    available = total - opened - moved if None not in (total, opened, moved) else None
    if available is not None and available < 0:
        available = None
    emit("Available Budget Awal", available)
    emit("Open Budget", opened, True)
    if uses_reallocation:
        emit("Reallocation Budget (Masuk)", moved, True)
    item["budget_note"] = ("Available Budget Awal + Open Budget" +
        (" + Reallocation Budget" if uses_reallocation else "") + " = Pengajuan Disetujui.")
    if available is None:
        item["budget_note"] += " Rincian historis tidak lengkap atau tidak konsisten; nilai yang tidak dapat dipastikan ditampilkan sebagai —."


@app.route("/riwayat-pengajuan", methods=["GET"])
def riwayat_pengajuan_pengusul():

    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))

    if session.get("role") != "Pengusul":
        flash("Halaman hanya untuk Pengusul", "danger")
        return redirect(url_for("dashboard"))

    user_id = session["user_id"]

    keyword = request.args.get(
        "q", ""
    ).strip()[:100]

    selected_status = request.args.get(
        "status", ""
    ).strip()[:50]

    start_date = request.args.get("start_date", "").strip()[:80]
    end_date = request.args.get("end_date", "").strip()[:80]
    since = until = None
    filter_error = ""
    try:
        since = date.fromisoformat(start_date) if start_date else None
        until = date.fromisoformat(end_date) if end_date else None
        if (since and since.isoformat() != start_date) or (until and until.isoformat() != end_date):
            filter_error = "Format tanggal tidak valid."
        elif since and until and since > until:
            filter_error = "Tanggal awal tidak boleh melebihi tanggal akhir."
    except ValueError:
        filter_error = "Format tanggal tidak valid."

    page = request.args.get(
        "page", 1, type=int
    )

    page = max(1, page)

    per_page = 5

    conn = None

    try:
        conn = get_db_connection()

        with conn.cursor(
            cursor_factory=RealDictCursor
        ) as cursor:

            # --------------------------------------------
            # RINGKASAN SELURUH PENGAJUAN PENGGUNA
            # --------------------------------------------

            cursor.execute(
                """
                SELECT
                    COUNT(*) AS total,

                    COUNT(*) FILTER (
                        WHERE LOWER(request_status) = 'pending'
                    ) AS pending,

                    COUNT(*) FILTER (
                        WHERE LOWER(request_status) = 'approved'
                    ) AS approved,

                    COUNT(*) FILTER (
                        WHERE LOWER(request_status) = 'rejected'
                    ) AS rejected

                FROM public.budget_request

                WHERE user_id = %s
                """,
                (user_id,)
            )

            summary = cursor.fetchone()

            # --------------------------------------------
            # PILIHAN STATUS BERDASARKAN DATA AKTUAL
            # --------------------------------------------

            cursor.execute(
                """
                SELECT DISTINCT request_status
                FROM public.budget_request
                WHERE user_id = %s
                  AND request_status IS NOT NULL
                ORDER BY request_status
                """,
                (user_id,)
            )

            status_options = [
                row["request_status"]
                for row in cursor.fetchall()
            ]

            if (
                selected_status
                and selected_status not in status_options
            ):
                selected_status = ""

            # --------------------------------------------
            # FILTER DATA
            # --------------------------------------------

            conditions = [
                "br.user_id = %s"
            ]

            params = [user_id]

            if selected_status:
                conditions.append(
                    "br.request_status = %s"
                )
                params.append(selected_status)

            if keyword:
                conditions.append(
                    """
                    (
                        br.request_id::text ILIKE %s
                        OR ('REQ-' || LPAD(br.request_id::text, GREATEST(6,LENGTH(br.request_id::text)), '0')) ILIKE %s
                        OR ('BXL-' || LPAD(br.batch_id::text, GREATEST(6,LENGTH(br.batch_id::text)), '0')) ILIKE %s
                        OR br.request_description ILIKE %s
                    )
                    """
                )

                search = f"%{keyword}%"

                params.extend([
                    search, search, search, search
                ])

            # Apply the same local date used by the displayed submission timestamp.
            if filter_error:
                conditions.append("FALSE")
            else:
                if since:
                    conditions.append("(br.request_date AT TIME ZONE 'Asia/Jakarta')::date >= %s")
                    params.append(since)
                if until:
                    conditions.append("(br.request_date AT TIME ZONE 'Asia/Jakarta')::date <= %s")
                    params.append(until)

            where_sql = " AND ".join(conditions)

            # --------------------------------------------
            # HITUNG DATA UNTUK PAGINATION
            # --------------------------------------------

            cursor.execute(
                f"""
                SELECT COUNT(*) AS total
                FROM public.budget_request br
                WHERE {where_sql}
                """,
                params
            )

            total_rows = cursor.fetchone()["total"]

            total_pages = max(
                1,
                (total_rows + per_page - 1) // per_page
            )

            page = min(page, total_pages)

            offset = (page - 1) * per_page

            # --------------------------------------------
            # DATA RIWAYAT
            # --------------------------------------------

            cursor.execute(
                f"""
                SELECT
                    br.request_id, br.batch_id, br.transaction_date,
                    br.entity_id,
                    latest_decision.decision_date AS decision_date,

                    br.request_date
                        AT TIME ZONE 'Asia/Jakarta'
                        AS request_date_local,

                    br.pic,
                    br.input_profit_center,
                    br.input_cost_center,
                    br.input_gl_account,

                    br.request_amount,
                    br.request_description,

                    br.mapping_status,
                    br.budget_status,
                    br.request_status,

                    br.budget_scope,
                    br.shortage_amount,

                    ue.unit_entity,

                    f.fund_code AS mapped_fund_code,

                    fc.funds_center_code
                        AS mapped_fc_code,

                    ci.commitment_item_code
                        AS mapped_ci_code,

                    ci.commitment_item_name
                        AS mapped_ci_name

                FROM public.budget_request br

                LEFT JOIN public.unit_entity ue
                  ON br.entity_id = ue.entity_id

                LEFT JOIN public.fund f
                  ON br.mapped_fund_id = f.fund_id

                LEFT JOIN public.funds_center fc
                  ON br.mapped_funds_center_id =
                     fc.funds_center_id

                LEFT JOIN public.commitment_item ci
                  ON br.mapped_commitment_item_id =
                     ci.commitment_item_id

                LEFT JOIN LATERAL (
                    SELECT ad.decision_date
                    FROM public.approval_decision ad
                    WHERE ad.request_id = br.request_id
                      AND (
                            (LOWER(br.request_status) = 'approved'
                             AND ad.decision IN ('Approve', 'Open Budget', 'Approve with Reallocation'))
                         OR (LOWER(br.request_status) = 'rejected' AND ad.decision = 'Reject')
                      )
                    ORDER BY ad.decision_date DESC NULLS LAST, ad.approval_id DESC
                    LIMIT 1
                ) latest_decision ON TRUE

                WHERE {where_sql}
                ORDER BY
                    CASE LOWER(br.request_status)
                        WHEN 'pending' THEN 0
                        WHEN 'approved' THEN 1
                        WHEN 'rejected' THEN 2
                        ELSE 3
                    END,
                    CASE WHEN LOWER(br.request_status) = 'pending'
                         THEN br.request_date END ASC NULLS LAST,
                    CASE WHEN LOWER(br.request_status) = 'pending'
                         THEN br.request_id END ASC NULLS LAST,
                    CASE WHEN LOWER(br.request_status) IS DISTINCT FROM 'pending'
                         THEN COALESCE(latest_decision.decision_date, br.request_date)
                    END DESC NULLS LAST,
                    br.request_id DESC
                LIMIT %s OFFSET %s
                """,
                params + [per_page, offset]
            )

            history_rows = cursor.fetchall()
            # Same WIB convention as the existing Approval export (naive timestamps are UTC).
            from datetime import timezone
            from zoneinfo import ZoneInfo
            jakarta = ZoneInfo("Asia/Jakarta")
            by_id = {}
            for item in history_rows:
                decision_date = item.get("decision_date")
                if isinstance(decision_date, datetime):
                    if decision_date.tzinfo is None:
                        decision_date = decision_date.replace(tzinfo=timezone.utc)
                    decision_date = decision_date.astimezone(jakarta)
                item["decision_date_local"] = decision_date
                item["request_code"] = f"REQ-{int(item['request_id']):06d}"
                item["batch_code"] = format_batch_code(item["batch_id"])
                item["decisions"] = []
                item["budget_breakdown"] = []
                item["budget_note"] = ""
                by_id[item["request_id"]] = item

            if by_id:
                # Restrict both histories to the logged-in owner's selected requests.
                cursor.execute("""
                    SELECT ad.request_id, ad.decision, ad.decision_date,
                           u.username AS approval_username
                    FROM public.approval_decision ad
                    JOIN public.budget_request br ON br.request_id = ad.request_id
                    LEFT JOIN public.users u ON u.user_id = ad.approval_user_id
                    WHERE br.user_id = %s AND ad.request_id = ANY(%s)
                    ORDER BY ad.decision_date DESC NULLS LAST, ad.approval_id DESC
                """, (user_id, list(by_id)))
                for decision in cursor.fetchall():
                    item = by_id[decision["request_id"]]
                    decision["label"] = ("Approve with Open Budget"
                        if decision["decision"] == "Open Budget" else decision["decision"])
                    decision["amount"] = (item["request_amount"]
                        if item["request_status"] == "Approved" and decision["decision"] in
                        ("Approve", "Open Budget", "Approve with Reallocation") else Decimal("0"))
                    item["decisions"].append(decision)

                # Aggregate only amounts; never retrieve donor identities or instructions.
                cursor.execute("""
                    SELECT ba.request_id,
                           CASE WHEN ba.allocation_type = 'Open Budget' THEN 'open'
                                ELSE 'reallocation' END AS kind,
                           CASE WHEN COUNT(*) = COUNT(ba.amount)
                                AND MIN(ba.amount) >= 0 THEN SUM(ba.amount) END AS amount
                    FROM public.budget_allocation ba
                    JOIN public.budget_request br ON br.request_id = ba.request_id
                    WHERE br.user_id = %s AND ba.request_id = ANY(%s)
                      AND (ba.allocation_type = 'Open Budget'
                           OR ba.allocation_type LIKE 'Reallocation %%')
                    GROUP BY ba.request_id, kind
                """, (user_id, list(by_id)))
                allocations = {}
                for allocation in cursor.fetchall():
                    allocations.setdefault(allocation["request_id"], {})[allocation["kind"]] = allocation["amount"]

                for item in history_rows:
                    _pengusul_history_breakdown(item, allocations.get(item["request_id"], {}))

        return render_template(
            "riwayat_pengajuan_pengusul.html",

            username=session.get("username", ""),

            history_rows=history_rows,
            per_page=per_page,
            summary=summary,

            keyword=keyword,
            start_date=start_date,
            end_date=end_date,
            filter_error=filter_error,
            selected_status=selected_status,
            status_options=status_options,

            page=page,
            total_pages=total_pages,
            total_rows=total_rows,

            format_rupiah=format_rupiah_riwayat
        )

    except psycopg2.Error:
        app.logger.exception(
            "Gagal memuat Riwayat Pengajuan"
        )

        flash(
            "Riwayat Pengajuan belum dapat dimuat",
            "danger"
        )

        return redirect(url_for("dashboard"))

    finally:
        if conn is not None:
            conn.close()


# logout pengguna
@app.route("/logout", methods=["POST"])
def logout():

    session.clear()

    flash("Berhasil logout", "success")

    return redirect(url_for("login"))

# halaman profil approval
def get_approval_csrf_token():
    if "approval_password_csrf" not in session:
        session["approval_password_csrf"] = secrets.token_urlsafe(32)

    return session["approval_password_csrf"]


@app.route("/profil-approval", methods=["GET"])
def profil_approval():

    # 1. Pastikan pengguna sudah login
    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))

    # 2. Halaman ini hanya untuk Approval
    if session.get("role") != "Approval":
        return redirect(url_for("dashboard"))

    conn = None

    try:
        # 3. Ambil data akun dari database
        conn = get_db_connection()

        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT username, role
                FROM public.users
                WHERE user_id = %s
                  AND role = 'Approval'
                LIMIT 1
                """,
                (session["user_id"],)
            )

            result = cursor.fetchone()

        # 4. Validasi akun
        if result is None:
            session.clear()
            flash(
                "Akun Approval tidak ditemukan",
                "danger"
            )
            return redirect(url_for("login"))

        # 5. Data yang ditampilkan pada halaman Profil
        user = {
            "username": result[0],
            "role": result[1]
        }

        # 6. Render halaman Profil Approval
        return render_template(
            "profil_approval.html",
            user=user,
            approval_csrf_token=get_approval_csrf_token()
        )

    except psycopg2.Error:
        app.logger.exception(
            "Gagal memuat Profil Approval"
        )

        flash(
            "Data Profil Approval gagal dimuat",
            "danger"
        )

        return redirect(url_for("dashboard"))

    finally:
        if conn is not None:
            conn.close()


# ubah password approval
@app.route(
    "/ubah-password-approval",
    methods=["POST"]
)
def ubah_password_approval():

    # 1. Validasi login
    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))

    # 2. Validasi role
    if session.get("role") != "Approval":
        return redirect(url_for("dashboard"))

    # 3. Validasi CSRF
    expected_token = session.get(
        "approval_password_csrf",
        ""
    )

    submitted_token = request.form.get(
        "approval_csrf_token",
        ""
    )

    if (
        not expected_token
        or not submitted_token
        or not hmac.compare_digest(
            expected_token,
            submitted_token
        )
    ):
        flash(
            "Token keamanan tidak valid. Silakan coba lagi.",
            "danger"
        )
        return redirect(url_for("profil_approval"))

    # 4. Ambil input password
    password_lama = request.form.get(
        "password_lama",
        ""
    )

    password_baru = request.form.get(
        "password_baru",
        ""
    )

    konfirmasi = request.form.get(
        "konfirmasi_password",
        ""
    )

    # 5. Validasi kelengkapan
    if not password_lama or not password_baru or not konfirmasi:
        flash(
            "Semua kolom password wajib diisi",
            "danger"
        )
        return redirect(url_for("profil_approval"))

    # 6. Validasi panjang password
    if len(password_baru) < 8:
        flash(
            "Password baru minimal 8 karakter",
            "danger"
        )
        return redirect(url_for("profil_approval"))

    # 7. Validasi konfirmasi
    if password_baru != konfirmasi:
        flash(
            "Konfirmasi password baru tidak sesuai",
            "danger"
        )
        return redirect(url_for("profil_approval"))

    # 8. Password baru harus berbeda
    if password_baru == password_lama:
        flash(
            "Password baru harus berbeda dari password lama",
            "danger"
        )
        return redirect(url_for("profil_approval"))

    conn = None

    try:
        conn = get_db_connection()

        with conn:
            with conn.cursor() as cursor:

                # 9. Ambil password akun yang sedang login
                # FOR UPDATE mencegah perubahan bersamaan
                cursor.execute(
                    """
                    SELECT password
                    FROM public.users
                    WHERE user_id = %s
                      AND role = 'Approval'
                    FOR UPDATE
                    """,
                    (session["user_id"],)
                )

                result = cursor.fetchone()

                if result is None:
                    flash(
                        "Akun Approval tidak ditemukan",
                        "danger"
                    )
                    return redirect(
                        url_for("profil_approval")
                    )

                # 10. Periksa password lama
                if not verify_password(
                    password_lama,
                    result[0]
                ):
                    flash(
                        "Password lama tidak sesuai",
                        "danger"
                    )
                    return redirect(
                        url_for("profil_approval")
                    )

                # 11. Buat hash password baru
                password_hash = generate_password_hash(
                    password_baru
                )

                # 12. Simpan password baru
                cursor.execute(
                    """
                    UPDATE public.users
                    SET password = %s
                    WHERE user_id = %s
                      AND role = 'Approval'
                    """,
                    (
                        password_hash,
                        session["user_id"]
                    )
                )

                if cursor.rowcount != 1:
                    raise RuntimeError(
                        "Gagal memperbarui akun Approval."
                    )

        # 13. Buat ulang token setelah berhasil
        session.pop("approval_password_csrf", None)

        flash(
            "Password berhasil diperbarui",
            "success"
        )

        return redirect(
            url_for("profil_approval")
        )

    except (psycopg2.Error, RuntimeError):
        app.logger.exception(
            "Gagal mengubah password Approval"
        )

        flash(
            "Password gagal diperbarui",
            "danger"
        )

        return redirect(
            url_for("profil_approval")
        )

    finally:
        if conn is not None:
            conn.close()



# ============================================================
# MANAJEMEN APPROVAL - REQUEST QUEUE (READ ONLY PHASE)
# Menggunakan struktur aktual schema_silog.sql.
# Keputusan dan mutasi budget akan ditambahkan setelah uji queue.
# ============================================================

def approval_page_guard():
    if not session.get("user_id"):
        flash("Silakan login terlebih dahulu", "warning")
        return redirect(url_for("login"))
    if session.get("role") != "Approval":
        flash("Akses hanya untuk pengguna Approval", "danger")
        return redirect(url_for("dashboard"))
    return None


def approval_api_guard():
    if not session.get("user_id"):
        return jsonify({"error": "Silakan login terlebih dahulu"}), 401
    if session.get("role") != "Approval":
        return jsonify({"error": "Akses hanya untuk pengguna Approval"}), 403
    return None


@app.route("/manajemen-approval", methods=["GET"])
def manajemen_approval():
    guard = approval_page_guard()
    if guard is not None:
        return guard
    return render_template(
        "manajemen_approval.html",
        username=session.get("username", ""),
        approval_csrf_token=get_approval_csrf_token()
    )


@app.route("/api/approval/summary", methods=["GET"])
def api_approval_summary():
    guard = approval_api_guard()
    if guard is not None:
        return guard

    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute("""
                SELECT
                    COUNT(*)::integer AS total_requests,
                    COUNT(*) FILTER (WHERE request_status = 'Pending')::integer AS pending,
                    COUNT(*) FILTER (WHERE request_status = 'Approved')::integer AS approved,
                    COUNT(*) FILTER (WHERE request_status = 'Rejected')::integer AS rejected,
                    COALESCE(SUM(request_amount) FILTER (
                        WHERE request_status = 'Pending'
                    ), 0) AS pending_amount
                FROM public.budget_request
            """)
            row = cursor.fetchone()
        return jsonify({
            key: (str(value) if isinstance(value, Decimal) else value)
            for key, value in row.items()
        })
    except psycopg2.Error:
        app.logger.exception("Gagal memuat ringkasan Manajemen Approval")
        return jsonify({"error": "Ringkasan pengajuan gagal dimuat"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/requests", methods=["GET"])
def api_approval_requests():
    guard = approval_api_guard()
    if guard is not None:
        return guard

    status = request.args.get("status", "ALL").strip()
    entity_id = request.args.get("entity_id", "").strip()
    biro_id = request.args.get("biro_id", "").strip()
    keyword = request.args.get("q", "").strip()
    page = max(1, request.args.get("page", 1, type=int))
    per_page = request.args.get("per_page", 10, type=int)
    per_page = min(max(per_page, 10), 50)

    allowed_status = {"ALL", "Pending", "Approved", "Rejected"}
    if status not in allowed_status:
        return jsonify({"error": "Filter status tidak valid"}), 400
    if entity_id and not entity_id.isdigit():
        return jsonify({"error": "Filter Unit Entity tidak valid"}), 400
    if biro_id and not biro_id.isdigit():
        return jsonify({"error": "Filter Biro tidak valid"}), 400
    if len(keyword) > 150:
        return jsonify({"error": "Kata pencarian terlalu panjang"}), 400

    where = ["br.batch_id IS NULL"]
    params = []
    if status != "ALL":
        where.append("br.request_status = %s")
        params.append(status)
    if entity_id:
        where.append("br.entity_id = %s")
        params.append(int(entity_id))
    if biro_id:
        where.append("COALESCE(budget_biro.biro_id, b.biro_id) = %s")
        params.append(int(biro_id))
    if keyword:
        where.append("""(
            CAST(br.request_id AS TEXT) ILIKE %s
            OR COALESCE(br.request_description, '') ILIKE %s
            OR COALESCE(u.username, '') ILIKE %s
            OR COALESCE(ci.commitment_item_code, '') ILIKE %s
            OR COALESCE(ci.commitment_item_name, '') ILIKE %s
        )""")
        params.extend([f"%{keyword}%"] * 5)

    where_sql = " AND ".join(where)
    offset = (page - 1) * per_page
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute(f"""
                SELECT COUNT(*)::integer AS total
                FROM public.budget_request br
                JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN public.budget_master bm
                    ON bm.budget_id = br.budget_id AND bm.entity_id = br.entity_id
                LEFT JOIN public.biro budget_biro
                    ON budget_biro.biro_id = bm.biro_id AND budget_biro.entity_id = bm.entity_id
                LEFT JOIN public.biro b
                    ON b.biro_id = u.biro_id AND b.entity_id = br.entity_id
                LEFT JOIN public.commitment_item ci
                    ON ci.commitment_item_id = br.mapped_commitment_item_id
                WHERE {where_sql}
            """, params)
            total = cursor.fetchone()["total"]

            cursor.execute(f"""
                SELECT
                    br.request_id,
                    br.entity_id,
                    COALESCE(budget_biro.biro_id, b.biro_id) AS biro_id,
                    br.request_date,
                    br.pic,
                    br.request_amount,
                    br.request_description,
                    br.available_amount_snapshot,
                    br.shortage_amount,
                    br.approval_hold_amount_snapshot,
                    br.mapping_status,
                    br.budget_status,
                    br.request_status,
                    br.budget_scope,
                    latest_decision.decision AS approval_decision,
                    u.username AS requester_username,
                    ue.unit_entity,
                    COALESCE(budget_biro.biro_name, b.biro_name) AS biro_name,
                    f.fund_code,
                    fc.funds_center_code,
                    ci.commitment_item_code,
                    ci.commitment_item_name
                FROM public.budget_request br
                JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id = br.entity_id
                LEFT JOIN public.budget_master bm
                    ON bm.budget_id = br.budget_id AND bm.entity_id = br.entity_id
                LEFT JOIN public.biro budget_biro
                    ON budget_biro.biro_id = bm.biro_id AND budget_biro.entity_id = bm.entity_id
                LEFT JOIN public.biro b
                    ON b.biro_id = u.biro_id AND b.entity_id = br.entity_id
                LEFT JOIN public.fund f ON f.fund_id = br.mapped_fund_id
                LEFT JOIN public.funds_center fc
                    ON fc.funds_center_id = br.mapped_funds_center_id
                LEFT JOIN public.commitment_item ci
                    ON ci.commitment_item_id = br.mapped_commitment_item_id
                LEFT JOIN LATERAL (
                    SELECT ad.decision
                    FROM public.approval_decision ad
                    WHERE ad.request_id = br.request_id
                    ORDER BY ad.decision_date DESC, ad.approval_id DESC
                    LIMIT 1
                ) latest_decision ON TRUE
                WHERE {where_sql}
                ORDER BY
                    CASE br.request_status WHEN 'Pending' THEN 0
                         WHEN 'Approved' THEN 1 ELSE 2 END,
                    br.request_date ASC,
                    br.request_id ASC
                LIMIT %s OFFSET %s
            """, params + [per_page, offset])
            rows = cursor.fetchall()

        items = []
        for row in rows:
            item = {}
            for key, value in row.items():
                if isinstance(value, Decimal):
                    item[key] = str(value)
                elif hasattr(value, "isoformat"):
                    item[key] = value.isoformat()
                else:
                    item[key] = value
            items.append(item)

        return jsonify({
            "items": items,
            "pagination": {
                "page": page,
                "per_page": per_page,
                "total": total,
                "pages": (total + per_page - 1) // per_page
            }
        })
    except psycopg2.Error:
        app.logger.exception("Gagal memuat daftar pengajuan Approval")
        return jsonify({"error": "Daftar pengajuan gagal dimuat"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/requests/<int:request_id>", methods=["GET"])
def api_approval_request_detail(request_id):
    guard = approval_api_guard()
    if guard is not None:
        return guard

    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute("""
                SELECT
                    br.*,
                    u.username AS requester_username,
                    ue.unit_entity,
                    COALESCE(budget_biro.biro_name, b.biro_name) AS biro_name,
                    f.fund_code,
                    fc.funds_center_code,
                    ci.commitment_item_code,
                    ci.commitment_item_name,
                    bm.current_budget,
                    bm.consumable_budget,
                    bm.consumed_budget,
                    bm.available_amount AS current_available_amount,
                    bm.budget_scope AS current_budget_scope
                FROM public.budget_request br
                JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id = br.entity_id
                LEFT JOIN public.biro b
                    ON b.biro_id = u.biro_id
                   AND b.entity_id = br.entity_id
                LEFT JOIN public.fund f ON f.fund_id = br.mapped_fund_id
                LEFT JOIN public.funds_center fc
                    ON fc.funds_center_id = br.mapped_funds_center_id
                LEFT JOIN public.commitment_item ci
                    ON ci.commitment_item_id = br.mapped_commitment_item_id
                LEFT JOIN public.budget_master bm ON bm.budget_id = br.budget_id
                LEFT JOIN public.biro budget_biro
                    ON budget_biro.biro_id = bm.biro_id
                   AND budget_biro.entity_id = bm.entity_id
                   AND bm.entity_id = br.entity_id
                WHERE br.request_id = %s
                LIMIT 1
            """, (request_id,))
            row = cursor.fetchone()
            if row is None:
                return jsonify({"error": "Pengajuan tidak ditemukan"}), 404

            cursor.execute("""
                SELECT
                    ad.approval_id,
                    ad.decision,
                    ad.instruction,
                    ad.approved_amount,
                    ad.decision_date,
                    u.username AS approval_username
                FROM public.approval_decision ad
                JOIN public.users u ON u.user_id = ad.approval_user_id
                WHERE ad.request_id = %s
                ORDER BY ad.decision_date DESC, ad.approval_id DESC
            """, (request_id,))
            decisions = cursor.fetchall()

            # Histori lama kadang tidak menyimpan snapshot mapping pada instruction.
            # Resolve donor dan target dari budget_master tanpa mengubah transaksi.
            decision_time = decisions[0]["decision_date"] if decisions else None
            cursor.execute("""
                SELECT
                    ba.allocation_id,
                    ba.allocation_type,
                    ba.amount,
                    ba.instruction,
                    ba.source_budget_id,
                    ba.target_budget_id,
                    ba.approved_by,
                    sue.unit_entity AS source_unit_entity,
                    sbiro.biro_name AS source_biro,
                    sfc.funds_center_code AS source_fc,
                    sci.commitment_item_code AS source_ci,
                    CASE WHEN exact_fund.fund_count > 1 THEN NULL
                         ELSE COALESCE(exact_fund.fund_code, historical_fund.fund_code)
                    END AS source_fund,
                    CASE
                        WHEN exact_fund.fund_count > 1 THEN NULL
                        WHEN exact_fund.fund_code IS NOT NULL THEN 'confirmed_request_import'
                        WHEN historical_fund.fund_code IS NOT NULL THEN 'historical_unique_reference'
                        ELSE NULL
                    END AS source_fund_basis,
                    tue.unit_entity AS target_unit_entity,
                    tbiro.biro_name AS target_biro,
                    tfc.funds_center_code AS target_fc,
                    tci.commitment_item_code AS target_ci
                FROM public.budget_allocation ba
                LEFT JOIN public.budget_master sb ON sb.budget_id = ba.source_budget_id
                LEFT JOIN public.unit_entity sue ON sue.entity_id = sb.entity_id
                LEFT JOIN public.biro sbiro
                  ON sbiro.biro_id = sb.biro_id AND sbiro.entity_id = sb.entity_id
                LEFT JOIN public.funds_center sfc ON sfc.funds_center_id = sb.funds_center_id
                LEFT JOIN public.commitment_item sci ON sci.commitment_item_id = sb.commitment_item_id
                LEFT JOIN public.budget_master tb ON tb.budget_id = ba.target_budget_id
                LEFT JOIN public.unit_entity tue ON tue.entity_id = tb.entity_id
                LEFT JOIN public.biro tbiro
                  ON tbiro.biro_id = tb.biro_id AND tbiro.entity_id = tb.entity_id
                LEFT JOIN public.funds_center tfc ON tfc.funds_center_id = tb.funds_center_id
                LEFT JOIN public.commitment_item tci ON tci.commitment_item_id = tb.commitment_item_id
                -- Fund is not a key of budget_master. First try the actual processed
                -- import for this request and donor; never borrow the target's Fund.
                LEFT JOIN LATERAL (
                    SELECT MIN(NULLIF(TRIM(air.fund_code), '')) AS fund_code,
                           COUNT(DISTINCT NULLIF(TRIM(air.fund_code), '')) AS fund_count
                    FROM public.approval_import_rows air
                    JOIN public.approval_import_batches aib
                      ON aib.approval_import_id = air.approval_import_id
                    WHERE air.request_id = ba.request_id
                      AND air.source_budget_id = ba.source_budget_id
                      AND air.validation_status = 'processed'
                      AND aib.import_status IN ('completed','partially_processed')
                ) exact_fund ON TRUE
                -- A legacy manual donor may only have a historical request reference.
                -- Offer it only when there is exactly one distinct prior Fund code.
                LEFT JOIN LATERAL (
                    SELECT MIN(ref.fund_code) AS fund_code
                    FROM (
                        SELECT NULLIF(TRIM(f.fund_code), '') AS fund_code
                        FROM public.budget_request sr
                        JOIN public.fund f ON f.fund_id = sr.mapped_fund_id
                        WHERE sr.budget_id = ba.source_budget_id
                          AND sr.request_date <= %s
                        UNION
                        SELECT NULLIF(TRIM(air.fund_code), '') AS fund_code
                        FROM public.approval_import_rows air
                        JOIN public.approval_import_batches aib
                          ON aib.approval_import_id = air.approval_import_id
                        WHERE air.source_budget_id = ba.source_budget_id
                          AND air.validation_status = 'processed'
                          AND aib.import_status IN ('completed','partially_processed')
                          AND aib.confirmed_at <= %s
                    ) ref
                    HAVING COUNT(DISTINCT ref.fund_code) = 1
                ) historical_fund ON TRUE
                WHERE ba.request_id = %s
                ORDER BY ba.allocation_id
            """, (decision_time, decision_time, request_id))
            allocations = cursor.fetchall()

        def serialize(row_data):
            result = {}
            for key, value in row_data.items():
                if isinstance(value, Decimal):
                    result[key] = str(value)
                elif hasattr(value, "isoformat"):
                    result[key] = value.isoformat()
                else:
                    result[key] = value
            return result

        # Approved Amount bisnis adalah seluruh request yang disetujui.
        # Simpan nilai kolom historis secara terpisah, tanpa mengubah database.
        decision_items = []
        for decision_row in decisions:
            item = serialize(decision_row)
            item["stored_approved_amount_legacy"] = item["approved_amount"]
            item["approved_amount"] = (
                str(row["request_amount"])
                if row["request_status"] == "Approved"
                and decision_row["decision"] in (
                    "Approve", "Open Budget", "Approve with Reallocation"
                ) else "0"
            )
            decision_items.append(item)

        return jsonify({
            "request": serialize(row),
            "decisions": decision_items,
            "allocations": [serialize(x) for x in allocations]
        })
    except psycopg2.Error:
        app.logger.exception("Gagal memuat detail pengajuan Approval")
        return jsonify({"error": "Detail pengajuan gagal dimuat"}), 500
    finally:
        if conn is not None:
            conn.close()



# ============================================================
# MANAJEMEN APPROVAL - OPEN BUDGET & REALLOCATION
# Seluruh perubahan budget, keputusan, alokasi, dan history
# dijalankan dalam satu transaksi database.
# ============================================================

def approval_mutation_guard():
    guard = approval_api_guard()
    if guard is not None:
        return guard
    supplied = request.headers.get("X-CSRFToken", "")
    expected = session.get("approval_password_csrf", "")
    if not supplied or not expected or not hmac.compare_digest(supplied, expected):
        return jsonify({"error": "Token keamanan tidak valid. Muat ulang halaman lalu coba kembali."}), 403
    return None


def _approval_decimal(value, label="Nominal"):
    try:
        amount = Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, TypeError, ValueError, AttributeError):
        raise ValueError(f"{label} tidak valid.")
    if not amount.is_finite() or amount <= 0:
        raise ValueError(f"{label} harus lebih besar dari Rp0.")
    if amount.quantize(Decimal("0.01")) != amount:
        raise ValueError(f"{label} maksimal memiliki dua angka desimal.")
    return amount


def _approval_record_decision(cursor, request_id, decision, amount, instruction):
    cursor.execute("""
        INSERT INTO public.approval_decision
            (request_id, approval_user_id, decision, instruction, approved_amount)
        VALUES (%s, %s, %s, %s, %s)
    """, (request_id, session["user_id"], decision, instruction, amount))


def _approval_record_history(cursor, budget_id, request_id, action,
                             field_name, previous_value, updated_value, amount):
    cursor.execute("""
        INSERT INTO public.budget_history
            (budget_id, request_id, action, field_name,
             previous_value, updated_value, amount, created_by)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
    """, (budget_id, request_id, action, field_name,
          previous_value, updated_value, amount, session["user_id"]))


def _approval_consume_request(cursor, budget_id, request_id, request_amount,
                              old_consumed, old_available):
    """Konsumsi seluruh nominal pengajuan yang sudah dapat dipenuhi.

    Current Budget dan Consumable Budget tidak berubah pada tahap konsumsi.
    Fungsi dipanggil di dalam transaksi database endpoint Approval.
    """
    request_amount = Decimal(str(request_amount))
    old_consumed = Decimal(str(old_consumed))
    old_available = Decimal(str(old_available))

    if request_amount <= 0:
        raise ValueError("Request Amount harus lebih besar dari Rp0.")
    if old_available < request_amount:
        raise ValueError("Available Budget tidak mencukupi untuk konsumsi transaksi.")

    new_consumed = old_consumed + request_amount
    new_available = old_available - request_amount

    cursor.execute("""
        UPDATE public.budget_master
        SET consumed_budget = %s,
            available_amount = %s
        WHERE budget_id = %s
    """, (new_consumed, new_available, budget_id))

    _approval_record_history(
        cursor, budget_id, request_id, "Consume Budget",
        "consumed_budget", old_consumed, new_consumed, request_amount
    )
    _approval_record_history(
        cursor, budget_id, request_id, "Consume Budget",
        "available_amount", old_available, new_available, request_amount
    )

    return {
        "consumed_budget": new_consumed,
        "available_amount": new_available
    }


@app.route("/api/approval/requests/<int:request_id>/reallocation-sources", methods=["GET"])
def api_approval_reallocation_sources(request_id):
    guard = approval_api_guard()
    if guard is not None:
        return guard
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            # Ambil identitas budget target sebagai dasar pencarian kandidat.
            cursor.execute("""
                SELECT
                    br.request_id,
                    br.request_status,
                    br.budget_id,
                    bm.entity_id,
                    bm.biro_id,
                    bm.budget_year,
                    UPPER(TRIM(bm.budget_scope)) AS budget_scope,
                    bm.funds_center_id,
                    bm.commitment_item_id,
                    br.mapped_funds_center_id AS request_mapped_funds_center_id
                FROM public.budget_request br
                JOIN public.budget_master bm ON bm.budget_id = br.budget_id
                WHERE br.request_id = %s
                LIMIT 1
            """, (request_id,))
            target = cursor.fetchone()
            if not target:
                return jsonify({"error": "Pengajuan atau budget tujuan tidak ditemukan"}), 404
            if target["request_status"] != "Pending":
                return jsonify({"error": "Hanya pengajuan Pending yang dapat diproses"}), 409
            if not target["budget_id"]:
                return jsonify({"error": "Pengajuan tidak memiliki sumber budget tujuan"}), 409

            scope = target["budget_scope"]
            if scope == "CI_ONLY":
                # CI_ONLY: hanya Commitment Item yang menjadi kunci.
                scope_condition = "AND bm.commitment_item_id = %s"
                scope_params = (target["commitment_item_id"],)
            elif scope == "FC_CI":
                # FC_CI: Funds Center dan Commitment Item wajib sama.
                scope_condition = "AND bm.funds_center_id = %s AND bm.commitment_item_id = %s"
                scope_params = (target["funds_center_id"], target["commitment_item_id"])
            else:
                return jsonify({"error": "Budget Scope target tidak dikenali"}), 409

            cursor.execute(f"""
                SELECT
                    bm.budget_id,
                    bm.entity_id,
                    ue.unit_entity,
                    bm.biro_id,
                    COALESCE(f.fund_code, imported_fund.fund_code) AS fund_code,
                    CASE
                        WHEN f.fund_code IS NOT NULL THEN 'budget_request / master_fund'
                        WHEN imported_fund.fund_code IS NOT NULL THEN 'approval_import_rows'
                        ELSE NULL
                    END AS fund_reference_source,
                    b.biro_code,
                    b.biro_name,
                    UPPER(TRIM(bm.budget_scope)) AS budget_scope,
                    bm.funds_center_id,
                    fc.funds_center_code,
                    request_fc.funds_center_code AS request_mapped_funds_center_code,
                    bm.commitment_item_id,
                    ci.commitment_item_code,
                    ci.commitment_item_name,
                    bm.current_budget,
                    bm.consumable_budget,
                    bm.consumed_budget,
                    bm.available_amount
                FROM public.budget_master bm
                LEFT JOIN public.unit_entity ue ON ue.entity_id = bm.entity_id
                LEFT JOIN LATERAL (
                    SELECT
                        br_source.input_profit_center,
                        br_source.mapped_fund_id
                    FROM public.budget_request br_source
                    WHERE br_source.budget_id = bm.budget_id
                      AND (br_source.mapped_fund_id IS NOT NULL
                           OR NULLIF(TRIM(br_source.input_profit_center), '') IS NOT NULL)
                    ORDER BY
                        (br_source.mapped_fund_id IS NOT NULL) DESC,
                        br_source.request_date DESC,
                        br_source.request_id DESC
                    LIMIT 1
                ) source_request ON TRUE
                LEFT JOIN LATERAL (
                    SELECT MIN(mf.target_fund_id) AS target_fund_id
                    FROM public.master_fund mf
                    WHERE TRIM(mf.from_profit_center::text) ~ '^[A-Za-z0-9]+$'
                      AND TRIM(mf.to_profit_center::text) ~ '^[A-Za-z0-9]+$'
                      AND (
                          UPPER(TRIM(source_request.input_profit_center::text)) COLLATE "C"
                      ) BETWEEN (
                          UPPER(TRIM(mf.from_profit_center::text)) COLLATE "C"
                      ) AND (
                          UPPER(TRIM(mf.to_profit_center::text)) COLLATE "C"
                      )
                    HAVING COUNT(*) = 1
                ) source_fund_map ON TRUE
                LEFT JOIN public.fund f
                    ON f.fund_id = COALESCE(
                        source_request.mapped_fund_id,
                        source_fund_map.target_fund_id
                    )
                LEFT JOIN LATERAL (
                    SELECT NULLIF(TRIM(air.fund_code), '') AS fund_code
                    FROM public.approval_import_rows air
                    WHERE air.source_budget_id = bm.budget_id
                      AND NULLIF(TRIM(air.fund_code), '') IS NOT NULL
                    ORDER BY air.created_at DESC, air.approval_import_row_id DESC
                    LIMIT 1
                ) imported_fund ON TRUE
                LEFT JOIN public.biro b
                    ON b.biro_id = bm.biro_id AND b.entity_id = bm.entity_id
                LEFT JOIN public.funds_center fc
                    ON fc.funds_center_id = bm.funds_center_id
                LEFT JOIN public.funds_center request_fc
                    ON request_fc.funds_center_id = %s
                LEFT JOIN public.commitment_item ci
                    ON ci.commitment_item_id = bm.commitment_item_id
                WHERE bm.budget_year IS NOT DISTINCT FROM %s
                  AND UPPER(TRIM(bm.budget_scope)) = %s
                  AND bm.budget_id <> %s
                  AND NOT (
                      bm.entity_id IS NOT DISTINCT FROM %s
                      AND bm.biro_id IS NOT DISTINCT FROM %s
                  )
                  AND bm.available_amount > 0
                  {scope_condition}
                ORDER BY bm.available_amount DESC, bm.budget_id
            """, (target["request_mapped_funds_center_id"], target["budget_year"], scope, target["budget_id"],
                  target["entity_id"], target["biro_id"]) + scope_params)
            rows = cursor.fetchall()
        items = []
        for row in rows:
            items.append({k: (str(v) if isinstance(v, Decimal) else v)
                          for k, v in row.items()})
        return jsonify({"items": items, "budget_scope": scope})
    except psycopg2.Error:
        app.logger.exception("Gagal memuat sumber realokasi")
        return jsonify({"error": "Sumber realokasi gagal dimuat"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/requests/<int:request_id>/approve", methods=["POST"])
def api_approval_direct_approve(request_id):
    guard = approval_mutation_guard()
    if guard is not None: return guard
    payload=request.get_json(silent=True) or {}
    instruction=str(payload.get('instruction') or '').strip()
    if len(instruction)>2000: return jsonify({'error':'Instruksi maksimal 2.000 karakter'}),400
    conn=None
    try:
        conn=get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                result=execute_approval(cur,session['user_id'],request_id,'approve',instruction=instruction)
        return jsonify(result)
    except (ApprovalEngineError,ValueError) as exc:
        if conn: conn.rollback()
        return jsonify({'error':str(exc)}),409
    except psycopg2.Error:
        if conn: conn.rollback()
        app.logger.exception('Approve satuan gagal')
        return jsonify({'error':'Approve gagal diproses. Tidak ada perubahan disimpan.'}),500
    finally:
        if conn: conn.close()

def _approval_history_filters():
    """One filter contract for the previews and history exports."""
    kind = request.args.get("kind", "ALL").upper().strip()
    status = request.args.get("status", "ALL").strip()
    keyword = request.args.get("q", "").strip()
    decision = request.args.get("decision", "ALL").strip()
    entity = request.args.get("entity", "").strip()
    biro = request.args.get("biro", "").strip()
    start_date = request.args.get("from", "").strip()
    end_date = request.args.get("to", "").strip()
    if kind not in {"ALL", "SATUAN", "BATCH"} or status not in {"ALL", "Approved", "Rejected"}:
        raise ValueError("Filter jenis atau status pengajuan tidak valid.")
    if decision not in {"ALL", "Approve", "Open Budget", "Approve with Reallocation", "Reject"}:
        raise ValueError("Filter keputusan tidak valid.")
    if len(keyword) > 150 or len(entity) > 100 or len(biro) > 100:
        raise ValueError("Filter terlalu panjang.")
    try:
        since = date.fromisoformat(start_date) if start_date else None
        until = date.fromisoformat(end_date) if end_date else None
    except ValueError:
        raise ValueError("Periode tidak valid.")
    if since and until and since > until:
        raise ValueError("Tanggal awal tidak boleh melebihi tanggal akhir.")

    where = ["br.request_status IN ('Approved','Rejected')"]
    params = []
    if kind == "SATUAN":
        where.append("br.batch_id IS NULL")
    elif kind == "BATCH":
        where.append("br.batch_id IS NOT NULL")
    if status != "ALL":
        where.append("br.request_status = %s")
        params.append(status)
    if decision != "ALL":
        where.append("latest_decision.decision = %s")
        params.append(decision)
    if since:
        where.append("latest_decision.decision_date::date >= %s")
        params.append(since)
    if until:
        where.append("latest_decision.decision_date::date <= %s")
        params.append(until)
    if entity:
        where.append("br.entity_id::text = %s")
        params.append(entity)
    if biro:
        # Prefer the mapped budget's bureau, then the submitter's bureau
        # only if it belongs to the request's entity (as in the detail view).
        where.append("""COALESCE(
            (SELECT bm.biro_id::text FROM public.budget_master bm
             JOIN public.biro bi ON bi.biro_id=bm.biro_id AND bi.entity_id=bm.entity_id
             WHERE bm.budget_id=br.budget_id AND bm.entity_id=br.entity_id LIMIT 1),
            (SELECT bi.biro_id::text FROM public.biro bi
             WHERE bi.biro_id=u.biro_id AND bi.entity_id=br.entity_id LIMIT 1)
        ) = %s""")
        params.append(biro)
    if keyword:
        where.append("""(
            br.request_id::text ILIKE %s
            OR ('REQ-' || LPAD(br.request_id::text, GREATEST(6,LENGTH(br.request_id::text)), '0')) ILIKE %s
            OR COALESCE(br.request_description,'') ILIKE %s
            OR COALESCE(u.username,'') ILIKE %s
            OR COALESCE(bb.batch_code,'') ILIKE %s
            OR COALESCE(('BXL-' || LPAD(bb.batch_id::text,GREATEST(6,LENGTH(bb.batch_id::text)),'0')), '') ILIKE %s
            OR COALESCE(br.input_profit_center::text,'') ILIKE %s
            OR COALESCE(br.input_cost_center::text,'') ILIKE %s
            OR COALESCE(br.input_gl_account::text,'') ILIKE %s
            OR EXISTS (SELECT 1 FROM public.fund f WHERE f.fund_id=br.mapped_fund_id AND f.fund_code::text ILIKE %s)
            OR EXISTS (SELECT 1 FROM public.funds_center fc WHERE fc.funds_center_id=br.mapped_funds_center_id AND fc.funds_center_code::text ILIKE %s)
            OR EXISTS (SELECT 1 FROM public.commitment_item ci WHERE ci.commitment_item_id=br.mapped_commitment_item_id AND ci.commitment_item_code::text ILIKE %s)
        )""")
        params.extend([f"%{keyword}%"]*12)
    return kind, status, keyword, where, params


def _history_json_row(row):
    return {k: str(v) if isinstance(v, Decimal) else v.isoformat()
            if hasattr(v, "isoformat") else v for k, v in row.items()}


def _approval_history_base(where):
    """Shared filtered dataset for preview and XLSX."""
    where_sql = " AND ".join(where)
    return f"""
        SELECT br.request_id, br.batch_id, br.transaction_date, br.request_date,
               br.pic, br.input_profit_center, br.input_cost_center, br.input_gl_account,
               br.request_amount, br.request_description, br.request_status,
               u.username AS requester_username, ue.unit_entity,
               COALESCE(budget_biro.biro_name,b.biro_name) AS biro_name,
               ('BXL-' || LPAD(bb.batch_id::text,GREATEST(6,LENGTH(bb.batch_id::text)),'0')) AS batch_code,
               f.fund_code, fc.funds_center_code, ci.commitment_item_code,
               latest_decision.decision AS approval_decision, latest_decision.decision_date,
               latest_decision.instruction AS approval_instruction,
               approver.username AS approval_username,
               CASE WHEN br.batch_id IS NULL THEN 'R:' || br.request_id::text
                    ELSE 'B:' || br.batch_id::text END AS group_key
        FROM public.budget_request br
        JOIN public.users u ON u.user_id=br.user_id
        LEFT JOIN public.budget_request_batch bb ON bb.batch_id=br.batch_id
        LEFT JOIN public.unit_entity ue ON ue.entity_id=br.entity_id
        LEFT JOIN public.biro b ON b.biro_id=u.biro_id AND b.entity_id=br.entity_id
        LEFT JOIN public.budget_master bm ON bm.budget_id=br.budget_id
        LEFT JOIN public.biro budget_biro ON budget_biro.biro_id=bm.biro_id
            AND budget_biro.entity_id=bm.entity_id AND bm.entity_id=br.entity_id
        LEFT JOIN public.fund f ON f.fund_id=br.mapped_fund_id
        LEFT JOIN public.funds_center fc ON fc.funds_center_id=br.mapped_funds_center_id
        LEFT JOIN public.commitment_item ci ON ci.commitment_item_id=br.mapped_commitment_item_id
        LEFT JOIN LATERAL (
            SELECT ad.decision, ad.decision_date, ad.instruction, ad.approval_user_id
            FROM public.approval_decision ad WHERE ad.request_id=br.request_id
            ORDER BY ad.decision_date DESC, ad.approval_id DESC LIMIT 1
        ) latest_decision ON TRUE
        LEFT JOIN public.users approver ON approver.user_id=latest_decision.approval_user_id
        WHERE {where_sql}
    """


def _approval_history_allocations(cur, ids):
    """Read stored allocation records and resolve available business mappings."""
    allocations = {}
    if ids:
        cur.execute("""
        SELECT
            ba.request_id, ba.allocation_id,
            ba.allocation_type,
            ba.amount,
            ba.instruction,
            ba.source_budget_id,
            ba.target_budget_id,
            ba.approved_by,
            allocation_actor.username AS allocation_username,
            sue.unit_entity AS source_unit_entity,
            sbiro.biro_name AS source_biro,
            sfc.funds_center_code AS source_fc,
            sci.commitment_item_code AS source_ci,
            CASE WHEN exact_fund.fund_count > 1 THEN NULL
                 ELSE COALESCE(exact_fund.fund_code, historical_fund.fund_code)
            END AS source_fund,
            CASE
                WHEN exact_fund.fund_count > 1 THEN NULL
                WHEN exact_fund.fund_code IS NOT NULL THEN 'confirmed_request_import'
                WHEN historical_fund.fund_code IS NOT NULL THEN 'historical_unique_reference'
                ELSE NULL
            END AS source_fund_basis,
            tue.unit_entity AS target_unit_entity,
            tbiro.biro_name AS target_biro,
            tfc.funds_center_code AS target_fc,
            tci.commitment_item_code AS target_ci
        FROM public.budget_allocation ba
        LEFT JOIN public.users allocation_actor ON allocation_actor.user_id = ba.approved_by
        LEFT JOIN LATERAL (
            SELECT ad.decision_date FROM public.approval_decision ad
            WHERE ad.request_id = ba.request_id
            ORDER BY ad.decision_date DESC, ad.approval_id DESC LIMIT 1
        ) allocation_decision ON TRUE
        LEFT JOIN public.budget_master sb ON sb.budget_id = ba.source_budget_id
        LEFT JOIN public.unit_entity sue ON sue.entity_id = sb.entity_id
        LEFT JOIN public.biro sbiro
          ON sbiro.biro_id = sb.biro_id AND sbiro.entity_id = sb.entity_id
        LEFT JOIN public.funds_center sfc ON sfc.funds_center_id = sb.funds_center_id
        LEFT JOIN public.commitment_item sci ON sci.commitment_item_id = sb.commitment_item_id
        LEFT JOIN public.budget_master tb ON tb.budget_id = ba.target_budget_id
        LEFT JOIN public.unit_entity tue ON tue.entity_id = tb.entity_id
        LEFT JOIN public.biro tbiro
          ON tbiro.biro_id = tb.biro_id AND tbiro.entity_id = tb.entity_id
        LEFT JOIN public.funds_center tfc ON tfc.funds_center_id = tb.funds_center_id
        LEFT JOIN public.commitment_item tci ON tci.commitment_item_id = tb.commitment_item_id
        -- Fund is not a key of budget_master. First try the actual processed
        -- import for this request and donor; never borrow the target's Fund.
        LEFT JOIN LATERAL (
            SELECT MIN(NULLIF(TRIM(air.fund_code), '')) AS fund_code,
                   COUNT(DISTINCT NULLIF(TRIM(air.fund_code), '')) AS fund_count
            FROM public.approval_import_rows air
            JOIN public.approval_import_batches aib
              ON aib.approval_import_id = air.approval_import_id
            WHERE air.request_id = ba.request_id
              AND air.source_budget_id = ba.source_budget_id
              AND air.validation_status = 'processed'
              AND aib.import_status IN ('completed','partially_processed')
        ) exact_fund ON TRUE
        -- A legacy manual donor may only have a historical request reference.
        -- Offer it only when there is exactly one distinct prior Fund code.
        LEFT JOIN LATERAL (
            SELECT MIN(ref.fund_code) AS fund_code
            FROM (
                SELECT NULLIF(TRIM(f.fund_code), '') AS fund_code
                FROM public.budget_request sr
                JOIN public.fund f ON f.fund_id = sr.mapped_fund_id
                WHERE sr.budget_id = ba.source_budget_id
                  AND sr.request_date <= allocation_decision.decision_date
                UNION
                SELECT NULLIF(TRIM(air.fund_code), '') AS fund_code
                FROM public.approval_import_rows air
                JOIN public.approval_import_batches aib
                  ON aib.approval_import_id = air.approval_import_id
                WHERE air.source_budget_id = ba.source_budget_id
                  AND air.validation_status = 'processed'
                  AND aib.import_status IN ('completed','partially_processed')
                  AND aib.confirmed_at <= allocation_decision.decision_date
            ) ref
            HAVING COUNT(DISTINCT ref.fund_code) = 1
        ) historical_fund ON TRUE
        WHERE ba.request_id = ANY(%s)
        ORDER BY ba.request_id, ba.allocation_id
    """, (ids,))
        for a in cur.fetchall():
            allocations.setdefault(a["request_id"], []).append(a)
    return allocations


@app.route("/api/approval/history", methods=["GET"])
def api_approval_history():
    """Read-only preview, paginated by submission group (never split a batch)."""
    guard = approval_api_guard()
    if guard is not None:
        return guard
    try:
        _, _, _, where, params = _approval_history_filters()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    page = max(1, request.args.get("page", 1, type=int))
    per_page = min(max(request.args.get("per_page", 5, type=int), 1), 30)
    base = _approval_history_base(where)
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            # Aggregate allocation once per request; no multiplication by joins.
            cur.execute(f"""
                WITH filtered AS ({base}),
                alloc AS (
                    SELECT ba.request_id,
                        SUM(ba.amount) FILTER (WHERE ba.allocation_type='Open Budget') AS opened,
                        SUM(ba.amount) FILTER (WHERE ba.allocation_type IN ('Reallocation FC_CI','Reallocation CI_Only')) AS reallocated
                    FROM public.budget_allocation ba
                    JOIN filtered fr ON fr.request_id=ba.request_id
                    GROUP BY ba.request_id
                )
                SELECT COUNT(DISTINCT fr.group_key)::integer AS total,
                       COUNT(*)::integer AS request_count,
                       COALESCE(SUM(fr.request_amount),0) AS requested,
                       COALESCE(SUM(fr.request_amount) FILTER (WHERE fr.request_status='Approved'),0) AS approved,
                       COALESCE(SUM(a.opened) FILTER (WHERE fr.request_status='Approved'),0) AS opened,
                       COALESCE(SUM(a.reallocated) FILTER (WHERE fr.request_status='Approved'),0) AS reallocated,
                       COUNT(*) FILTER (WHERE fr.request_status='Approved' AND (
                           fr.approval_decision IS NULL OR
                           (fr.approval_decision='Open Budget' AND a.opened IS NULL) OR
                           (fr.approval_decision='Approve with Reallocation' AND a.reallocated IS NULL)
                       ))::integer AS incomplete
                FROM filtered fr LEFT JOIN alloc a ON a.request_id=fr.request_id
            """, params)
            summary = cur.fetchone()
            total = summary["total"]
            pages = (total+per_page-1)//per_page
            page = min(page, max(1,pages))
            cur.execute(f"""
                WITH filtered AS ({base}),
                selected_groups AS (
                    SELECT group_key, MAX(COALESCE(decision_date,request_date)) AS group_date,
                           MAX(request_id) AS group_order
                    FROM filtered GROUP BY group_key
                    ORDER BY group_date DESC NULLS LAST, group_order DESC
                    LIMIT %s OFFSET %s
                )
                SELECT fr.* FROM filtered fr JOIN selected_groups sg ON sg.group_key=fr.group_key
                ORDER BY sg.group_date DESC NULLS LAST, sg.group_order DESC,
                         fr.decision_date DESC NULLS LAST, fr.request_id DESC
            """, params+[per_page,(page-1)*per_page])
            rows = cur.fetchall()
            ids = [int(r["request_id"]) for r in rows]
            allocations = {}
            if ids:
                allocations = _approval_history_allocations(cur, ids)
            cur.execute("SELECT entity_id, unit_entity FROM public.unit_entity ORDER BY unit_entity")
            entities = [_history_json_row(r) for r in cur.fetchall()]
            cur.execute("SELECT entity_id, biro_id, biro_name FROM public.biro ORDER BY biro_name")
            biros = [_history_json_row(r) for r in cur.fetchall()]
        items = []
        for row in rows:
            item = _history_json_row(row)
            item["allocations"] = [_history_json_row(a) for a in allocations.get(row["request_id"], [])]
            items.append(item)
        return jsonify({"items":items, "summary":_history_json_row(summary),
            "filters":{"entities":entities,"biros":biros},
            "pagination":{"page":page,"per_page":per_page,"total":total,"pages":pages}})
    except psycopg2.Error:
        app.logger.exception("Gagal memuat preview riwayat Approval")
        return jsonify({"error":"Gagal memuat riwayat Approval"}),500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/batches", methods=["GET"])
def api_approval_batches():
    """Daftar batch yang benar-benar berasal dari import Excel."""
    guard = approval_api_guard()
    if guard is not None:
        return guard

    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute("""
                SELECT
                    bb.batch_id,
                    ('BXL-' || LPAD(bb.batch_id::text, GREATEST(6, LENGTH(bb.batch_id::text)), '0')) AS batch_code,
                    bb.batch_code AS batch_code_original,
                    bb.uploaded_filename,
                    MIN(br.request_date) AS batch_date,
                    STRING_AGG(DISTINCT NULLIF(BTRIM(u.username), ''), ', '
                               ORDER BY NULLIF(BTRIM(u.username), '')) AS requester_username,
                    STRING_AGG(DISTINCT NULLIF(BTRIM(br.pic), ''), ', '
                               ORDER BY NULLIF(BTRIM(br.pic), '')) AS pic,
                    COUNT(br.request_id)::integer AS total_requests,
                    COUNT(*) FILTER (WHERE br.request_status = 'Pending')::integer AS pending,
                    COUNT(*) FILTER (WHERE br.request_status = 'Approved')::integer AS approved,
                    COUNT(*) FILTER (WHERE br.request_status = 'Rejected')::integer AS rejected,
                    COALESCE(SUM(br.request_amount), 0) AS total_amount,
                    COALESCE(SUM(br.request_amount)
                        FILTER (WHERE br.request_status = 'Approved'), 0) AS approved_amount,
                    MIN(ad_first.first_decision_date) AS first_decision_date
                FROM public.budget_request_batch bb
                JOIN public.budget_request br ON br.batch_id = bb.batch_id
                LEFT JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN (
                    SELECT request_id, MIN(decision_date) AS first_decision_date
                    FROM public.approval_decision
                    GROUP BY request_id
                ) ad_first ON ad_first.request_id = br.request_id
                GROUP BY bb.batch_id, bb.batch_code, bb.uploaded_filename
                ORDER BY
                    CASE WHEN COUNT(*) FILTER (WHERE br.request_status = 'Pending') > 0
                         THEN 0 ELSE 1 END ASC,
                    CASE WHEN COUNT(*) FILTER (WHERE br.request_status = 'Pending') > 0
                         THEN MIN(br.request_date) END ASC NULLS LAST,
                    MIN(ad_first.first_decision_date) ASC NULLS LAST,
                    bb.batch_id ASC
            """)
            rows = cursor.fetchall()

        items = []
        for row in rows:
            item = {}
            for key, value in row.items():
                if isinstance(value, Decimal):
                    item[key] = str(value)
                elif hasattr(value, "isoformat"):
                    item[key] = value.isoformat()
                else:
                    item[key] = value
            items.append(item)
        return jsonify({"items": items, "total": len(items)})
    except psycopg2.Error:
        app.logger.exception("Gagal memuat daftar batch approval")
        return jsonify({"error": "Daftar Batch Approval gagal dimuat"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/batches/<int:batch_id>", methods=["GET"])
def api_approval_batch_detail(batch_id):
    """Seluruh pengajuan yang menjadi anggota satu batch Excel."""
    guard = approval_api_guard()
    if guard is not None:
        return guard

    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            cursor.execute("""
                SELECT bb.batch_id,
                       ('BXL-' || LPAD(bb.batch_id::text, GREATEST(6, LENGTH(bb.batch_id::text)), '0')) AS batch_code,
                       bb.batch_code AS batch_code_original,
                       bb.uploaded_filename
                FROM public.budget_request_batch bb
                WHERE bb.batch_id = %s
            """, (batch_id,))
            batch = cursor.fetchone()
            if not batch:
                return jsonify({"error": "Batch tidak ditemukan"}), 404

            cursor.execute("""
                SELECT
                    br.request_id,
                    br.request_date,
                    br.request_amount,
                    br.budget_id,
                    br.shortage_amount,
                    bm.available_amount AS live_available,
                    bm.current_budget AS live_current,
                    bm.consumable_budget AS live_consumable,
                    br.budget_status,
                    br.request_status,
                    br.pic,
                    u.username AS requester_username,
                    ue.unit_entity,
                    COALESCE(budget_biro.biro_name, b.biro_name) AS biro_name,
                    ci.commitment_item_code,
                    ci.commitment_item_name,
                    latest_decision.decision AS approval_decision
                FROM public.budget_request br
                JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id = br.entity_id
                LEFT JOIN public.budget_master bm
                    ON bm.budget_id = br.budget_id AND bm.entity_id = br.entity_id
                LEFT JOIN public.biro budget_biro
                    ON budget_biro.biro_id = bm.biro_id AND budget_biro.entity_id = bm.entity_id
                LEFT JOIN public.biro b
                    ON b.biro_id = u.biro_id AND b.entity_id = br.entity_id
                LEFT JOIN public.commitment_item ci
                    ON ci.commitment_item_id = br.mapped_commitment_item_id
                LEFT JOIN LATERAL (
                    SELECT ad.decision
                    FROM public.approval_decision ad
                    WHERE ad.request_id = br.request_id
                    ORDER BY ad.decision_date DESC, ad.approval_id DESC
                    LIMIT 1
                ) latest_decision ON TRUE
                WHERE br.batch_id = %s
                ORDER BY br.request_id ASC
            """, (batch_id,))
            rows = cursor.fetchall()

        def serialize(row):
            item = {}
            for key, value in row.items():
                if isinstance(value, Decimal):
                    item[key] = str(value)
                elif hasattr(value, "isoformat"):
                    item[key] = value.isoformat()
                else:
                    item[key] = value
            return item

        batch_data = serialize(batch)
        request_items = []
        for row in rows:
            item = serialize(row)
            for key in ("budget_id", "live_available", "live_current", "live_consumable"):
                item.pop(key, None)
            request_items.append(item)
        mass_plan = _stage_batch_plan(rows)
        by_id = {item["request_id"]: item for item in mass_plan["items"]}
        for item in request_items:
            if item["request_id"] in by_id:
                plan_item = by_id[item["request_id"]]
                item.update({k: v for k, v in plan_item.items() if k != "budget_id"})
        return jsonify({"batch": batch_data, "items": request_items, "total": len(request_items),
                        "mass_plan": mass_plan})
    except psycopg2.Error:
        app.logger.exception("Gagal memuat detail batch approval %s", batch_id)
        return jsonify({"error": "Detail Batch Approval gagal dimuat"}), 500
    finally:
        if conn is not None:
            conn.close()


# Approval massal website: hitung dengan engine yang sama seperti Approval Satuan.
def _batch_plan_display(plan):
    return {
        "mode": plan["mode"],
        "request_amount": str(plan["request_amount"]),
        "available_used": str(min(plan["request_amount"], plan["available"])),
        "open_amount": str(plan["hold_to_open"]),
        "reallocation_amount": str(plan["required_reallocation"]),
        "shortage_amount": str(plan["shortage"]),
    }


def _batch_selected_ids(payload):
    raw_batch = payload.get("batch_id")
    raw_ids = payload.get("request_ids")
    if isinstance(raw_batch, bool) or not str(raw_batch).isdigit() or int(raw_batch) <= 0:
        raise ValueError("Batch ID tidak valid.")
    if not isinstance(raw_ids, list) or not 1 <= len(raw_ids) <= 200:
        raise ValueError("Pilih 1 sampai 200 pengajuan.")
    if any(isinstance(v, bool) or not str(v).isdigit() or int(v) <= 0 for v in raw_ids):
        raise ValueError("Request ID tidak valid.")
    ids = [int(v) for v in raw_ids]
    if len(set(ids)) != len(ids):
        raise ValueError("Request ID duplikat.")
    return int(raw_batch), sorted(ids)


def _batch_preview_rows(rows, ids, batch_id):
    by_id = {r["request_id"]: r for r in rows}
    balances = {}
    result = []
    for rid in ids:
        row = by_id.get(rid)
        item = {"request_id": rid, "eligible": False, "mode": "unavailable"}
        if not row or row["batch_id"] != batch_id or row["request_status"] != "Pending":
            item["message"] = "Pengajuan bukan anggota batch ini atau tidak lagi Pending."
        else:
            try:
                bid = row["budget_id"]
                if bid is None:
                    raise ApprovalEngineError("Budget target tidak ditemukan")
                if bid not in balances:
                    balances[bid] = [row["available_amount"], row["current_budget"],
                                     row["consumable_budget"]]
                av, curr, consumable = balances[bid]
                plan = budget_plan(row["request_amount"], av, curr, consumable)
                item.update(_batch_plan_display(plan))
                if plan["mode"] == "reallocate":
                    item["message"] = "Perlu realokasi. Proses melalui Detail."
                else:
                    item["eligible"] = True
                    item["message"] = "Siap diproses."
                    # Simulasikan pemakaian saldo dan Hold untuk request berikutnya.
                    balances[bid] = [plan["available"] + plan["hold_to_open"] - plan["request_amount"],
                                     Decimal(str(curr)), Decimal(str(consumable)) + plan["hold_to_open"]]
            except (ApprovalEngineError, InvalidOperation, TypeError, ValueError):
                item["message"] = "Data budget belum tersedia atau tidak valid."
        result.append(item)
    return result


# Approval massal bertahap: Approve -> Open Budget -> Detail realokasi.
# Preview bersifat read-only; seluruh saldo dihitung menurut budget_id,
# bukan menurut jumlah baris maupun kode mapping yang ditampilkan.
def _stage_batch_plan(rows):
    pending = sorted(
        (r for r in rows if r["request_status"] == "Pending"),
        key=lambda r: (r["request_date"] is None, str(r["request_date"] or ""), r["request_id"])
    )
    balances, items = {}, {}
    stages = {m: [] for m in ("approve", "open", "reallocate", "unavailable")}

    def get_plan(row):
        bid = row["budget_id"]
        if bid is None or row["live_available"] is None:
            raise ApprovalEngineError("Budget target tidak ditemukan atau mapping tidak valid")
        if bid not in balances:
            balances[bid] = [Decimal(str(row[k])) for k in
                             ("live_available", "live_current", "live_consumable")]
        return budget_plan(row["request_amount"], *balances[bid])

    # First pass reserves available budget for requests that can be fulfilled
    # in full, before any Approval Hold is opened.
    for stage in ("approve", "open"):
        for row in pending:
            rid, bid = row["request_id"], row["budget_id"]
            if rid in items:
                continue
            try:
                plan = get_plan(row)
            except (ApprovalEngineError, InvalidOperation, TypeError, ValueError):
                item = {"request_id": rid, "mode": "unavailable",
                        "message": "Budget target atau saldo tidak valid. Periksa melalui Detail."}
                items[rid] = item
                stages["unavailable"].append(item)
                continue
            if plan["mode"] != stage:
                continue
            item = {"request_id": rid, "budget_id": bid, **_batch_plan_display(plan)}
            stages[stage].append(item)
            items[rid] = item
            av, current, consumable = balances[bid]
            opened = plan["hold_to_open"]
            balances[bid] = [av + opened - plan["request_amount"], current, consumable + opened]

    # Remaining rows need donors. Do not reserve any funds for unconfirmed
    # reallocation: their shortages are estimates and must be checked in Detail.
    for row in pending:
        rid = row["request_id"]
        if rid not in items:
            plan = get_plan(row)
            item = {"request_id": rid, "budget_id": row["budget_id"], **_batch_plan_display(plan)}
            items[rid] = item
            stages["reallocate"].append(item)

    summary = {}
    for mode, plans in stages.items():
        summary[mode] = {
            "count": len(plans),
            "amount": str(sum((Decimal(p.get("request_amount", "0")) for p in plans), Decimal(0))),
            "open_amount": str(sum((Decimal(p.get("open_amount", "0")) for p in plans), Decimal(0))),
            "plans": plans if mode in ("approve", "open") else [],
        }
    next_stage = ("approve" if stages["approve"] else
                  "open" if stages["open"] else
                  "reallocate" if stages["reallocate"] else
                  "unavailable" if stages["unavailable"] else None)
    return {"stages": summary, "next_stage": next_stage,
            "items": [items[r["request_id"]] for r in pending]}


@app.route("/api/approval/batches/<int:batch_id>/mass-confirm", methods=["POST"])
def api_approval_batch_mass_confirm(batch_id):
    """Confirm exactly the reviewed stage, atomically, with fresh locked balances."""
    guard = approval_mutation_guard()
    if guard is not None:
        return guard
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or payload.get("stage") not in ("approve", "open"):
        return jsonify({"error": "Tahap approval massal tidak valid"}), 400
    stage = payload["stage"]
    expected = payload.get("plans")
    if not isinstance(expected, list) or not expected or any(not isinstance(p, dict) for p in expected):
        return jsonify({"error": "Muat ulang rincian batch sebelum konfirmasi"}), 400

    conn = None
    try:
        conn = get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                # Lock requests first, then every affected budget in sorted ID
                # order. The shared engine uses the same request -> budget order.
                cur.execute("""SELECT request_id, request_date, request_status,
                                      request_amount, budget_id, entity_id
                               FROM public.budget_request
                               WHERE batch_id=%s AND request_status='Pending'
                               ORDER BY request_id FOR UPDATE""", (batch_id,))
                rows = cur.fetchall()
                bids = sorted({r["budget_id"] for r in rows if r["budget_id"] is not None})
                budgets = {}
                if bids:
                    cur.execute("""SELECT budget_id, entity_id, available_amount AS live_available,
                                          current_budget AS live_current, consumable_budget AS live_consumable
                                   FROM public.budget_master WHERE budget_id=ANY(%s)
                                   ORDER BY budget_id FOR UPDATE""", (bids,))
                    budgets = {r["budget_id"]: r for r in cur.fetchall()}
                for row in rows:
                    budget = budgets.get(row["budget_id"])
                    for key in ("live_available", "live_current", "live_consumable"):
                        row[key] = (budget[key] if budget and budget["entity_id"] == row["entity_id"]
                                    else None)
                plan = _stage_batch_plan(rows)
                if plan["next_stage"] != stage or plan["stages"][stage]["plans"] != expected:
                    raise ApprovalEngineError("Rencana approval berubah. Tidak ada perubahan disimpan. "
                                              "Periksa kembali rincian batch yang terbaru.")
                results = []
                for item in plan["stages"][stage]["plans"]:
                    results.append(execute_approval(
                        cur, session["user_id"], item["request_id"], stage,
                        expected_batch_id=batch_id,
                        open_amount=Decimal(item["open_amount"]) if stage == "open" else None,
                        instruction=f"Approval Massal BXL-{batch_id:06d}"
                    ))
        return jsonify({"processed": len(results), "stage": stage,
                        "total_amount": str(sum((Decimal(r["approved_amount"]) for r in results), Decimal(0))),
                        "message": f"{len(results)} pengajuan berhasil disetujui"})
    except (ApprovalEngineError, InvalidOperation, ValueError, TypeError) as exc:
        if conn is not None:
            conn.rollback()
        return jsonify({"error": str(exc) or "Data approval tidak valid."}), 409
    except psycopg2.Error:
        if conn is not None:
            conn.rollback()
        app.logger.exception("Konfirmasi approval massal gagal untuk batch %s", batch_id)
        return jsonify({"error": "Approval massal gagal. Seluruh perubahan tahap ini dibatalkan."}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/requests/batch-preview", methods=["POST"])
def api_approval_batch_preview():
    guard = approval_mutation_guard()
    if guard is not None:
        return guard
    payload = request.get_json(silent=True) or {}
    if not isinstance(payload, dict):
        return jsonify({"error": "Data pilihan tidak valid"}), 400
    try:
        batch_id, ids = _batch_selected_ids(payload)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute("""SELECT br.request_id, br.batch_id, br.request_status,
                       br.request_amount, br.budget_id, bm.available_amount,
                       bm.current_budget, bm.consumable_budget
                       FROM public.budget_request br
                       LEFT JOIN public.budget_master bm ON bm.budget_id=br.budget_id
                       WHERE br.batch_id=%s AND br.request_id=ANY(%s)""", (batch_id, ids))
            items = _batch_preview_rows(cur.fetchall(), ids, batch_id)
        ready = [r for r in items if r["eligible"]]
        totals = {key: str(sum((Decimal(r[key]) for r in ready), Decimal(0)))
                  for key in ("request_amount", "available_used", "open_amount")}
        return jsonify({"items": items, "totals": totals, "ready": len(ready),
                        "skipped": len(items)-len(ready)})
    except psycopg2.Error:
        app.logger.exception("Pemeriksaan batch gagal")
        return jsonify({"error": "Pemeriksaan budget gagal"}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/requests/batch-confirm", methods=["POST"])
def api_approval_batch_confirm():
    guard = approval_mutation_guard()
    if guard is not None:
        return guard
    payload = request.get_json(silent=True) or {}
    if not isinstance(payload, dict):
        return jsonify({"error": "Data konfirmasi tidak valid"}), 400
    try:
        plans = payload.get("plans")
        if not isinstance(plans, list) or any(not isinstance(x, dict) for x in plans):
            raise ValueError("Lakukan pemeriksaan budget terlebih dahulu.")
        batch_id, ids = _batch_selected_ids({"batch_id": payload.get("batch_id"),
                                            "request_ids": [x.get("request_id") for x in plans]})
        expected = {}
        for x in plans:
            if x.get("mode") not in ("approve", "open"):
                raise ValueError("Realokasi harus dilakukan melalui Detail.")
            values = {k: Decimal(str(x[k])) for k in ("request_amount", "available_used", "open_amount")}
            if any(not v.is_finite() or v < 0 for v in values.values()):
                raise ValueError("Nominal konfirmasi tidak valid.")
            expected[int(x["request_id"])] = (x["mode"], values)
    except (ValueError, InvalidOperation, KeyError, TypeError) as exc:
        return jsonify({"error": str(exc) or "Data konfirmasi tidak valid."}), 400
    results = []
    for rid in ids:
        conn = None
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor(cursor_factory=RealDictCursor) as cur:
                    # Kunci request lalu budget, sama dengan urutan shared engine.
                    cur.execute("""SELECT request_id, batch_id, request_status, request_amount, budget_id
                                   FROM public.budget_request WHERE request_id=%s FOR UPDATE""", (rid,))
                    row = cur.fetchone()
                    if not row or row["batch_id"] != batch_id or row["request_status"] != "Pending":
                        raise ApprovalEngineError("Pengajuan bukan anggota batch atau tidak lagi Pending")
                    cur.execute("""SELECT available_amount, current_budget, consumable_budget
                                   FROM public.budget_master WHERE budget_id=%s FOR UPDATE""", (row["budget_id"],))
                    balance = cur.fetchone()
                    if not balance:
                        raise ApprovalEngineError("Budget target tidak ditemukan")
                    plan = budget_plan(row["request_amount"], balance["available_amount"],
                                       balance["current_budget"], balance["consumable_budget"])
                    actual = _batch_plan_display(plan)
                    mode, values = expected[rid]
                    if plan["mode"] != mode or any(Decimal(actual[k]) != v for k,v in values.items()):
                        raise ApprovalEngineError("Kondisi budget berubah. Lakukan pemeriksaan ulang.")
                    result = execute_approval(cur, session["user_id"], rid, mode,
                        instruction=f"Approval Batch {batch_id}", expected_batch_id=batch_id,
                        open_amount=plan["hold_to_open"] if mode == "open" else None)
            results.append({"request_id": rid, "status": "processed", **result})
        except (ApprovalEngineError, InvalidOperation, ValueError, TypeError) as exc:
            results.append({"request_id": rid, "status": "failed", "message": str(exc) or "Data budget tidak valid."})
        except psycopg2.Error:
            app.logger.exception("Konfirmasi batch gagal untuk REQ-%s", rid)
            results.append({"request_id": rid, "status": "failed", "message": "Transaksi gagal; perubahan request ini tidak disimpan."})
        finally:
            if conn is not None:
                conn.close()
    processed = sum(r["status"] == "processed" for r in results)
    return jsonify({"processed": processed, "failed": len(results)-processed, "results": results})


@app.route("/api/approval/requests/batch-approve", methods=["POST"])
def api_approval_batch_approve():
    guard=approval_mutation_guard()
    if guard is not None: return guard
    payload=request.get_json(silent=True) or {}
    raw_ids=payload.get('request_ids')
    raw_batch=payload.get('batch_id')
    instruction=str(payload.get('instruction') or '').strip()
    if not isinstance(raw_ids,list) or not raw_ids or len(raw_ids)>200:
        return jsonify({'error':'Pilih 1 sampai 200 pengajuan'}),400
    if len(instruction)>2000: return jsonify({'error':'Instruksi maksimal 2.000 karakter'}),400
    if raw_batch is not None and (isinstance(raw_batch,bool) or not str(raw_batch).isdigit()):
        return jsonify({'error':'Batch ID tidak valid'}),400
    if any(isinstance(v,bool) or not str(v).isdigit() or int(v)<=0 for v in raw_ids):
        return jsonify({'error':'Request ID tidak valid'}),400
    ids=[int(x) for x in raw_ids]
    if len(set(ids))!=len(ids): return jsonify({'error':'Request ID duplikat'}),400
    conn=None
    try:
        conn=get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                # Lock seluruh request terlebih dahulu, agar tidak ada transaksi lain
                # mengubah status saat batch sedang diproses.
                cur.execute('SELECT request_id FROM public.budget_request WHERE request_id=ANY(%s) ORDER BY request_id FOR UPDATE',(sorted(ids),))
                if len(cur.fetchall())!=len(ids): raise ApprovalEngineError('Salah satu pengajuan tidak ditemukan')
                results=[execute_approval(cur,session['user_id'],rid,'approve',instruction=instruction,
                             expected_batch_id=int(raw_batch) if raw_batch is not None else None)
                         for rid in sorted(ids)]
        return jsonify({'message':f'{len(results)} pengajuan berhasil disetujui dalam satu Batch Approval',
                        'request_status':'Approved','approved_count':len(results),
                        'approved':[{'request_id':r['request_id'],'approved_amount':r['approved_amount']} for r in results]})
    except (ApprovalEngineError,ValueError) as exc:
        if conn: conn.rollback()
        return jsonify({'error':str(exc)}),409
    except psycopg2.Error:
        if conn: conn.rollback()
        app.logger.exception('Batch approve gagal')
        return jsonify({'error':'Batch Approval gagal. Tidak ada perubahan disimpan.'}),500
    finally:
        if conn: conn.close()

@app.route("/api/approval/requests/<int:request_id>/open-budget", methods=["POST"])
def api_approval_open_budget(request_id):
    guard=approval_mutation_guard()
    if guard is not None: return guard
    payload=request.get_json(silent=True) or {}
    try: amount=_approval_decimal(payload.get('amount'),'Nominal Open Budget')
    except ValueError as exc: return jsonify({'error':str(exc)}),400
    instruction=str(payload.get('instruction') or '').strip()
    if len(instruction)>2000: return jsonify({'error':'Instruksi maksimal 2.000 karakter'}),400
    conn=None
    try:
        conn=get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                result=execute_approval(cur,session['user_id'],request_id,'open',instruction=instruction,open_amount=amount)
        return jsonify(result)
    except (ApprovalEngineError,ValueError) as exc:
        if conn: conn.rollback()
        return jsonify({'error':str(exc)}),409
    except psycopg2.Error:
        if conn: conn.rollback()
        app.logger.exception('Open Budget gagal')
        return jsonify({'error':'Open Budget gagal. Tidak ada perubahan disimpan.'}),500
    finally:
        if conn: conn.close()

@app.route("/api/approval/requests/<int:request_id>/reject", methods=["POST"])
def api_approval_reject(request_id):
    """Tolak satu pengajuan Pending. Tidak mengubah saldo budget_master."""
    guard = approval_mutation_guard()
    if guard is not None: return guard
    payload = request.get_json(silent=True) or {}
    reason = str(payload.get('reason') or '').strip()
    if not reason: return jsonify({'error': 'Alasan penolakan wajib diisi'}), 400
    if len(reason) > 2000: return jsonify({'error': 'Alasan maksimal 2.000 karakter'}), 400
    conn = None
    try:
        conn = get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("""SELECT request_id, request_status FROM public.budget_request
                               WHERE request_id=%s FOR UPDATE""", (request_id,))
                row = cur.fetchone()
                if not row:
                    raise ApprovalEngineError('Pengajuan tidak ditemukan.')
                if row['request_status'] != 'Pending':
                    raise ApprovalEngineError('Hanya pengajuan Pending yang dapat ditolak.')
                cur.execute("""UPDATE public.budget_request SET request_status='Rejected'
                               WHERE request_id=%s""", (request_id,))
                _approval_record_decision(cur, request_id, 'Reject', None, reason)
        return jsonify({'request_id': request_id, 'request_status': 'Rejected',
                        'approval_decision': 'Reject',
                        'message': 'Pengajuan berhasil ditolak. Saldo anggaran tidak berubah.'})
    except ApprovalEngineError as exc:
        if conn: conn.rollback()
        return jsonify({'error': str(exc)}), 409
    except psycopg2.Error:
        if conn: conn.rollback()
        app.logger.exception('Reject gagal')
        return jsonify({'error': 'Penolakan gagal diproses. Tidak ada perubahan disimpan.'}), 500
    finally:
        if conn: conn.close()


@app.route("/api/approval/requests/<int:request_id>/reallocate", methods=["POST"])
def api_approval_reallocate(request_id):
    guard=approval_mutation_guard()
    if guard is not None: return guard
    payload=request.get_json(silent=True) or {}
    raw=payload.get('allocations')
    if not isinstance(raw,list) or not raw:
        raw=[{'source_budget_id':payload.get('source_budget_id'),
              'amount':payload.get('amount'),'allocation_date':payload.get('allocation_date'),
              'instruction':payload.get('instruction','')}]
    if len(raw)>50: return jsonify({'error':'Maksimal 50 baris realokasi'}),400
    instruction=str(payload.get('instruction') or '').strip()
    if len(instruction)>2000: return jsonify({'error':'Instruksi maksimal 2.000 karakter'}),400
    try:
        allocs=[]
        for idx,item in enumerate(raw,1):
            if not isinstance(item,dict): raise ValueError(f'Baris {idx} tidak valid.')
            bid=item.get('source_budget_id')
            if isinstance(bid,bool) or not str(bid or '').isdigit() or int(bid)<=0:
                raise ValueError(f'Sumber budget pada baris {idx} wajib dipilih.')
            dt=date.fromisoformat(str(item.get('allocation_date') or ''))
            allocs.append({**item,'source_budget_id':int(bid),
                           'amount':_approval_decimal(item.get('amount'),f'Nominal baris {idx}'),
                           'allocation_date':dt})
    except (ValueError,TypeError) as exc:
        return jsonify({'error':str(exc)}),400
    conn=None
    try:
        conn=get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                result=execute_approval(cur,session['user_id'],request_id,'reallocate',allocations=allocs,instruction=instruction)
        return jsonify(result)
    except (ApprovalEngineError,ValueError) as exc:
        if conn: conn.rollback()
        return jsonify({'error':str(exc)}),409
    except psycopg2.Error:
        if conn: conn.rollback()
        app.logger.exception('Reallocation gagal')
        return jsonify({'error':'Reallocation gagal. Tidak ada perubahan disimpan.'}),500
    finally:
        if conn: conn.close()

# ============================================================
# APPROVAL EXCEL IMPORT: UPLOAD -> PREVIEW -> CONFIRM
# Partial success per Request ID. Invalid rows remain Pending.
# ============================================================

@app.route("/api/approval/batches/<int:batch_id>/upload", methods=["POST"])
def api_approval_excel_upload(batch_id):
    guard = approval_mutation_guard()
    if guard is not None:
        return guard

    conn = None
    file = request.files.get("file")
    if not file or not file.filename or not file.filename.lower().endswith(".xlsx"):
        return jsonify({"error": "Pilih file template Approval berformat .xlsx"}), 400

    raw = file.read(15 * 1024 * 1024 + 1)
    if len(raw) > 15 * 1024 * 1024:
        return jsonify({"error": "Ukuran file maksimal 15 MB"}), 413

    filename = file.filename.replace("\\", "/").rsplit("/", 1)[-1][:255]
    digest = hashlib.sha256(raw).hexdigest()
    parsed_rows = []
    try:
        wb = load_workbook(BytesIO(raw), read_only=True, data_only=True)
        required_sheets = {"APPROVAL", "REQUEST_MAP"}
        if not required_sheets.issubset(set(wb.sheetnames)):
            return jsonify({"error": "Sheet APPROVAL dan REQUEST_MAP wajib tersedia. Unduh template terbaru."}), 422

        ws = wb["APPROVAL"]
        header_row = None
        for rn in range(1, min(ws.max_row or 1, 10) + 1):
            headers = [str(ws.cell(rn, c).value or "").strip().upper() for c in range(1, 8)]
            if headers[0:5] == ["DATE", "INSTRUCTION", "FUND", "FUNDS CENTER", "COMMITMENT ITEM"] and headers[6] == "AMOUNT":
                header_row = rn
                break
        if not header_row:
            return jsonify({"error": "Susunan kolom sheet APPROVAL tidak sesuai template SILOG"}), 422

        map_ws = wb["REQUEST_MAP"]
        map_headers = [str(c.value or "").strip().upper() for c in next(map_ws.iter_rows(min_row=1, max_row=1))]
        if map_headers[:5] != ["REQUEST ID", "BATCH ID", "STATUS", "APPROVAL ROW START", "APPROVAL ROW END"]:
            return jsonify({"error": "Susunan kolom REQUEST_MAP tidak sesuai template SILOG"}), 422

        mappings = []
        seen_ids = set()
        for vals in map_ws.iter_rows(min_row=2, values_only=True):
            if not vals or vals[0] in (None, ""):
                continue
            try:
                rid, map_batch = int(vals[0]), int(vals[1])
                row_start, row_end = int(vals[3]), int(vals[4])
            except (TypeError, ValueError, IndexError):
                return jsonify({"error": "REQUEST_MAP berisi Request ID, Batch ID, atau rentang baris yang tidak valid"}), 422
            if rid in seen_ids or row_start < header_row + 1 or row_end < row_start:
                return jsonify({"error": f"REQUEST_MAP duplikat atau rentang baris tidak valid untuk Request ID {rid}"}), 422
            seen_ids.add(rid)
            mappings.append({"request_id": rid, "batch_id": map_batch, "start": row_start, "end": row_end})

        if not mappings:
            return jsonify({"error": "REQUEST_MAP tidak berisi pengajuan"}), 422

        # A row may belong to exactly one Request ID; overlapping ranges are ambiguous.
        occupied_rows = {}
        for mapping in mappings:
            if mapping["end"] > (ws.max_row or header_row):
                return jsonify({"error": f"Rentang APPROVAL untuk REQ-{mapping['request_id']} melebihi jumlah baris"}), 422
            for excel_row in range(mapping["start"], mapping["end"] + 1):
                if excel_row in occupied_rows:
                    return jsonify({"error": f"Rentang APPROVAL tumpang tindih antara REQ-{occupied_rows[excel_row]} dan REQ-{mapping['request_id']}"}), 422
                occupied_rows[excel_row] = mapping["request_id"]

        for rn in range(header_row + 1, (ws.max_row or header_row) + 1):
            vals = [ws.cell(rn, c).value for c in range(1, 8)]
            if not any(v not in (None, "") for v in vals):
                continue
            dt, instruction, fund, fc, ci, source_entity_raw, amount_raw = vals
            source_biro_raw = ws.cell(rn, 8).value

            # Baris petunjuk pada template (mis. "(TANGGAL)", "(+/-) OPSIONAL",
            # "(LINK COSTCENTER)", "(LINK G/L)", "(NOMINAL)") bukan transaksi.
            # Abaikan baris tersebut sebelum mencari REQUEST_MAP agar tidak tampil
            # sebagai orphan/invalid row pada Preview.
            instruction_text = str(instruction or "").strip()
            placeholder_values = {
                str(v or "").strip().upper()
                for v in (dt, instruction, fund, fc, ci, amount_raw)
                if v not in (None, "")
            }
            is_instruction_guide = (
                instruction_text.upper() not in ("+", "-")
                and any(
                    token in placeholder_values
                    for token in ("(TANGGAL)", "(+/-) OPSIONAL", "(LINK COSTCENTER)",
                                  "(LINK G/L)", "(NOMINAL)")
                )
            )
            if is_instruction_guide:
                continue
            mapping = next((m for m in mappings if m["start"] <= rn <= m["end"]), None)
            item = {
                "request_id": mapping["request_id"] if mapping else None,
                "excel_row_number": rn,
                "instruction": str(instruction or "").strip(),
                "fund_code": str(fund or "").strip().upper(),
                "funds_center_code": str(fc or "").strip().upper(),
                "commitment_item_code": str(ci or "").strip().upper(),
                "amount": None,
                "source_entity_name": str(source_entity_raw or "").strip(),
                "source_biro_code": str(source_biro_raw or "").strip(),
                "allocation_date": dt.isoformat() if hasattr(dt, "isoformat") else str(dt or ""),
                "validation_status": "invalid",
                "validation_message": ""
            }
            if not mapping:
                item["validation_message"] = "Baris tidak terhubung dengan Request ID pada REQUEST_MAP."
            elif item["instruction"] not in ("+", "-"):
                item["validation_message"] = "INSTRUCTION harus berupa + atau -."
            elif not item["commitment_item_code"] or (item["instruction"] == "+" and not item["fund_code"]):
                item["validation_message"] = "COMMITMENT ITEM wajib diisi; FUND wajib untuk instruksi target (+)."
            else:
                try:
                    amount = Decimal(str(amount_raw).replace(",", "").strip())
                    if not amount.is_finite() or amount <= 0 or amount.quantize(Decimal("0.01")) != amount:
                        raise ValueError()
                    item["amount"] = amount
                    item["validation_status"] = "valid"
                except Exception:
                    item["validation_message"] = "AMOUNT harus berupa angka positif dengan maksimal dua desimal."
            parsed_rows.append(item)

        if not parsed_rows:
            return jsonify({"error": "Tidak ada instruksi pada sheet APPROVAL"}), 422

        parsed_request_ids = {row["request_id"] for row in parsed_rows if row["request_id"] is not None}
        missing_instruction_ids = [m["request_id"] for m in mappings if m["request_id"] not in parsed_request_ids]
        if missing_instruction_ids:
            labels = ", ".join(f"REQ-{rid}" for rid in missing_instruction_ids)
            return jsonify({"error": f"REQUEST_MAP memiliki pengajuan tanpa instruksi APPROVAL: {labels}"}), 422

        # Ensure the workbook belongs to the selected batch and each mapped request is a member.
        conn = get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("SELECT batch_id FROM public.budget_request_batch WHERE batch_id = %s", (batch_id,))
                if not cur.fetchone():
                    return jsonify({"error": "Batch tidak ditemukan"}), 404

                if any(m["batch_id"] != batch_id for m in mappings):
                    return jsonify({"error": "REQUEST_MAP memuat Batch ID yang berbeda dari batch yang sedang dibuka"}), 422

                cur.execute("""
                    SELECT request_id, batch_id, request_status, budget_id,
                           request_amount, shortage_amount
                    FROM public.budget_request
                    WHERE request_id = ANY(%s)
                """, ([m["request_id"] for m in mappings],))
                reqs = {r["request_id"]: r for r in cur.fetchall()}
                if len(reqs) != len(mappings):
                    return jsonify({"error": "Ada Request ID pada REQUEST_MAP yang tidak ditemukan"}), 422

                for m in mappings:
                    req = reqs[m["request_id"]]
                    if req["batch_id"] != batch_id:
                        return jsonify({"error": f"REQ-{m['request_id']} bukan anggota batch ini"}), 422
                    if req["request_status"] != "Pending":
                        for row in parsed_rows:
                            if row["request_id"] == m["request_id"]:
                                row["validation_status"] = "invalid"
                                row["validation_message"] = f"Status pengajuan bukan Pending (status saat ini: {req['request_status']})."

                # Validate groups by Request ID. One '+' is direct approve candidate;
                # one '+' target plus one or more '-' sources is a reallocation candidate.
                grouped = {}
                for row in parsed_rows:
                    if row["request_id"] is not None:
                        grouped.setdefault(row["request_id"], []).append(row)

                for rid, group in grouped.items():
                    if any(x["validation_status"] != "valid" for x in group):
                        continue
                    plus = [x for x in group if x["instruction"] == "+"]
                    minus = [x for x in group if x["instruction"] == "-"]
                    if len(plus) != 1:
                        msg = "Setiap Request ID harus memiliki tepat satu baris instruksi + sebagai target."
                        for x in group:
                            x["validation_status"], x["validation_message"] = "invalid", msg
                        continue

                    # Target '+' must match the mapped budget of this request.
                    cur.execute("""
                        SELECT f.fund_code, fc.funds_center_code, ci.commitment_item_code
                        FROM public.budget_request br
                        LEFT JOIN public.fund f ON f.fund_id = br.mapped_fund_id
                        LEFT JOIN public.funds_center fc ON fc.funds_center_id = br.mapped_funds_center_id
                        LEFT JOIN public.commitment_item ci ON ci.commitment_item_id = br.mapped_commitment_item_id
                        WHERE br.request_id = %s
                    """, (rid,))
                    target_codes = cur.fetchone()
                    p = plus[0]
                    if not target_codes or (
                        p["fund_code"] != str(target_codes["fund_code"] or "").strip().upper()
                        or (target_codes["funds_center_code"] and
                            p["funds_center_code"] != str(target_codes["funds_center_code"]).strip().upper())
                        or p["commitment_item_code"] != str(target_codes["commitment_item_code"] or "").strip().upper()
                    ):
                        for x in group:
                            x["validation_status"], x["validation_message"] = "invalid", "Instruksi + harus sesuai dengan mapping budget target pengajuan."
                        continue

                    if not minus:
                        # One '+' means approval using automatic Available -> Hold priority.
                        continue

                    if sum(x["amount"] for x in minus) != p["amount"]:
                        for x in group:
                            x["validation_status"], x["validation_message"] = "invalid", "Total instruksi - harus sama dengan instruksi + (nominal realokasi) pada Request ID ini."
                        continue

                    cur.execute("""
                        SELECT bm.budget_id, bm.entity_id, bm.biro_id, bm.budget_year,
                               UPPER(TRIM(bm.budget_scope)) AS budget_scope,
                               bm.funds_center_id, bm.commitment_item_id,
                               bm.available_amount
                        FROM public.budget_master bm
                        WHERE bm.budget_id = %s
                    """, (reqs[rid]["budget_id"],))
                    target_budget = cur.fetchone()
                    if not target_budget:
                        for x in group:
                            x["validation_status"], x["validation_message"] = "invalid", "Budget target pengajuan tidak ditemukan."
                        continue

                    scope = str(target_budget["budget_scope"] or "").strip().upper()
                    # Identifikasi sumber dari informasi bisnis yang diisi Approval,
                    # bukan dari budget_id internal. Kandidat bisa dilihat pada sheet
                    # DONOR_OPTIONS. Pair (unit_entity, biro_code) + scope + CI (+FC)
                    # harus menunjuk SATU budget_master; jangan pilih secara acak.
                    selected_donor_amounts = {}
                    for line in minus:
                        source_entity = line.get("source_entity_name", "").strip().upper()
                        source_biro = " ".join(line.get("source_biro_code", "").split()).upper()
                        if not source_entity or not source_biro:
                            msg = (
                                "Instruksi - wajib mengisi SOURCE ENTITY (kolom F) "
                                "dan SOURCE BIRO (kolom H), sesuai sheet DONOR_OPTIONS."
                            )
                            for x in group:
                                x["validation_status"], x["validation_message"] = "invalid", msg
                            break

                        cur.execute("""
                            SELECT bm.budget_id, bm.available_amount, bm.entity_id,
                                   bm.biro_id, bm.budget_scope, bm.funds_center_id,
                                   fc.funds_center_code, ci.commitment_item_code,
                                   ue.unit_entity, b.biro_code,
                                   hist.fund_code AS historical_fund_code
                            FROM public.budget_master bm
                            JOIN public.commitment_item ci
                              ON ci.commitment_item_id = bm.commitment_item_id
                            JOIN public.unit_entity ue
                              ON ue.entity_id = bm.entity_id
                            JOIN public.biro b
                              ON b.biro_id = bm.biro_id AND b.entity_id = bm.entity_id
                            LEFT JOIN public.funds_center fc
                              ON fc.funds_center_id = bm.funds_center_id
                            LEFT JOIN LATERAL (
                                SELECT f.fund_code
                                FROM public.budget_request old_req
                                JOIN public.fund f ON f.fund_id = old_req.mapped_fund_id
                                WHERE old_req.budget_id = bm.budget_id
                                ORDER BY old_req.request_date DESC, old_req.request_id DESC
                                LIMIT 1
                            ) hist ON TRUE
                            WHERE bm.budget_year = %s
                              AND UPPER(TRIM(bm.budget_scope)) = %s
                              AND bm.commitment_item_id = %s
                              AND (bm.entity_id IS DISTINCT FROM %s
                                   OR bm.biro_id IS DISTINCT FROM %s)
                              AND bm.budget_id <> %s
                              AND (%s <> 'FC_CI' OR bm.funds_center_id = %s)
                              AND UPPER(TRIM(ue.unit_entity)) = %s
                              AND (UPPER(TRIM(b.biro_code)) = %s
                                   OR UPPER(REGEXP_REPLACE(TRIM(b.biro_name), '[[:space:]]+', ' ', 'g')) = %s)
                            ORDER BY bm.budget_id
                        """, (
                            target_budget["budget_year"], scope,
                            target_budget["commitment_item_id"],
                            target_budget["entity_id"], target_budget["biro_id"],
                            reqs[rid]["budget_id"], scope,
                            target_budget["funds_center_id"],
                            source_entity, source_biro, source_biro
                        ))
                        candidates = cur.fetchall() if scope in ("FC_CI", "CI_ONLY") else []
                        if len(candidates) != 1:
                            msg = (
                                f"Sumber {source_entity} / Biro {source_biro} menghasilkan "
                                f"{len(candidates)} budget; harus tepat satu. "
                                "Periksa SOURCE ENTITY, nama/kode SOURCE BIRO, dan kandidat DONOR_OPTIONS."
                            )
                            for x in group:
                                x["validation_status"], x["validation_message"] = "invalid", msg
                            break
                        candidate = candidates[0]
                        # Fund pada baris donor adalah referensi, bukan kunci budget.
                        # Riwayat Fund donor dapat NULL dan tidak boleh menjadi
                        # syarat validasi donor; target (+) tetap divalidasi mappingnya.
                        if scope == "FC_CI" and line["funds_center_code"] != str(candidate["funds_center_code"] or "").strip().upper():
                            msg = "FUNDS CENTER sumber FC_CI tidak sesuai budget donor."
                        elif line["commitment_item_code"] != str(candidate["commitment_item_code"] or "").strip().upper():
                            msg = "COMMITMENT ITEM donor tidak sesuai."
                        else:
                            msg = None
                        if msg:
                            for x in group:
                                x["validation_status"], x["validation_message"] = "invalid", msg
                            break
                        selected_donor_amounts[candidate["budget_id"]] = (
                            selected_donor_amounts.get(candidate["budget_id"], Decimal("0")) + line["amount"]
                        )
                        if selected_donor_amounts[candidate["budget_id"]] > Decimal(str(candidate["available_amount"] or 0)):
                            msg = "Total realokasi dari sumber ini melebihi Available Budget donor."
                            for x in group:
                                x["validation_status"], x["validation_message"] = "invalid", msg
                            break
                        line["source_budget_id"] = candidate["budget_id"]

                    # Nominal realokasi harus tepat sama dengan kekurangan setelah
                    # available sendiri dan approval hold sendiri diprioritaskan.
                    if all(x["validation_status"] == "valid" for x in group):
                        cur.execute("""
                            SELECT current_budget, consumable_budget, available_amount
                            FROM public.budget_master WHERE budget_id = %s
                        """, (reqs[rid]["budget_id"],))
                        live_target = cur.fetchone()
                        shortage = max(Decimal("0"), Decimal(str(reqs[rid]["request_amount"])) - Decimal(str(live_target["available_amount"])))
                        hold = max(Decimal("0"), Decimal(str(live_target["current_budget"])) - Decimal(str(live_target["consumable_budget"])))
                        required = max(Decimal("0"), shortage - hold)
                        if required <= 0 or p["amount"] != required:
                            msg = f"Nominal realokasi harus sama dengan shortage setelah Hold: {required:.2f}."
                            for x in group:
                                x["validation_status"], x["validation_message"] = "invalid", msg


                # Create import batch record. Re-uploading identical bytes returns the existing preview.
                cur.execute("""
                    INSERT INTO public.approval_import_batches
                        (batch_id, uploaded_by, uploaded_filename, file_sha256,
                         import_status, total_rows, valid_rows, invalid_rows, previewed_at)
                    VALUES (%s, %s, %s, %s, 'previewed', %s, %s, %s, NOW())
                    ON CONFLICT (batch_id, file_sha256) DO UPDATE SET
                        uploaded_filename = EXCLUDED.uploaded_filename,
                        import_status = 'previewed',
                        total_rows = EXCLUDED.total_rows,
                        valid_rows = EXCLUDED.valid_rows,
                        invalid_rows = EXCLUDED.invalid_rows,
                        previewed_at = NOW()
                    RETURNING approval_import_id
                """, (
                    batch_id, session["user_id"], filename, digest, len(parsed_rows),
                    sum(x["validation_status"] == "valid" for x in parsed_rows),
                    sum(x["validation_status"] != "valid" for x in parsed_rows)
                ))
                import_id = cur.fetchone()["approval_import_id"]
                cur.execute("DELETE FROM public.approval_import_rows WHERE approval_import_id = %s", (import_id,))
                for row in parsed_rows:
                    # Orphan rows without a Request ID are shown in preview but cannot be staged
                    # because request_id is a required foreign key.
                    if row["request_id"] is None:
                        continue
                    cur.execute("""
                        INSERT INTO public.approval_import_rows
                            (approval_import_id, request_id, excel_row_number, instruction,
                             fund_code, funds_center_code, commitment_item_code, amount,
                             validation_status, validation_message, source_budget_id)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, (
                        import_id, row["request_id"], row["excel_row_number"], row["instruction"],
                        row["fund_code"] or None, row["funds_center_code"], row["commitment_item_code"],
                        row["amount"] if row["amount"] is not None else Decimal("0.01"),
                        row["validation_status"], row["validation_message"], row.get("source_budget_id")
                    ))

        return jsonify({
            "success": True, "approval_import_id": import_id, "batch_id": batch_id,
            "filename": filename, "total": len(parsed_rows),
            "valid": sum(x["validation_status"] == "valid" for x in parsed_rows),
            "invalid": sum(x["validation_status"] != "valid" for x in parsed_rows),
            "rows": [{
                **{k: (str(v) if isinstance(v, Decimal) else v) for k, v in x.items() if k not in ("source_budget_id", "donor_budget_id")},
                "request_label": f"REQ-{x['request_id']}" if x["request_id"] else "—"
            } for x in parsed_rows]
        })
    except (ValueError, KeyError, InvalidOperation):
        app.logger.exception("Format Excel Approval tidak valid")
        return jsonify({"error": "Format Excel Approval tidak valid. Periksa kembali template."}), 422
    except psycopg2.Error:
        app.logger.exception("Gagal menyimpan preview Excel Approval")
        return jsonify({"error": "Gagal menyimpan preview ke database. Periksa log aplikasi."}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/api/approval/batches/<int:batch_id>/confirm/<int:import_id>", methods=["POST"])
def api_approval_excel_confirm(batch_id, import_id):
    guard=approval_mutation_guard()
    if guard is not None: return guard
    conn=None
    try:
        conn=get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            cur.execute('''SELECT approval_import_id,import_status FROM public.approval_import_batches
                WHERE approval_import_id=%s AND batch_id=%s''',(import_id,batch_id))
            imp=cur.fetchone()
            if not imp: return jsonify({'error':'Preview import tidak ditemukan'}),404
            if imp['import_status'] not in ('previewed','partially_processed'):
                return jsonify({'error':'File sudah diproses atau tidak dapat diproses ulang'}),409
            cur.execute('''SELECT request_id,instruction,fund_code,funds_center_code,
                           commitment_item_code,amount,source_budget_id,validation_status
                           FROM public.approval_import_rows WHERE approval_import_id=%s
                           ORDER BY request_id,excel_row_number''',(import_id,))
            staged=cur.fetchall()
        conn.close();conn=None
        grouped={}
        for line in staged: grouped.setdefault(line['request_id'],[]).append(line)
        results=[]
        for rid,lines in grouped.items():
            if any(x['validation_status']!='valid' for x in lines):
                results.append({'request_id':rid,'status':'invalid',
                                'message':'Seluruh instruksi dibatalkan karena ada baris invalid.'})
                continue
            plus=[x for x in lines if x['instruction']=='+']
            minus=[x for x in lines if x['instruction']=='-']
            if len(plus)!=1:
                results.append({'request_id':rid,'status':'invalid','message':'Harus ada tepat satu baris +.'})
                continue
            per_conn=None
            try:
                allocs=[]
                for x in minus:
                    if x['source_budget_id'] is None: raise ApprovalEngineError('Donor belum tervalidasi')
                    allocs.append({'source_budget_id':int(x['source_budget_id']),
                                   'amount':x['amount'],'allocation_date':date.today(),
                                   'instruction':f'Excel Approval Import {import_id}',
                                   'fund_code':x['fund_code'],
                                   'funds_center_code':x['funds_center_code'],
                                   'commitment_item_code':x['commitment_item_code']})
                per_conn=get_db_connection()
                with per_conn:
                    with per_conn.cursor(cursor_factory=RealDictCursor) as cur:
                        result=execute_approval(cur,session['user_id'],rid,
                            'reallocate' if allocs else 'auto',
                            allocations=allocs,instruction=f'Excel Approval Import {import_id}',
                            expected_batch_id=batch_id)
                msg=result['message']
                if result['approval_decision']=='Approve':
                    msg='1 pengajuan berhasil disetujui dalam satu Batch Approval.'
                results.append({'request_id':rid,'status':'processed','message':msg})
            except (ApprovalEngineError,ValueError,psycopg2.Error) as exc:
                if per_conn: per_conn.rollback()
                if isinstance(exc,psycopg2.Error):
                    app.logger.exception('Excel confirm gagal untuk REQ-%s',rid)
                    msg='Terjadi kesalahan database saat konfirmasi.'
                else: msg=str(exc)
                results.append({'request_id':rid,'status':'invalid','message':msg})
            finally:
                if per_conn: per_conn.close()
        conn=get_db_connection()
        with conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                # Prevent replay of the same import result.
                cur.execute('''SELECT import_status FROM public.approval_import_batches
                    WHERE approval_import_id=%s AND batch_id=%s FOR UPDATE''',(import_id,batch_id))
                current=cur.fetchone()
                if not current or current['import_status'] not in ('previewed','partially_processed'):
                    raise ApprovalEngineError('Preview sudah diproses oleh proses lain')
                for result in results:
                    cur.execute('''UPDATE public.approval_import_rows
                        SET validation_status=%s,validation_message=%s
                        WHERE approval_import_id=%s AND request_id=%s''',
                        ('processed' if result['status']=='processed' else 'invalid',
                         result['message'],import_id,result['request_id']))
                processed=sum(x['status']=='processed' for x in results)
                failed=len(results)-processed
                state='completed' if failed==0 else ('partially_processed' if processed else 'failed')
                cur.execute('''UPDATE public.approval_import_batches
                    SET import_status=%s,confirmed_at=NOW(),
                    completed_at=CASE WHEN %s IN ('completed','partially_processed')
                      THEN NOW() ELSE completed_at END
                    WHERE approval_import_id=%s''',(state,state,import_id))
        return jsonify({'success':processed>0,'processed':processed,'failed':failed,'results':results})
    except (ApprovalEngineError,ValueError) as exc:
        if conn: conn.rollback()
        return jsonify({'error':str(exc)}),409
    except psycopg2.Error:
        if conn: conn.rollback()
        app.logger.exception('Konfirmasi Excel gagal')
        return jsonify({'error':'Pemrosesan gagal. Periksa log aplikasi.'}),500
    finally:
        if conn: conn.close()




def _budget_export_file(user_mode=False, request_id=None, batch_id=None):
    """
    Export template budget untuk sisi Approval.
    Kedua sheet selalu mengikuti filter request yang sama:
    - APPROVEL: realokasi/keputusan aktual, atau rancangan (+) untuk Pending.
    - USER: data pengajuan dari pengusul.
    """
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cursor:
            where = []
            params = []

            # Endpoint ini dipakai Approval. Filter user_mode tetap dipertahankan
            # agar helper kompatibel jika kelak dipakai sisi Pengusul.
            if user_mode:
                where.append("br.user_id = %s")
                params.append(session["user_id"])
            if request_id is not None:
                where.append("br.request_id = %s")
                params.append(request_id)
            if batch_id is not None:
                where.append("br.batch_id = %s")
                params.append(batch_id)

            where_sql = (" WHERE " + " AND ".join(where)) if where else ""

            cursor.execute(f"""
                SELECT
                    br.request_id,
                    br.request_date,
                    br.transaction_date,
                    br.pic,
                    br.input_profit_center,
                    br.input_gl_account,
                    br.request_amount,
                    br.request_description,
                    br.input_cost_center,
                    br.mapped_fund_id,
                    br.mapped_funds_center_id,
                    br.mapped_commitment_item_id,
                    f.fund_code,
                    fc.funds_center_code,
                    ci.commitment_item_code,
                    u.username,
                    ue.unit_entity,
                    br.request_status
                FROM public.budget_request br
                JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id = br.entity_id
                LEFT JOIN public.fund f ON f.fund_id = br.mapped_fund_id
                LEFT JOIN public.funds_center fc
                    ON fc.funds_center_id = br.mapped_funds_center_id
                LEFT JOIN public.commitment_item ci
                    ON ci.commitment_item_id = br.mapped_commitment_item_id
                {where_sql}
                ORDER BY br.request_date, br.request_id
            """, params)
            requests_data = cursor.fetchall()

            request_ids = [r["request_id"] for r in requests_data]

            allocations = []
            decisions = []
            if request_ids:
                cursor.execute("""
                    SELECT
                        ba.request_id,
                        COALESCE(br_target.transaction_date, br_target.request_date)::date
                            AS allocation_date,
                        ba.amount,
                        ba.instruction,
                        ba.allocation_type,
                        sf.fund_code AS source_fund,
                        sfc.funds_center_code AS source_fc,
                        sci.commitment_item_code AS source_ci,
                        tf.fund_code AS target_fund,
                        tfc.funds_center_code AS target_fc,
                        tci.commitment_item_code AS target_ci
                    FROM public.budget_allocation ba
                    LEFT JOIN public.budget_master sb
                        ON sb.budget_id = ba.source_budget_id
                    LEFT JOIN LATERAL (
                        SELECT br_source.mapped_fund_id
                        FROM public.budget_request br_source
                        WHERE br_source.budget_id = sb.budget_id
                          AND br_source.mapped_fund_id IS NOT NULL
                        ORDER BY br_source.request_date DESC,
                                 br_source.request_id DESC
                        LIMIT 1
                    ) source_fund_map ON TRUE
                    LEFT JOIN public.fund sf
                        ON sf.fund_id = source_fund_map.mapped_fund_id
                    LEFT JOIN public.funds_center sfc
                        ON sfc.funds_center_id = sb.funds_center_id
                    LEFT JOIN public.commitment_item sci
                        ON sci.commitment_item_id = sb.commitment_item_id
                    LEFT JOIN public.budget_master tb
                        ON tb.budget_id = ba.target_budget_id
                    LEFT JOIN public.budget_request br_target
                        ON br_target.request_id = ba.request_id
                    LEFT JOIN public.fund tf
                        ON tf.fund_id = br_target.mapped_fund_id
                    LEFT JOIN public.funds_center tfc
                        ON tfc.funds_center_id = tb.funds_center_id
                    LEFT JOIN public.commitment_item tci
                        ON tci.commitment_item_id = tb.commitment_item_id
                    WHERE ba.request_id = ANY(%s)
                    ORDER BY ba.request_id, ba.allocation_id
                """, (request_ids,))
                allocations = cursor.fetchall()

                cursor.execute("""
                    SELECT
                        ad.request_id,
                        ad.decision,
                        ad.approved_amount,
                        ad.decision_date,
                        ad.instruction,
                        f.fund_code,
                        fc.funds_center_code,
                        ci.commitment_item_code
                    FROM public.approval_decision ad
                    LEFT JOIN public.budget_request br
                        ON br.request_id = ad.request_id
                    LEFT JOIN public.budget_master bm
                        ON bm.budget_id = br.budget_id
                    LEFT JOIN public.fund f
                        ON f.fund_id = br.mapped_fund_id
                    LEFT JOIN public.funds_center fc
                        ON fc.funds_center_id = COALESCE(
                            br.mapped_funds_center_id, bm.funds_center_id
                        )
                    LEFT JOIN public.commitment_item ci
                        ON ci.commitment_item_id = COALESCE(
                            br.mapped_commitment_item_id, bm.commitment_item_id
                        )
                    WHERE ad.request_id = ANY(%s)
                    ORDER BY ad.request_id, ad.decision_date
                """, (request_ids,))
                decisions = cursor.fetchall()

            # Kandidat donor aktual berdasarkan prioritas scope pada PDF.
            # Hanya menampilkan kode bisnis, bukan budget_id internal.
            donor_options = []
            for r in requests_data:
                if str(r["request_status"] or "").lower() != "pending":
                    continue
                cursor.execute("""
                    SELECT d.budget_scope, ue.unit_entity, b.biro_code, b.biro_name,
                           fc.funds_center_code, ci.commitment_item_code,
                           d.available_amount, source_fund_ref.fund_code AS fund_reference
                    FROM public.budget_request br
                    JOIN public.budget_master target ON target.budget_id = br.budget_id
                    JOIN public.budget_master d
                      ON d.budget_year = target.budget_year
                     AND d.budget_scope = target.budget_scope
                     AND d.commitment_item_id = target.commitment_item_id
                     AND d.budget_id <> target.budget_id
                     AND (d.entity_id IS DISTINCT FROM target.entity_id
                          OR d.biro_id IS DISTINCT FROM target.biro_id)
                     AND (target.budget_scope <> 'FC_CI'
                          OR d.funds_center_id = target.funds_center_id)
                     JOIN public.unit_entity ue ON ue.entity_id = d.entity_id
                    JOIN public.biro b ON b.biro_id = d.biro_id AND b.entity_id = d.entity_id
                    JOIN public.commitment_item ci ON ci.commitment_item_id = d.commitment_item_id
                    LEFT JOIN public.funds_center fc ON fc.funds_center_id = d.funds_center_id
                    LEFT JOIN LATERAL (
                        SELECT f.fund_code FROM public.budget_request older
                        JOIN public.fund f ON f.fund_id = older.mapped_fund_id
                        WHERE older.budget_id = d.budget_id
                        ORDER BY older.request_date DESC, older.request_id DESC LIMIT 1
                    ) source_fund_ref ON TRUE
                    WHERE br.request_id = %s AND d.available_amount > 0
                    ORDER BY d.available_amount DESC, ue.unit_entity, b.biro_code
                """, (r["request_id"],))
                for row in cursor.fetchall():
                    donor_options.append((r["request_id"], row))

        wb = Workbook()
        ws_a = wb.active
        ws_a.title = "APPROVAL"
        ws_u = wb.create_sheet("USER")
        ws_map = wb.create_sheet("REQUEST_MAP")
        ws_donor = wb.create_sheet("DONOR_OPTIONS")
        ws_donor.append(["REQUEST ID", "BUDGET SCOPE", "SOURCE ENTITY", "SOURCE BIRO", "BIRO CODE", "FUNDS CENTER", "COMMITMENT ITEM", "AVAILABLE", "FUND REFERENSI"])
        for rid, candidate in donor_options:
            ws_donor.append([rid, candidate["budget_scope"], candidate["unit_entity"],
                             candidate["biro_name"], candidate["biro_code"],
                             candidate["funds_center_code"], candidate["commitment_item_code"],
                             float(candidate["available_amount"] or 0), candidate["fund_reference"]])
        ws_donor.freeze_panes = "A2"
        ws_donor.auto_filter.ref = f"A1:I{ws_donor.max_row}"
        for idx, width in enumerate([16, 18, 28, 36, 18, 22, 24, 20, 20], 1):
            ws_donor.column_dimensions[get_column_letter(idx)].width = width
        for cell in ws_donor[1]:
            cell.font = Font(color="FFFFFF", bold=True)
            cell.fill = PatternFill("solid", fgColor="ED1C24")
        for rno in range(2, ws_donor.max_row + 1):
            ws_donor.cell(rno, 1).number_format = "0"
            ws_donor.cell(rno, 8).number_format = '#,##0.00'


        # Header dan urutan kolom dipertahankan sesuai template 10 November.
        ws_a.append(["BUDGET"])
        ws_a.append([
            "DATE", "INSTRUCTION", "FUND", "FUNDS CENTER",
            "COMMITMENT ITEM", "SOURCE ENTITY", "AMOUNT", "SOURCE BIRO"
        ])
        ws_a.append([
            "(TANGGAL)", "(+/-) OPSIONAL", "(LINK COSTCENTER)",
            "(LINK COSTCENTER)", "(LINK G/L)", "(ENTITY DONOR UNTUK -)", "(NOMINAL)", "(BIRO DONOR UNTUK -)"
        ])

        ws_u.append([None, "DATABASE"])
        ws_u.append([
            "DATE", "PROFIT CENTER", "COST CENTER",
            "GL ACCOUNT", "AMOUNT", "KETERANGAN"
        ])
        ws_u.append([
            "(TANGGAL)", "(PROFIT CENTER)", "(COST CENTER)",
            "(KODE GL)", "(NOMINAL)", "(KETERANGAN PENGAJUAN)"
        ])

        # USER: satu baris untuk setiap pengajuan yang masuk dalam cakupan export.
        for r in requests_data:
            ws_u.append([
                r["transaction_date"] or r["request_date"],
                r["input_profit_center"],
                r["input_cost_center"],
                r["input_gl_account"],
                float(r["request_amount"] or 0),
                r["request_description"]
            ])

        allocations_by_request = {}
        for a in allocations:
            allocations_by_request.setdefault(a["request_id"], []).append(a)

        decisions_by_request = {}
        for d in decisions:
            decisions_by_request.setdefault(d["request_id"], []).append(d)

        # REQUEST_MAP menghubungkan setiap Request ID dengan baris APPROVAL.
        ws_map.append(["REQUEST ID", "BATCH ID", "STATUS", "APPROVAL ROW START", "APPROVAL ROW END"])

        # APPROVAL: setiap pengajuan mendapat baris sesuai keadaan pengajuannya.
        for r in requests_data:
            approval_row_start = ws_a.max_row + 1
            rid = r["request_id"]
            request_allocations = allocations_by_request.get(rid, [])
            request_decisions = decisions_by_request.get(rid, [])
            status = str(r["request_status"] or "").strip().lower()
            request_date = r["transaction_date"] or r["request_date"]

            if request_allocations:
                # Ini ekspor referensi historis, BUKAN template untuk re-upload.
                # Open Budget berasal dari Approval Hold target, BUKAN donor (-).
                # Reallocation menghasilkan baris (-) donor dan (+) target.
                opened_lines = [a for a in request_allocations
                                if a["allocation_type"] == "Open Budget"]
                donor_lines = [a for a in request_allocations
                               if a["allocation_type"] in (
                                   "Reallocation FC_CI", "Reallocation CI_Only")]
                for a in opened_lines:
                    row_idx = ws_a.max_row + 1
                    ws_a.append([
                        a["allocation_date"] or request_date, "+",
                        a["target_fund"] or r["fund_code"],
                        a["target_fc"] or r["funds_center_code"],
                        a["target_ci"] or r["commitment_item_code"],
                        None, float(a["amount"] or 0)
                    ])
                    ws_a.cell(row_idx, 7).comment = Comment(
                        "Open Budget dari Approval Hold; bukan total Approved Amount.",
                        "SILOG Budget Monitoring"
                    )
                if donor_lines:
                    total_reallocation = sum(
                        (Decimal(str(a["amount"] or 0)) for a in donor_lines),
                        Decimal("0")
                    )
                    for a in donor_lines:
                        ws_a.append([
                            a["allocation_date"] or request_date, "-",
                            a["source_fund"], a["source_fc"],
                            a["source_ci"], None, float(a["amount"] or 0)
                        ])
                    first = donor_lines[0]
                    ws_a.append([
                        first["allocation_date"] or request_date, "+",
                        first["target_fund"] or r["fund_code"],
                        first["target_fc"] or r["funds_center_code"],
                        first["target_ci"] or r["commitment_item_code"],
                        None, float(total_reallocation)
                    ])
                ws_map.append([rid, batch_id if batch_id is not None else None,
                               r["request_status"], approval_row_start, ws_a.max_row])
                continue

            # Tanpa alokasi, nilai Approved Amount bisnis = total pengajuan.
            # Jangan gunakan approved_amount mentah pada histori lama.
            if request_decisions:
                for d in request_decisions:
                    decision = str(d["decision"] or "").strip().lower()
                    if "reject" in decision:
                        continue
                    if "approve" in decision or "open budget" in decision:
                        row_idx = ws_a.max_row + 1
                        ws_a.append([
                            d["decision_date"].date() if d["decision_date"] else request_date,
                            "+",
                            d["fund_code"] or r["fund_code"],
                            d["funds_center_code"] or r["funds_center_code"],
                            d["commitment_item_code"] or r["commitment_item_code"],
                            None,
                            float(r["request_amount"] or 0)
                        ])
                ws_map.append([rid, batch_id if batch_id is not None else None, r["request_status"], approval_row_start, ws_a.max_row])
                continue

            # Pending: tampilkan rancangan penambahan (+), bukan transaksi aktual.
            if "pending" in status:
                row_idx = ws_a.max_row + 1
                ws_a.append([
                    request_date,
                    "+",
                    r["fund_code"],
                    r["funds_center_code"],
                    r["commitment_item_code"],
                    None,
                    float(r["request_amount"] or 0)
                ])
                # Beri penanda eksplisit tanpa mengubah nama/urutan kolom template.
                ws_a.cell(row=row_idx, column=2).comment = Comment(
                    "RANCANGAN PENGAJUAN PENDING — belum merupakan keputusan "
                    "Approval atau transaksi perubahan budget.",
                    "SILOG Budget Monitoring"
                )
                ws_a.cell(row=row_idx, column=7).comment = Comment(
                    "Nominal ini merupakan nominal pengajuan dari Pengusul, "
                    "bukan nominal yang sudah disetujui.",
                    "SILOG Budget Monitoring"
                )
            ws_map.append([rid, batch_id if batch_id is not None else None, r["request_status"], approval_row_start, ws_a.max_row])

        # Request ID must remain numeric; never inherit date formatting.
        for map_row in range(2, ws_map.max_row + 1):
            ws_map.cell(row=map_row, column=1).number_format = "0"
            ws_map.cell(row=map_row, column=2).number_format = "0"
            ws_map.cell(row=map_row, column=4).number_format = "0"
            ws_map.cell(row=map_row, column=5).number_format = "0"

        # Petunjuk menjelaskan format input dan relasi antar-sheet.
        ws_help = wb.create_sheet("PETUNJUK")
        instructions = [
            ["PETUNJUK PENGGUNAAN TEMPLATE APPROVAL SILOG"],
            ["1. APPROVAL", "Isi/ubah instruksi dengan tanda + untuk penambahan atau - untuk pengurangan anggaran. Satu baris mewakili satu instruksi budget."],
            ["2. Kolom DATE", "Gunakan tanggal transaksi dengan format tanggal Excel."],
            ["3. Kolom FUND / FUNDS CENTER / COMMITMENT ITEM", "Gunakan kode yang sesuai master data SILOG."],
            ["3a. Sumber realokasi", "Untuk instruksi (-), isi SOURCE ENTITY (kolom F) dan NAMA SOURCE BIRO (kolom H) dari sheet DONOR_OPTIONS. FUND donor boleh kosong bila referensinya tidak tersedia; untuk (+), FUND hasil mapping pengajuan wajib terisi."],
            ["3b. DONOR_OPTIONS", "Berisi donor sesuai Scope, CI, serta FC jika FC_CI. Salin SOURCE ENTITY + nama SOURCE BIRO. FUND REFERENSI hanya informasi historis, bukan kunci donor. Saldo diperiksa ulang saat konfirmasi."],
            ["4. Kolom AMOUNT", "Isi nominal positif. Arah transaksi ditentukan oleh INSTRUCTION (+/-)."],
            ["5. USER", "Berisi data asal pengajuan dari Pengusul sebagai referensi. Jangan mengubah data sumber."],
            ["6. REQUEST_MAP", "Menghubungkan Request ID dengan rentang baris terkait pada sheet APPROVAL. Gunakan untuk mengetahui pengajuan mana yang dirujuk."],
            ["7. Catatan", "Template ini merupakan lembar kerja referensi untuk satu batch. Upload/konfirmasi keputusan tetap mengikuti validasi SILOG."],
            ["8. Histori Alokasi", "Baris + Open Budget menunjukkan pembukaan Hold; baris -/+ Reallocation menunjukkan perpindahan dana. Total Approved Amount adalah Request Amount di sheet USER, bukan penjumlahan seluruh baris +."],
        ]
        for row in instructions:
            ws_help.append(row)
        ws_help.column_dimensions["A"].width = 34
        ws_help.column_dimensions["B"].width = 110
        ws_help.freeze_panes = "A2"
        ws_help["A1"].font = Font(bold=True, color="FFFFFF", size=14)
        ws_help["A1"].fill = PatternFill("solid", fgColor="ED1C24")
        ws_help.merge_cells("A1:B1")
        for row in ws_help.iter_rows(min_row=2):
            row[0].font = Font(bold=True, color="30394B")
            row[0].alignment = Alignment(vertical="top", wrap_text=True)
            row[1].alignment = Alignment(vertical="top", wrap_text=True)
            ws_help.row_dimensions[row[0].row].height = 34

        # Format visual mengikuti template dan tidak menambah kolom baru.
        header_fill = PatternFill("solid", fgColor="ED1C24")
        white_bold = Font(color="FFFFFF", bold=True)
        thin = Side(style="thin", color="D9DEE7")

        for ws, header_row, widths in [
            (ws_a, 2, [16, 16, 20, 22, 24, 28, 20, 18]),
            (ws_u, 2, [16, 20, 22, 20, 20, 48]),
            (ws_map, 1, [18, 14, 18, 22, 22])
        ]:
            ws.freeze_panes = f"A{header_row + 1}"
            ws.auto_filter.ref = (
                f"A{header_row}:{get_column_letter(ws.max_column)}{ws.max_row}"
            )
            for cell in ws[header_row]:
                cell.fill = header_fill
                cell.font = white_bold
                cell.alignment = Alignment(
                    horizontal="center", vertical="center"
                )
            for col, width in enumerate(widths, start=1):
                ws.column_dimensions[get_column_letter(col)].width = width
            for row in ws.iter_rows(min_row=header_row + 1):
                for cell in row:
                    cell.border = Border(bottom=thin)
                    if cell.column == 1 and ws.title != "REQUEST_MAP":
                        cell.number_format = "dd/mm/yyyy"
                    if (
                        (ws.title == "APPROVAL" and cell.column == 7)
                        or (ws.title == "USER" and cell.column == 5)
                    ):
                        cell.number_format = '#,##0.00'
            ws.row_dimensions[header_row].height = 24

        output = BytesIO()
        wb.save(output)
        output.seek(0)

        suffix = (f"_REQ_{request_id}" if request_id is not None else
                  f"_BATCH_{batch_id}" if batch_id is not None else "_SEMUA")
        role_name = "pengusul" if user_mode else "approval"
        return send_file(
            output,
            as_attachment=True,
            download_name=f"template_budget_{role_name}{suffix}.xlsx",
            mimetype=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        )
    finally:
        if conn is not None:
            conn.close()



# ============================================================
# EXPORT RIWAYAT APPROVAL - LAPORAN AUDIT (READ ONLY)
# Mengikuti filter Riwayat Approval tanpa pembatasan pagination.
# Tidak mengubah transaksi, status, atau budget_master.
# ============================================================
@app.route("/approval/export-history-audit.xlsx", methods=["GET"])
def export_approval_history_audit():
    guard = approval_api_guard()
    if guard is not None:
        return guard

    try:
        kind, status, keyword, where, params = _approval_history_filters()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    where_sql = " AND ".join(where)

    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            # Query sama dengan API /api/approval/history untuk memastikan
            # filter dan urutan ekspor cocok dengan tabel pada website.
            cur.execute(f"""
                SELECT br.request_id, br.batch_id,
                       ('BXL-' || LPAD(bb.batch_id::text, GREATEST(6, LENGTH(bb.batch_id::text)), '0')) AS batch_code,
                       bb.batch_code AS batch_code_original,
                       bb.uploaded_filename, br.request_date, br.pic,
                       br.request_amount, br.request_description,
                       br.request_status, br.budget_status,
                       br.budget_id, br.budget_scope,
                       u.username AS requester_username,
                       ue.unit_entity,
                       COALESCE(budget_biro.biro_name, b.biro_name) AS biro_name,
                       ci.commitment_item_code, ci.commitment_item_name,
                       latest_decision.decision AS approval_decision,
                       latest_decision.decision_date,
                       latest_decision.instruction AS approval_instruction,
                       latest_decision.approved_amount,
                       approver.username AS approval_username
                FROM public.budget_request br
                JOIN public.users u ON u.user_id = br.user_id
                LEFT JOIN public.budget_request_batch bb ON bb.batch_id = br.batch_id
                LEFT JOIN public.unit_entity ue ON ue.entity_id = br.entity_id
                LEFT JOIN public.biro b ON b.biro_id = u.biro_id AND b.entity_id = br.entity_id
                LEFT JOIN public.budget_master audit_bm ON audit_bm.budget_id = br.budget_id
                LEFT JOIN public.biro budget_biro ON budget_biro.biro_id = audit_bm.biro_id
                    AND budget_biro.entity_id = audit_bm.entity_id AND audit_bm.entity_id = br.entity_id
                LEFT JOIN public.commitment_item ci ON ci.commitment_item_id = br.mapped_commitment_item_id
                LEFT JOIN LATERAL (
                    SELECT ad.decision, ad.decision_date, ad.instruction,
                           ad.approved_amount, ad.approval_user_id
                    FROM public.approval_decision ad
                    WHERE ad.request_id = br.request_id
                    ORDER BY ad.decision_date DESC, ad.approval_id DESC
                    LIMIT 1
                ) latest_decision ON TRUE
                LEFT JOIN public.users approver ON approver.user_id = latest_decision.approval_user_id
                WHERE {where_sql}
                ORDER BY COALESCE(latest_decision.decision_date, br.request_date) DESC,
                         br.request_id DESC
            """, params)
            rows = cur.fetchall()
            ids = [int(row["request_id"]) for row in rows]
            allocations = []
            mutations = []
            if ids:
                cur.execute("""
                    SELECT ba.allocation_id, ba.request_id, ba.allocation_type,
                           ba.source_budget_id, ba.target_budget_id,
                           ba.amount, ba.instruction, maker.username AS approved_by,
                           src_ue.unit_entity AS source_entity, src_b.biro_name AS source_biro,
                           dst_ue.unit_entity AS target_entity, dst_b.biro_name AS target_biro
                    FROM public.budget_allocation ba
                    LEFT JOIN public.users maker ON maker.user_id = ba.approved_by
                    LEFT JOIN public.budget_master src ON src.budget_id = ba.source_budget_id
                    LEFT JOIN public.unit_entity src_ue ON src_ue.entity_id = src.entity_id
                    LEFT JOIN public.biro src_b ON src_b.biro_id = src.biro_id AND src_b.entity_id = src.entity_id
                    LEFT JOIN public.budget_master dst ON dst.budget_id = ba.target_budget_id
                    LEFT JOIN public.unit_entity dst_ue ON dst_ue.entity_id = dst.entity_id
                    LEFT JOIN public.biro dst_b ON dst_b.biro_id = dst.biro_id AND dst_b.entity_id = dst.entity_id
                    WHERE ba.request_id = ANY(%s)
                    ORDER BY ba.request_id, ba.allocation_id
                """, (ids,))
                allocations = cur.fetchall()
                cur.execute("""
                    SELECT bh.history_id, bh.request_id, bh.transaction_date,
                           bh.budget_id, bh.action, bh.field_name,
                           bh.previous_value, bh.updated_value, bh.amount,
                           actor.username AS created_by
                    FROM public.budget_history bh
                    LEFT JOIN public.users actor ON actor.user_id = bh.created_by
                    WHERE bh.request_id = ANY(%s)
                    ORDER BY bh.transaction_date, bh.history_id
                """, (ids,))
                mutations = cur.fetchall()

        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        from zoneinfo import ZoneInfo
        from datetime import timezone

        jakarta = ZoneInfo("Asia/Jakarta")
        def local_dt(value):
            if value is None:
                return None
            if isinstance(value, datetime):
                if value.tzinfo is None:
                    value = value.replace(tzinfo=timezone.utc)
                return value.astimezone(jakarta).replace(tzinfo=None)
            return value

        # Supaya nilai yang diawali = + - @ tidak ditafsir Excel sebagai formula.
        def safe_cell(value):
            if value is None:
                return None
            if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")):
                return "'" + value
            return value

        wb = Workbook()
        ws_history = wb.active
        ws_history.title = "Riwayat Approval"
        ws_allocation = wb.create_sheet("Detail Alokasi")
        ws_mutation = wb.create_sheet("Mutasi Budget")

        def render_sheet(ws, title, headers, records, widths, money_cols=(), date_cols=()):
            ncol = len(headers)
            ws.sheet_view.showGridLines = False
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
            c = ws.cell(1, 1, title)
            c.font = Font(name="Aptos", size=15, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="B51228")
            c.alignment = Alignment(vertical="center")
            ws.row_dimensions[1].height = 33
            ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
            ws.cell(2, 1, f"Jenis: {kind} | Status: {status} | Pencarian: {keyword or 'Semua'} | Ekspor: {datetime.now(jakarta):%d/%m/%Y %H:%M} WIB")
            ws.cell(2, 1).font = Font(size=10, italic=True, color="566273")
            ws.row_dimensions[2].height = 26
            for j, name in enumerate(headers, 1):
                cell = ws.cell(4, j, name)
                cell.fill = PatternFill("solid", fgColor="263345")
                cell.font = Font(color="FFFFFF", bold=True, size=10)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[4].height = 30
            for i, record in enumerate(records, 5):
                for j, value in enumerate(record, 1):
                    cell = ws.cell(i, j, safe_cell(value))
                    cell.font = Font(name="Aptos", size=10, color="243043")
                    cell.alignment = Alignment(vertical="center", wrap_text=False)
                    if i % 2 == 0:
                        cell.fill = PatternFill("solid", fgColor="F2F5F8")
                    if j in money_cols and value is not None:
                        cell.number_format = '"Rp" #,##0.00;[Red]("Rp" #,##0.00)'
                    if j in date_cols and value is not None:
                        cell.number_format = "dd/mm/yyyy hh:mm"
            for j, width in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(j)].width = width
            ws.freeze_panes = "A5"
            last_row = max(5, 4 + len(records))
            ws.auto_filter.ref = f"A4:{get_column_letter(ncol)}{last_row}"
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.print_options.horizontalCentered = True
            ws.sheet_properties.outlinePr.summaryBelow = True
            ws.sheet_view.zoomScale = 90

        render_sheet(ws_history, "LAPORAN RIWAYAT APPROVAL — SILOG", [
            "Request ID", "Tanggal Pengajuan (WIB)", "Tanggal Keputusan (WIB)",
            "Jenis Pengajuan", "Kode Batch", "Nama File Excel", "Pengusul",
            "Unit Entity", "Biro", "Commitment Item", "Nama Commitment Item",
            "Budget ID", "Budget Scope", "Nominal Pengajuan (Rp)",
            "Nominal Disetujui (Rp)", "Keputusan", "Status", "Approver", "Instruksi / Catatan"
        ], [(
            f"REQ-{r['request_id']}", local_dt(r['request_date']), local_dt(r['decision_date']),
            "Excel" if r['batch_id'] is not None else "Satuan", r['batch_code'], r['uploaded_filename'],
            r['requester_username'], r['unit_entity'], r['biro_name'],
            r['commitment_item_code'], r['commitment_item_name'], r['budget_id'], r['budget_scope'],
            r['request_amount'], (r['request_amount'] if r['request_status'] == 'Approved' else Decimal('0')), r['approval_decision'],
            r['request_status'], r['approval_username'], r['approval_instruction']
        ) for r in rows], [16,23,24,17,27,30,20,25,23,20,31,14,15,23,23,26,15,20,44],
        money_cols=(14,15), date_cols=(2,3))

        render_sheet(ws_allocation, "DETAIL ALOKASI — SILOG", [
            "Request ID", "Allocation ID", "Jenis Alokasi", "Budget Donor ID", "Entity Donor",
            "Biro Donor", "Budget Tujuan ID", "Entity Tujuan", "Biro Tujuan",
            "Nominal (Rp)", "Disetujui Oleh", "Catatan Alokasi"
        ], [(
            f"REQ-{r['request_id']}", r['allocation_id'], r['allocation_type'],
            r['source_budget_id'], r['source_entity'], r['source_biro'],
            r['target_budget_id'], r['target_entity'], r['target_biro'],
            r['amount'], r['approved_by'], r['instruction']
        ) for r in allocations], [16,17,25,20,27,24,21,27,24,23,21,45], money_cols=(10,))

        render_sheet(ws_mutation, "MUTASI BUDGET — SILOG", [
            "Request ID", "History ID", "Tanggal Mutasi (WIB)", "Budget ID", "Action",
            "Field", "Nilai Sebelum (Rp)", "Nilai Sesudah (Rp)",
            "Nominal Mutasi (Rp)", "Diproses Oleh"
        ], [(
            f"REQ-{r['request_id']}", r['history_id'], local_dt(r['transaction_date']),
            r['budget_id'], r['action'], r['field_name'], r['previous_value'],
            r['updated_value'], r['amount'], r['created_by']
        ) for r in mutations], [16,16,24,17,23,25,23,23,24,23],
        money_cols=(7,8,9), date_cols=(3,))

        # Ringkasan finansial per Request ID tanpa penggandaan field history.
        # Perubahan dihitung hanya dari field yang menjadi tolok ukur nominal:
        # consumable_budget untuk Open; current_budget untuk Reallocation In;
        # consumed_budget untuk Consume. Donor dicatat terpisah dari target.
        ws_summary = wb.create_sheet("Ringkasan Finansial", 1)
        by_request = {}
        for entry in mutations:
            rid = int(entry['request_id'])
            item = by_request.setdefault(rid, {
                'opened': Decimal('0'), 'reallocation_in': Decimal('0'),
                'reallocation_out': Decimal('0'), 'consumed': Decimal('0')
            })
            delta = Decimal(str(entry['updated_value'] or 0)) - Decimal(str(entry['previous_value'] or 0))
            if entry['action'] == 'Open Budget' and entry['field_name'] == 'consumable_budget':
                item['opened'] += delta
            elif entry['action'] == 'Reallocation In' and entry['field_name'] == 'current_budget':
                item['reallocation_in'] += delta
            elif entry['action'] == 'Reallocation Out' and entry['field_name'] == 'current_budget':
                item['reallocation_out'] -= delta
            elif entry['action'] == 'Consume Budget' and entry['field_name'] == 'consumed_budget':
                item['consumed'] += delta
        summary_rows = []
        for r in rows:
            rid = int(r['request_id'])
            item = by_request.get(rid, {})
            opened = item.get('opened', Decimal('0'))
            incoming = item.get('reallocation_in', Decimal('0'))
            outgoing = item.get('reallocation_out', Decimal('0'))
            consumed = item.get('consumed', Decimal('0'))
            approved = Decimal(str(r['request_amount'])) if r['request_status'] == 'Approved' else Decimal('0')
            summary_rows.append((
                f"REQ-{rid}", local_dt(r['decision_date']), r['budget_scope'],
                r['unit_entity'], r['biro_name'], r['budget_id'],
                r['request_amount'], approved, r['approval_decision'],
                opened, incoming, outgoing, consumed,
                'OK' if r['request_status'] == 'Approved'
                    and consumed == approved and incoming == outgoing else
                ('DITOLAK' if r['request_status'] == 'Rejected' else 'PERIKSA'),
                'Perhitungan dari histori field spesifik; bukan penjumlahan semua mutasi'
            ))
        render_sheet(ws_summary, "RINGKASAN FINANSIAL PER REQUEST — SILOG", [
            "Request ID", "Tanggal Keputusan (WIB)", "Budget Scope",
            "Unit Entity", "Biro", "Budget ID", "Nominal Pengajuan (Rp)",
            "Nominal Disetujui (Rp)", "Keputusan", "Open Budget (Rp)",
            "Reallocation In (Rp)", "Reallocation Out (Rp)",
            "Consume Budget (Rp)", "Rekonsiliasi", "Catatan Metode"
        ], summary_rows, [16,24,15,25,33,14,23,23,28,21,23,23,23,17,67],
            money_cols=(7,8,10,11,12,13), date_cols=(2,))

        output = BytesIO()
        wb.save(output)
        output.seek(0)
        return send_file(output, as_attachment=True,
                         download_name=f"SILOG_Riwayat_Approval_{datetime.now(jakarta):%Y%m%d_%H%M}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except psycopg2.Error:
        app.logger.exception("Gagal mengekspor audit riwayat Approval")
        return jsonify({"error": "Laporan Riwayat Approval gagal dibuat"}), 500
    finally:
        if conn is not None:
            conn.close()




# ============================================================
# EXPORT RIWAYAT APPROVAL TERPADU - USER + APPROVAL (READ ONLY)
# Seluruh hasil filter, tanpa pagination. Bukan template impor.
# ============================================================
def _history_export_text(value):
    if value is None:
        return None
    value = str(value).strip()
    return None if value.lower() in ('', 'null', 'undefined', '—') else value


def _history_export_mapping(row, allocation=None):
    """Follow the preview's mapping precedence, preserving unknown donor values."""
    import re
    target = tuple(_history_export_text(row.get(key)) for key in
                   ('fund_code', 'funds_center_code', 'commitment_item_code'))
    if allocation is None:
        return target
    note = str(allocation.get('instruction') or '')

    def snapshot(label):
        match = re.search(
            r'(?:^|\|\s*)' + label
            + r' mapping:\s*Fund=([^;|]*);\s*Funds Center=([^;|]*);\s*Commitment Item=([^|]*)',
            note, re.I)
        return tuple(_history_export_text(x) for x in match.groups()) if match else None

    source_snapshot = snapshot('Source')
    source = source_snapshot or tuple(_history_export_text(allocation.get(key)) for key in
                                     ('source_fund', 'source_fc', 'source_ci'))
    fund_reference = not source[0] and bool(_history_export_text(allocation.get('source_fund')))
    if fund_reference:
        source = (_history_export_text(allocation['source_fund']), source[1], source[2])
    target = snapshot('Target') or target
    target = (target[0], target[1] or _history_export_text(allocation.get('target_fc')),
              target[2] or _history_export_text(allocation.get('target_ci')))
    m = re.match(r'^Tanggal realokasi:\s*(\d{4}-\d{2}-\d{2})\b', note, re.I)
    try:
        activity_date = date.fromisoformat(m.group(1)) if m else None
    except ValueError:
        activity_date = None
    source_note = []
    if not source_snapshot:
        source_note.append('Mapping donor mengacu pada master/referensi yang tersedia.')
    if (not source_snapshot or not source_snapshot[0]) and source[0]:
        if allocation.get('source_fund_basis') == 'historical_unique_reference':
            source_note.append('Fund donor: referensi historis unik, bukan snapshot transaksi.')
        elif allocation.get('source_fund_basis') == 'confirmed_request_import':
            source_note.append('Fund donor: impor yang telah diproses.')
    if not all(source):
        source_note.append('Mapping kosong: tidak tersedia atau tidak berlaku pada scope.')
    return source, target, activity_date, ' '.join(source_note)


def _history_export_amount(value):
    """Do not equate missing/invalid historical values with zero."""
    try:
        amount = Decimal(str(value))
        return amount if amount.is_finite() and amount >= 0 else None
    except (InvalidOperation, ValueError, TypeError):
        return None


def _history_export_date(value, with_time=False):
    # Match the timestamp displayed by the current preview (stored wall time).
    # Remove tzinfo only because Excel cannot store timezone-aware datetimes.
    if isinstance(value, datetime):
        return value.replace(tzinfo=None) if with_time else value.date()
    return value if isinstance(value, date) else None


def _build_approval_history_workbook(records, allocations, filter_caption='Semua riwayat'):
    """Generate an XLSX from actual requests, latest decisions and allocations."""
    wb = Workbook()
    ws_user = wb.active
    ws_user.title = 'USER'
    ws_approval = wb.create_sheet('APPROVAL')
    user_headers = ['No.', 'Kode Pengajuan', 'Kode Batch', 'Tanggal', 'Pengusul',
                    'Unit Entity', 'Biro', 'Profit Center', 'Cost Center',
                    'CoA / GL Account', 'Nominal Pengajuan', 'Keterangan']
    approval_headers = ['Kode Pengajuan', 'Kode Batch', 'Tanggal Aktivitas',
                        'Approver', 'Keputusan Approval', 'Aktivitas', 'Instruction',
                        'Unit Entity', 'Biro', 'Fund', 'Funds Center',
                        'Commitment Item', 'Nominal', 'Tanggal Keputusan', 'Catatan']
    user_rows, approval_rows = [], []
    for i, rec in enumerate(records, 1):
        rid = rec['request_id']
        req_code = f'REQ-{int(rid):06d}'
        batch_code = rec.get('batch_code')
        if not batch_code and rec.get('batch_id') is not None:
            batch_code = f"BXL-{int(rec['batch_id']):06d}"
        req_amount = _history_export_amount(rec.get('request_amount'))
        user_rows.append([
            i, req_code, batch_code,
            _history_export_date(rec.get('transaction_date')) or _history_export_date(rec.get('request_date')),
            rec.get('requester_username'), rec.get('unit_entity'),
            rec.get('biro_name'), rec.get('input_profit_center'), rec.get('input_cost_center'),
            rec.get('input_gl_account'), req_amount, rec.get('request_description')
        ])
        decision = rec.get('approval_decision')
        status = rec.get('request_status')
        decision_label = 'Approve with Open Budget' if decision == 'Open Budget' else decision
        decision_time = _history_export_date(rec.get('decision_date'), True)
        decision_day = _history_export_date(rec.get('decision_date'))
        mapping = _history_export_mapping(rec)
        entity, biro = rec.get('unit_entity'), rec.get('biro_name')

        def emit(activity, sign=None, amount=None, mapped=mapping, activity_date=decision_day,
                 unit=entity, bureau=biro, actor=rec.get('approval_username'), note=None):
            approval_rows.append([
                req_code, batch_code, activity_date,
                actor, decision_label,
                activity, sign, unit, bureau, *mapped, amount, decision_time, note
            ])

        if status == 'Rejected':
            emit('Pengajuan Ditolak', amount=Decimal('0'), note=rec.get('approval_instruction'))
            continue
        if status != 'Approved':
            continue
        valid_decision = decision in ('Approve', 'Open Budget', 'Approve with Reallocation')
        # Same business meaning as the website: accepted request is approved in full.
        # Old approved_amount values may express only the amount opened.
        total_note = rec.get('approval_instruction') or ''
        if not valid_decision:
            total_note = ('Keputusan historis tidak tersedia/tidak konsisten. ' + total_note).strip()
        emit('Total Pengajuan Disetujui', amount=req_amount, note=total_note or None)

        lines = allocations.get(rid, [])
        open_lines = [x for x in lines if x.get('allocation_type') == 'Open Budget']
        donor_lines = [x for x in lines if str(x.get('allocation_type') or '').startswith('Reallocation ')]
        def sum_lines(items):
            amounts = [_history_export_amount(x.get('amount')) for x in items]
            return None if any(v is None for v in amounts) else sum(amounts, Decimal('0'))

        if decision in ('Open Budget', 'Approve with Reallocation') or lines:
            opened = sum_lines(open_lines) if open_lines or (decision == 'Approve with Reallocation' and donor_lines) else None
            moved = sum_lines(donor_lines) if donor_lines else (None if decision == 'Approve with Reallocation' else Decimal('0'))
            remainder = req_amount - opened - moved if None not in (req_amount, opened, moved) else None
            if remainder is not None and remainder < 0:
                remainder = None
            emit('Available Budget Awal', amount=remainder,
                 note='Porsi pengajuan yang dipenuhi budget awal (total disetujui dikurangi Open Budget dan realokasi masuk).'
                 if remainder is not None else 'Catatan pemenuhan tidak lengkap/tidak konsisten; nilai tidak dapat dipastikan.')
            if open_lines:
                for line in open_lines:
                    _, target, _, _ = _history_export_mapping(rec, line)
                    emit('Open Budget', '+', _history_export_amount(line.get('amount')), target,
                         unit=line.get('target_unit_entity') or entity, bureau=line.get('target_biro') or biro,
                         actor=line.get('allocation_username'), note=line.get('instruction'))
            elif decision in ('Open Budget', 'Approve with Reallocation'):
                emit('Open Budget', '+', opened,
                     note='Tidak ada Open Budget pada catatan realokasi.' if opened == 0
                     else 'Catatan Open Budget tidak tersedia.')
            if decision == 'Approve with Reallocation' and not donor_lines:
                emit('Realokasi Masuk', '+', None, note='Rincian realokasi tidak tersedia.')
            for j, line in enumerate(donor_lines, 1):
                source, target, activity_day, source_note = _history_export_mapping(rec, line)
                amount = _history_export_amount(line.get('amount'))
                actor = line.get('allocation_username')
                # Only pairs, no additional aggregate realokasi row (avoid double counting).
                emit(f'Realokasi Keluar (Donor {j})', '-', amount, source,
                     activity_day or decision_day, line.get('source_unit_entity'),
                     line.get('source_biro'), actor, source_note or None)
                emit(f'Realokasi Masuk (Target {j})', '+', amount, target,
                     activity_day or decision_day,
                     line.get('target_unit_entity') or entity, line.get('target_biro') or biro,
                     actor, 'Target pasangan donor yang sama.' +
                     (' Mapping kosong: tidak tersedia atau tidak berlaku pada scope.' if not all(target) else ''))

    def render(ws, title, headers, rows, widths, money_col, date_cols, note,
               code_cols=(), wrap_cols=()):
        from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
        from openpyxl.utils import get_column_letter
        def set_cell(r, c, value):
            cell = ws.cell(r, c, value)
            # All strings (including + and -, codes, descriptions) are literal cells.
            if isinstance(value, str):
                cell.data_type = 's'
            return cell
        last = get_column_letter(len(headers))
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 85
        for r, value in [(1, title), (2, filter_caption), (3, note)]:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
            cell = set_cell(r, 1, value)
            cell.font = Font(name='Calibri', size=15 if r == 1 else 10, bold=r == 1, color='263445')
            cell.alignment = Alignment(horizontal='center' if r == 1 else 'left', vertical='center', wrap_text=True)
            if r == 1:
                cell.fill = PatternFill('solid', fgColor='A9D18E')
            ws.row_dimensions[r].height = (32 if r == 1 else 28)
        for j, label in enumerate(headers, 1):
            c = set_cell(4, j, label)
            c.font = Font(name='Calibri', bold=True, size=11, color='263445')
            c.fill = PatternFill('solid', fgColor='DCEBD8')
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.row_dimensions[4].height = 31
        thin = Side(style='hair', color='DDE4DD')
        for r, values in enumerate(rows, 5):
            for j, value in enumerate(values, 1):
                if value is not None and j in code_cols:
                    value = str(value)
                c = set_cell(r, j, value)
                color = '263445'
                bold = False
                if ws.title == 'APPROVAL':
                    if j in (7, money_col):
                        color = '08783C' if values[6] == '+' else 'C8102E' if values[6] == '-' else color
                    bold = values[5] == 'Total Pengajuan Disetujui' or j in (7, money_col)
                c.font = Font(name='Calibri', size=11, color=color, bold=bold)
                c.border = Border(bottom=thin)
                if r % 2 == 0:
                    c.fill = PatternFill('solid', fgColor='F5F8F5')
                c.alignment = Alignment(horizontal='right' if j == money_col else 'center' if j in date_cols or j in code_cols else 'left',
                                        vertical='center', wrap_text=j in wrap_cols)
                if j == money_col:
                    c.number_format = '#,##0.00' if value is not None and value != value.to_integral_value() else '#,##0'
                elif j in date_cols:
                    c.number_format = 'dd/mm/yyyy hh:mm:ss' if (ws.title == 'APPROVAL' and j == 14) else 'dd/mm/yyyy'
                elif j in code_cols:
                    c.number_format = '@'
            ws.row_dimensions[r].height = 42 if any(len(str(values[j-1] or '')) > widths[j-1] for j in wrap_cols) else 22
        for j, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = width
        ws.freeze_panes = 'C5'
        ws.auto_filter.ref = f'A4:{last}{max(4, ws.max_row)}'
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = '1:4'

    render(ws_user, 'DATA PENGAJUAN USER — SILOG', user_headers, user_rows,
           [7,18,18,15,34,28,34,19,19,20,24,65], 11, (4,),
           'Satu baris per Request ID. Nominal Pengajuan adalah nilai input tersimpan.',
           code_cols=(2,3,8,9,10), wrap_cols=(5,6,7,12))
    render(ws_approval, 'DATA RIWAYAT APPROVAL — SILOG', approval_headers, approval_rows,
           [18,18,16,25,30,34,14,28,34,17,19,22,24,25,75], 13, (3,14),
           'Untuk total disetujui, filter Aktivitas = Total Pengajuan Disetujui. Untuk pemenuhan, jumlahkan Available Budget Awal, Open Budget dan Realokasi Masuk per request; jangan jumlahkan semua baris. Nilai kosong = tidak tersedia.',
           code_cols=(1,2,7,10,11,12), wrap_cols=(4,5,6,8,9,15))
    ws_approval['M4'].comment = Comment(
        'Nominal adalah nilai positif. Instruction menentukan arah (+/-). '
        'Baris total bukan tambahan budget; realokasi keluar dan masuk adalah satu pasangan.',
        'SILOG')
    ws_approval['N4'].comment = Comment('Tanggal dan waktu keputusan tersimpan, mengikuti tampilan Riwayat Approval.', 'SILOG')
    return wb


@app.route("/approval/export-history.xlsx", methods=["GET"])
@app.route("/approval/export-history-format.xlsx", methods=["GET"])
def export_approval_history_format():
    guard = approval_api_guard()
    if guard is not None:
        return guard
    try:
        kind, status, keyword, where, params = _approval_history_filters()
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    conn = None
    try:
        conn = get_db_connection()
        # Single consistent read snapshot for requests and allocations.
        conn.set_session(readonly=True, isolation_level='REPEATABLE READ', autocommit=False)
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            base = _approval_history_base(where)
            cur.execute(f"""
                WITH filtered AS ({base}),
                groups AS (
                    SELECT group_key, MAX(COALESCE(decision_date,request_date)) AS group_date,
                           MAX(request_id) AS group_order
                    FROM filtered GROUP BY group_key
                )
                SELECT fr.* FROM filtered fr JOIN groups sg ON sg.group_key=fr.group_key
                ORDER BY sg.group_date DESC NULLS LAST, sg.group_order DESC,
                         fr.decision_date DESC NULLS LAST, fr.request_id DESC
            """, params)
            records = cur.fetchall()
            allocations = _approval_history_allocations(cur, [int(r['request_id']) for r in records])
        from zoneinfo import ZoneInfo
        now = datetime.now(ZoneInfo('Asia/Jakarta'))
        caption = (f"Jenis: {kind} | Status: {status} | Keputusan: {request.args.get('decision', 'ALL')} | "
                   f"Periode: {request.args.get('from') or 'Semua'} s.d. {request.args.get('to') or 'Semua'} | "
                   f"Pencarian: {keyword or 'Semua'} | {len(records)} pengajuan | Ekspor: {now:%d/%m/%Y %H:%M} WIB")
        wb = _build_approval_history_workbook(records, allocations, caption)
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        return send_file(output, as_attachment=True,
                         download_name=f'SILOG_Riwayat_Approval_{now:%Y%m%d_%H%M}.xlsx',
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    except psycopg2.Error:
        app.logger.exception('Gagal mengekspor riwayat Approval terpadu')
        return jsonify({'error': 'Laporan Riwayat Approval gagal dibuat'}), 500
    finally:
        if conn is not None:
            conn.close()


@app.route("/approval/export-budget.xlsx")
def export_budget_approval_all():
    guard = approval_api_guard()
    if guard is not None:
        return guard
    return _budget_export_file(user_mode=False)


@app.route("/approval/export-budget/<int:request_id>.xlsx")
def export_budget_approval_one(request_id):
    guard = approval_api_guard()
    if guard is not None:
        return guard
    return _budget_export_file(user_mode=False, request_id=request_id)


@app.route("/approval/export-budget/batch/<int:batch_id>.xlsx")
def export_budget_approval_batch(batch_id):
    """Unduh workbook Approval untuk seluruh pengajuan dalam satu batch Excel."""
    guard = approval_api_guard()
    if guard is not None:
        return guard
    return _budget_export_file(user_mode=False, batch_id=batch_id)

# Refresh Data Budget — daily NRM; snapshot and trend remain Coming Soon.
# Local development: previews expire and are held server-side (not in cookies).
_REFRESH_PREVIEWS = {}
_REFRESH_LOCK = threading.Lock()
_REFRESH_TTL = 15 * 60

def _refresh_preview_store(owner, entry=None, token=None, invalidate=False):
    now = time.monotonic()
    with _REFRESH_LOCK:
        for k in list(_REFRESH_PREVIEWS):
            if _REFRESH_PREVIEWS[k]["expires"] <= now:
                _REFRESH_PREVIEWS.pop(k, None)
        if invalidate or entry is not None:
            for k in list(_REFRESH_PREVIEWS):
                if _REFRESH_PREVIEWS[k]["owner"] == owner:
                    _REFRESH_PREVIEWS.pop(k, None)
            if invalidate:
                return None
            if len(_REFRESH_PREVIEWS) >= 4:
                raise nrm_refresh.RefreshError("Terlalu banyak preview aktif. Coba beberapa menit lagi.")
            token = secrets.token_urlsafe(32)
            _REFRESH_PREVIEWS[token] = dict(entry, owner=owner, expires=now+_REFRESH_TTL)
            return token
        item = _REFRESH_PREVIEWS.get(token)
        if item is None or item["owner"] != owner:
            raise nrm_refresh.RefreshError("Preview sudah kedaluwarsa atau tidak ditemukan. Proses ulang file.")
        return _REFRESH_PREVIEWS.pop(token)

@app.route("/refresh-budget", methods=["GET", "POST"])
def refresh_budget():
    guard = approval_page_guard()
    if guard is not None:
        return guard
    if "refresh_csrf" not in session:
        session["refresh_csrf"] = secrets.token_urlsafe(32)
    tab = request.args.get("tab","daily")
    if tab not in ("daily","snapshot","trend"):
        tab = "daily"
    preview, token, error = None, None, None
    year = request.args.get("year", type=int)
    cutoff_value = ""
    filename = ""
    if request.method == "POST":
        tab = "daily"
        if request.content_length is not None and request.content_length > nrm_refresh.MAX_UPLOAD + 1024*1024:
            flash("File terlalu besar. Maksimum 20 MB.", "danger")
            return redirect(url_for("refresh_budget"))
        if not hmac.compare_digest(str(request.form.get("csrf","")), session["refresh_csrf"]):
            return "Permintaan tidak valid.", 400
        owner = (str(session["user_id"]),session["refresh_csrf"])
        action = request.form.get("action")
        conn = None
        committed = False
        commit_started = False
        try:
            if action == "preview":
                # A new preview invalidates any older confirmation, even on validation failure.
                _refresh_preview_store(owner,invalidate=True)
                year = request.form.get("year",type=int)
                if year is None:
                    raise nrm_refresh.RefreshError("Pilih tahun anggaran.")
                cutoff_value = request.form.get("cutoff","")
                cutoff = nrm_refresh.parse_cutoff(cutoff_value,year)
                uploaded = request.files.get("file")
                if not uploaded or not uploaded.filename.lower().endswith(".xlsx"):
                    raise nrm_refresh.RefreshError("Pilih file .xlsx mentah SAP.")
                filename = uploaded.filename.rsplit("/",1)[-1].rsplit(chr(92),1)[-1][:200]
                blob = uploaded.stream.read(nrm_refresh.MAX_UPLOAD+1)
                conn = get_db_connection()
                conn.set_session(isolation_level="REPEATABLE READ", readonly=True, autocommit=False)
                preview = integrated.prepare(conn,blob,year,cutoff)
                conn.rollback()  # End the read transaction before storing preview.
                if preview["ready"]:
                    token = _refresh_preview_store(owner,dict(blob=blob,year=year,cutoff=cutoff,
                        fingerprint=preview["fingerprint"],filename=filename))
            elif action == "confirm":
                if request.form.get("ack") != "yes":
                    raise nrm_refresh.RefreshError("Konfirmasi bahwa data SAP terbaru, approval sebelumnya tercermin, dan posisi yang dikecualikan tetap menggunakan data lama.")
                item = _refresh_preview_store(owner,token=request.form.get("preview_token"))
                year = item["year"]
                previous = session.get("refresh_last",{})
                if previous.get("year")==year and previous.get("cutoff","")>item["cutoff"].isoformat():
                    raise nrm_refresh.RefreshError("Cut-off lebih lama dari refresh pada sesi ini.")
                conn = get_db_connection()
                # A fresh transaction owns every write; disable autocommit if configured.
                conn.set_session(isolation_level="READ COMMITTED", readonly=False, autocommit=False)
                with conn:
                    result = integrated.apply(conn,item["blob"],year,item["cutoff"],item["fingerprint"])
                    commit_started = True
                committed = True
                updated = result["budget_updated"]
                inserted = result["budget_inserted"]
                master_added = {k:v for k,v in result["master_added"].items() if isinstance(v,dict)}
                targets = sum(v["targets"] for v in master_added.values())
                mappings = sum(v["mappings"] for v in master_added.values())
                remapped = sum(v.get("updated",0) for v in master_added.values())
                removed = sum(v.get("deleted",0) for v in master_added.values())
                ci_names = result["master_added"].get("ci_names",0)
                simpan_waktu_refresh(datetime.now(nrm_refresh.JAKARTA))
                session["refresh_last"] = dict(year=year,cutoff=item["cutoff"].isoformat(),
                    at=datetime.now(nrm_refresh.JAKARTA).strftime("%d/%m/%Y %H:%M WIB"),
                    updated=updated,inserted=inserted,targets=targets,mappings=mappings,
                    remapped=remapped,removed=removed,ci_names=ci_names)
                app.logger.info("Integrated refresh user=%s year=%s result=%s", owner[0],year,result)
                flash(f"Refresh berhasil. {targets} master baru, {mappings} mapping baru, {remapped} mapping diubah, {removed} mapping dihapus, {ci_names} nama CI diisi, {updated} posisi diperbarui, {inserted} posisi ditambahkan. Data yang dikecualikan tetap tidak diproses.", "success")
                return redirect(url_for("refresh_budget",year=year))
            else:
                raise nrm_refresh.RefreshError("Aksi refresh tidak dikenal.")
        except (nrm_refresh.RefreshError, MasterError) as exc:
            error = str(exc)
        except psycopg2.errors.LockNotAvailable:
            app.logger.exception("Refresh budget gagal memperoleh lock.")
            error = "Database sedang digunakan transaksi lain. Proses ulang preview setelah transaksi tersebut selesai."
        except psycopg2.errors.QueryCanceled:
            app.logger.exception("Refresh budget dibatalkan atau melewati batas waktu statement.")
            error = ("Status commit belum terkonfirmasi. Periksa database sebelum mencoba ulang."
                     if commit_started else "Proses refresh dibatalkan atau melewati batas waktu. Proses ulang preview.")
        except Exception:
            app.logger.exception("Refresh budget gagal.")
            if committed:
                error = "Database telah diperbarui, tetapi respons akhir gagal. Periksa ringkasan sebelum mencoba ulang."
            elif commit_started:
                error = "Status commit belum terkonfirmasi. Periksa database sebelum mencoba ulang."
            else:
                error = "Proses refresh gagal sebelum commit. Periksa log server."
        finally:
            if conn is not None:
                try:
                    if not committed and not conn.closed:
                        conn.rollback()
                except Exception:
                    app.logger.exception("Rollback refresh gagal; koneksi akan ditutup.")
                finally:
                    conn.close()
    years, summary = [], None
    if tab == "daily":
        conn = None
        try:
            conn = get_db_connection()
            with conn.cursor() as cur:
                cur.execute("SELECT DISTINCT budget_year FROM public.budget_master WHERE budget_year IS NOT NULL ORDER BY budget_year DESC")
                years = [r[0] for r in cur.fetchall()]
                if year not in years:
                    year = years[0] if years else None
                if year is not None:
                    cur.execute("""SELECT COUNT(*),COUNT(DISTINCT entity_id),
                      COALESCE(SUM(current_budget),0),COALESCE(SUM(consumable_budget),0),
                      COALESCE(SUM(consumed_budget),0),COALESCE(SUM(available_amount),0)
                      FROM public.budget_master WHERE budget_year=%s""",(year,))
                    a = cur.fetchone()
                    summary = dict(records=a[0],entities=a[1],**dict(zip(nrm_refresh.AMOUNTS,a[2:])))
        except Exception:
            app.logger.exception("Gagal membaca ringkasan refresh.")
            error = error or "Ringkasan data anggaran tidak dapat dimuat."
        finally:
            if conn is not None:
                conn.close()
    if preview is not None:
        grouped = {}
        for item in (preview.get("budget") or {}).get("findings", []):
            kind = item["kind"]
            if kind == "new":  # Valid new positions are shown in the INSERT plan, not exclusions.
                continue
            title, severity = nrm_refresh.FINDING_TYPES[kind]
            grouped.setdefault((severity,title), []).append(item)
        for severity, items in (("block", preview["master"]["errors"]), ("warn", preview["master"]["warnings"])):
            for item in items:
                grouped.setdefault((severity,"Master Data — " + item["kind"]), []).append(item)
        # Additional integrated validation errors (e.g. code length).
        known = preview["master"]["errors"] + (preview.get("budget") or {}).get("errors", [])
        for item in preview["errors"]:
            if item not in known:
                grouped.setdefault(("block","Validasi Integrasi"), []).append(item)
        preview["ui_groups"] = [dict(severity=k[0],title=k[1],count=len(v),details=v[:200]) for k,v in grouped.items()]
    return render_template("refresh_budget.html",username=session.get("username",""),tab=tab,
        years=years,year=year,summary=summary,preview=preview,preview_token=token,error=error,
        filename=filename,cutoff=cutoff_value,csrf=session["refresh_csrf"],
        last=session.get("refresh_last"),today=datetime.now(nrm_refresh.JAKARTA).strftime("%Y-%m-%dT%H:%M"),
        **(_snapshot_page_context(year) if tab == "snapshot" else {}),
        **(_tren_page_context(year) if tab == "trend" else {}))


def _tren_page_context(year, **extra):
    """Data tab Refresh Data Tren: tahun dan status realisasi/RKAP aktif per bulan."""
    now_year = datetime.now(nrm_refresh.JAKARTA).year
    ctx = dict(tren_years=list(range(2026, now_year + 2)), tren_year=year, tren_status=None, tren_months=tren_pnl.MONTHS)
    if ctx["tren_year"] not in ctx["tren_years"]:
        ctx["tren_year"] = now_year if now_year in ctx["tren_years"] else ctx["tren_years"][-1]
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor() as cur:
            ctx["tren_status"] = tren_pnl.current_status(cur, ctx["tren_year"])
        conn.rollback()
    except Exception:
        app.logger.exception("Gagal membaca status tren PnL.")
    finally:
        if conn is not None:
            conn.close()
    ctx.update(extra)
    return ctx


@app.route("/refresh-budget/tren", methods=["POST"])
def refresh_budget_tren():
    """Upload Tren PnL bulanan: pembersihan otomatis, Preview, lalu Simpan ke tabel tren."""
    guard = approval_page_guard()
    if guard is not None:
        return guard
    if "refresh_csrf" not in session:
        return redirect(url_for("refresh_budget", tab="trend"))
    if request.content_length is not None and request.content_length > tren_pnl.MAX_UPLOAD + 1024*1024:
        flash("File terlalu besar. Maksimum 40 MB.", "danger")
        return redirect(url_for("refresh_budget", tab="trend"))
    if not hmac.compare_digest(str(request.form.get("csrf","")), session["refresh_csrf"]):
        return "Permintaan tidak valid.", 400
    owner = (str(session["user_id"]), session["refresh_csrf"], "tren")
    action = request.form.get("action")
    preview, token, error, filename = None, None, None, ""
    year = request.form.get("year", type=int)
    upto = request.form.get("upto", type=int)
    conn = None
    committed = False
    try:
        if action == "preview":
            _refresh_preview_store(owner, invalidate=True)
            if year is None:
                raise nrm_refresh.RefreshError("Pilih tahun.")
            tren_pnl.normalize(year)
            uploaded = request.files.get("file")
            if not uploaded or not uploaded.filename.lower().endswith(".xlsx"):
                raise nrm_refresh.RefreshError("Pilih file Tren PnL (.xlsx).")
            filename = uploaded.filename.rsplit("/",1)[-1].rsplit(chr(92),1)[-1][:200]
            blob = uploaded.stream.read(tren_pnl.MAX_UPLOAD+1)
            conn = get_db_connection()
            conn.set_session(isolation_level="REPEATABLE READ", readonly=True, autocommit=False)
            # Bulan realisasi dideteksi otomatis: bulan yang realisasinya 0 semua dianggap belum ada.
            preview = tren_pnl.prepare(conn, blob, year)
            conn.rollback()
            upto = preview["upto"]
            if preview["ready"]:
                token = _refresh_preview_store(owner, dict(blob=blob, year=year, upto=upto,
                    fingerprint=preview["fingerprint"], filename=filename))
        elif action == "confirm":
            if request.form.get("ack") != "yes":
                raise nrm_refresh.RefreshError("Centang konfirmasi sebelum menyimpan data tren.")
            item = _refresh_preview_store(owner, token=request.form.get("preview_token"))
            year, upto = item["year"], item["upto"]
            conn = get_db_connection()
            conn.set_session(isolation_level="READ COMMITTED", readonly=False, autocommit=False)
            with conn:
                result = tren_pnl.apply(conn, item["blob"], year, upto, item["fingerprint"],
                                        user_id=session.get("user_id"), filename=item["filename"])
            committed = True
            app.logger.info("Tren PnL user=%s year=%s upto=%s result=%s", owner[0], year, upto, result)
            flash(f"Data tren {year} tersimpan: RKAP setahun dan realisasi Januari s.d. {tren_pnl.MONTHS[upto-1]} ({result['rows']:,} baris).", "success")
            return redirect(url_for("refresh_budget", tab="trend", year=year))
        else:
            raise nrm_refresh.RefreshError("Aksi tren tidak dikenal.")
    except nrm_refresh.RefreshError as exc:
        error = str(exc)
    except psycopg2.errors.LockNotAvailable:
        app.logger.exception("Tren PnL gagal memperoleh lock.")
        error = "Database sedang digunakan transaksi lain. Coba lagi sebentar."
    except Exception:
        app.logger.exception("Tren PnL gagal.")
        error = ("Data tren tersimpan, tetapi respons akhir gagal. Periksa rekap tren." if committed
                 else "Proses tren gagal sebelum disimpan. Periksa log server.")
    finally:
        if conn is not None:
            try:
                if not committed and not conn.closed:
                    conn.rollback()
            finally:
                conn.close()
    return render_template("refresh_budget.html", username=session.get("username",""), tab="trend",
        years=[], year=year, summary=None, preview=None, preview_token=None, error=error,
        filename=filename, cutoff="", csrf=session["refresh_csrf"], last=session.get("refresh_last"),
        today=datetime.now(nrm_refresh.JAKARTA).strftime("%Y-%m-%dT%H:%M"),
        **_tren_page_context(year, tren_preview=preview, tren_token=token, tren_upto=upto))


def _snapshot_page_context(year, **extra):
    """Data tab Snapshot Bulanan: daftar tahun dan versi ACTIVE per bulan."""
    ctx = dict(snap_years=[], snap_year=year, snap_list=None, snap_tables=False, snap_months=snapshot_bulanan.MONTHS)
    conn = None
    try:
        conn = get_db_connection()
        with conn.cursor() as cur:
            cur.execute("SELECT DISTINCT budget_year FROM public.budget_master WHERE budget_year IS NOT NULL ORDER BY budget_year DESC")
            now_year = datetime.now(nrm_refresh.JAKARTA).year
            # Tahun 2026 s.d. tahun depan, ditambah tahun lain yang sudah ada datanya.
            years = sorted({r[0] for r in cur.fetchall()} | set(range(2026, now_year + 2)))
            if ctx["snap_year"] not in years:
                ctx["snap_year"] = now_year if now_year in years else years[-1]
            ctx["snap_years"] = years
            ctx["snap_list"] = snapshot_bulanan.list_snapshots(cur, ctx["snap_year"])
            ctx["snap_tables"] = ctx["snap_list"] is not None
        conn.rollback()
    except Exception:
        app.logger.exception("Gagal membaca daftar snapshot bulanan.")
    finally:
        if conn is not None:
            conn.close()
    ctx.update(extra)
    return ctx


@app.route("/refresh-budget/snapshot", methods=["POST"])
def refresh_budget_snapshot():
    """Upload Snapshot Budget Bulanan: Preview lalu Publish ke tabel snapshot terpisah."""
    guard = approval_page_guard()
    if guard is not None:
        return guard
    if "refresh_csrf" not in session:
        return redirect(url_for("refresh_budget", tab="snapshot"))
    if request.content_length is not None and request.content_length > nrm_refresh.MAX_UPLOAD + 1024*1024:
        flash("File terlalu besar. Maksimum 20 MB.", "danger")
        return redirect(url_for("refresh_budget", tab="snapshot"))
    if not hmac.compare_digest(str(request.form.get("csrf","")), session["refresh_csrf"]):
        return "Permintaan tidak valid.", 400
    owner = (str(session["user_id"]), session["refresh_csrf"], "snapshot")
    action = request.form.get("action")
    preview, token, error, filename, cutoff_value = None, None, None, "", ""
    year = request.form.get("year", type=int)
    month = request.form.get("month", type=int)
    conn = None
    committed = False
    try:
        if action == "preview":
            _refresh_preview_store(owner, invalidate=True)
            if year is None or month is None:
                raise nrm_refresh.RefreshError("Pilih tahun dan bulan snapshot.")
            cutoff_value = request.form.get("cutoff", "")
            cutoff = snapshot_bulanan.normalize(year, month, cutoff_value)
            uploaded = request.files.get("file")
            if not uploaded or not uploaded.filename.lower().endswith(".xlsx"):
                raise nrm_refresh.RefreshError("Pilih file .xlsx mentah SAP.")
            filename = uploaded.filename.rsplit("/",1)[-1].rsplit(chr(92),1)[-1][:200]
            blob = uploaded.stream.read(nrm_refresh.MAX_UPLOAD+1)
            conn = get_db_connection()
            conn.set_session(isolation_level="REPEATABLE READ", readonly=True, autocommit=False)
            preview = snapshot_bulanan.prepare(conn, blob, year, month, cutoff)
            conn.rollback()
            if preview["ready"]:
                token = _refresh_preview_store(owner, dict(blob=blob, year=year, month=month, cutoff=cutoff,
                    fingerprint=preview["fingerprint"], filename=filename))
        elif action == "confirm":
            if request.form.get("ack") != "yes":
                raise nrm_refresh.RefreshError("Centang konfirmasi sebelum menyimpan snapshot.")
            item = _refresh_preview_store(owner, token=request.form.get("preview_token"))
            year, month = item["year"], item["month"]
            conn = get_db_connection()
            conn.set_session(isolation_level="READ COMMITTED", readonly=False, autocommit=False)
            with conn:
                result = snapshot_bulanan.apply(conn, item["blob"], year, month, item["cutoff"], item["fingerprint"],
                                                user_id=session.get("user_id"), filename=item["filename"])
            committed = True
            app.logger.info("Snapshot bulanan user=%s year=%s month=%s result=%s", owner[0], year, month, result)
            flash(f"Snapshot {snapshot_bulanan.MONTHS[month-1]} {year} tersimpan (versi {result['version']}, {result['rows']:,} baris)."
                  + (" Versi sebelumnya diarsipkan." if result["archived"] else ""), "success")
            return redirect(url_for("refresh_budget", tab="snapshot", year=year))
        else:
            raise nrm_refresh.RefreshError("Aksi snapshot tidak dikenal.")
    except nrm_refresh.RefreshError as exc:
        error = str(exc)
    except psycopg2.errors.LockNotAvailable:
        app.logger.exception("Snapshot bulanan gagal memperoleh lock.")
        error = "Database sedang digunakan transaksi lain. Coba lagi sebentar."
    except Exception:
        app.logger.exception("Snapshot bulanan gagal.")
        error = ("Snapshot tersimpan, tetapi respons akhir gagal. Periksa daftar snapshot." if committed
                 else "Proses snapshot gagal sebelum disimpan. Periksa log server.")
    finally:
        if conn is not None:
            try:
                if not committed and not conn.closed:
                    conn.rollback()
            finally:
                conn.close()
    return render_template("refresh_budget.html", username=session.get("username",""), tab="snapshot",
        years=[], year=year, summary=None, preview=None, preview_token=None, error=error,
        filename=filename, cutoff=cutoff_value, csrf=session["refresh_csrf"], last=session.get("refresh_last"),
        today=datetime.now(nrm_refresh.JAKARTA).strftime("%Y-%m-%dT%H:%M"),
        **_snapshot_page_context(year, snap_preview=preview, snap_token=token, snap_month=month))


# ===== Cache opsi filter (tahun, entity, biro, FC, CI) =====
# Opsi filter hanya berubah saat Refresh Data Budget, jadi disimpan 5 menit
# supaya tidak query ulang ke database di setiap pergantian tab.
import copy as _opt_copy
_OPTIONS_CACHE = {"time": 0.0, "value": None}
_OPTIONS_TTL_SECONDS = 300
_get_approval_budget_options_db = get_approval_budget_options

def get_approval_budget_options():
    now = time.monotonic()
    if _OPTIONS_CACHE["value"] is None or now - _OPTIONS_CACHE["time"] > _OPTIONS_TTL_SECONDS:
        _OPTIONS_CACHE["value"] = _get_approval_budget_options_db()
        _OPTIONS_CACHE["time"] = now
    return _opt_copy.deepcopy(_OPTIONS_CACHE["value"])

@app.after_request
def _clear_options_cache_after_refresh(resp):
    # Setiap POST ke halaman Refresh Data Budget mengosongkan cache opsi.
    if request.method == "POST" and request.path.startswith("/refresh-budget"):
        _OPTIONS_CACHE["value"] = None
    return resp
# ===== akhir cache opsi filter =====




# menjalankan aplikasi flask lokal
if __name__ == "__main__":
    app.run(debug=True, port=5000)