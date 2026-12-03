import csv
from pathlib import Path

from database import get_db_connection
from werkzeug.security import generate_password_hash


BASE_DIR = Path(__file__).resolve().parent
CSV_PATH = BASE_DIR / "users_rows.csv"


def is_existing_hash(password):
    """Cek apakah password sudah berupa hash yang didukung aplikasi."""
    if not isinstance(password, str):
        return False

    return password.startswith(
        (
            "scrypt:",
            "pbkdf2:",
            "$2a$",
            "$2b$",
            "$2y$",
        )
    )


def prepare_password(password):
    """
    Pertahankan hash yang sudah ada.
    Hash password plaintext menggunakan Werkzeug/scrypt.
    """
    if not password:
        raise ValueError("Password kosong ditemukan.")

    if is_existing_hash(password):
        return password

    return generate_password_hash(password)


def main():
    print("=" * 60)
    print("IMPORT USERS SILOG")
    print("=" * 60)

    # ---------------------------------------------------------
    # 1. Baca CSV
    # ---------------------------------------------------------
    if not CSV_PATH.exists():
        raise FileNotFoundError(
            f"File tidak ditemukan: {CSV_PATH}"
        )

    with open(
        CSV_PATH,
        newline="",
        encoding="utf-8-sig"
    ) as f:
        rows = list(csv.DictReader(f))

    print(f"Jumlah akun dari CSV: {len(rows)}")

    if not rows:
        raise ValueError("CSV kosong.")

    # ---------------------------------------------------------
    # 2. Validasi kolom
    # ---------------------------------------------------------
    required_columns = {
        "user_id",
        "username",
        "password",
        "role",
        "entity_id",
        "biro_id",
    }

    actual_columns = set(rows[0].keys())

    missing_columns = required_columns - actual_columns

    if missing_columns:
        raise ValueError(
            f"Kolom CSV kurang: {sorted(missing_columns)}"
        )

    # ---------------------------------------------------------
    # 3. Validasi jumlah dan isi dasar
    # ---------------------------------------------------------
    if len(rows) != 36:
        raise ValueError(
            f"Jumlah akun tidak sesuai. "
            f"Diharapkan 36, ditemukan {len(rows)}."
        )

    allowed_roles = {"Pengusul", "Approval"}

    user_ids = []
    usernames = []

    for row in rows:
        if not row["user_id"]:
            raise ValueError("Ada user_id yang kosong.")

        if not row["username"]:
            raise ValueError("Ada username yang kosong.")

        if row["role"] not in allowed_roles:
            raise ValueError(
                f"Role tidak valid untuk "
                f"{row['username']}: {row['role']}"
            )

        user_ids.append(int(row["user_id"]))
        usernames.append(row["username"].strip().lower())

    if len(user_ids) != len(set(user_ids)):
        raise ValueError("Ada user_id duplikat di CSV.")

    if len(usernames) != len(set(usernames)):
        raise ValueError("Ada username duplikat di CSV.")

    # ---------------------------------------------------------
    # 4. Koneksi database
    # ---------------------------------------------------------
    conn = get_db_connection()

    try:
        with conn:
            with conn.cursor() as cursor:

                # -------------------------------------------------
                # 5. Pastikan database users masih kosong
                # -------------------------------------------------
                cursor.execute(
                    """
                    SELECT COUNT(*)
                    FROM public.users
                    """
                )

                existing_count = cursor.fetchone()[0]

                print(
                    f"Jumlah user saat ini di database: "
                    f"{existing_count}"
                )

                if existing_count != 0:
                    raise RuntimeError(
                        "Tabel public.users tidak kosong. "
                        "Import dibatalkan agar tidak menimpa data."
                    )

                # -------------------------------------------------
                # 6. Validasi relasi biro untuk Pengusul
                # -------------------------------------------------
                invalid_biro = []

                for row in rows:
                    if row["role"] != "Pengusul":
                        continue

                    if not row["entity_id"] or not row["biro_id"]:
                        invalid_biro.append(
                            (
                                row["username"],
                                row["entity_id"],
                                row["biro_id"],
                            )
                        )
                        continue

                    cursor.execute(
                        """
                        SELECT 1
                        FROM public.biro
                        WHERE biro_id = %s
                          AND entity_id = %s
                        LIMIT 1
                        """,
                        (
                            int(row["biro_id"]),
                            int(row["entity_id"]),
                        )
                    )

                    if cursor.fetchone() is None:
                        invalid_biro.append(
                            (
                                row["username"],
                                row["entity_id"],
                                row["biro_id"],
                            )
                        )

                if invalid_biro:
                    print("\nRelasi biro tidak valid:")

                    for item in invalid_biro:
                        print(item)

                    raise ValueError(
                        "Ada relasi biro Pengusul yang tidak valid. "
                        "Import dibatalkan."
                    )

                # -------------------------------------------------
                # 7. Insert semua akun
                # -------------------------------------------------
                inserted = 0
                hashed_plaintext = 0
                existing_hash = 0

                for row in rows:
                    original_password = row["password"]

                    if is_existing_hash(original_password):
                        password_hash = original_password
                        existing_hash += 1
                    else:
                        password_hash = generate_password_hash(
                            original_password
                        )
                        hashed_plaintext += 1

                    entity_id = (
                        int(row["entity_id"])
                        if row["entity_id"]
                        else None
                    )

                    biro_id = (
                        int(row["biro_id"])
                        if row["biro_id"]
                        else None
                    )

                    cursor.execute(
                        """
                        INSERT INTO public.users (
                            user_id,
                            username,
                            password,
                            role,
                            entity_id,
                            biro_id
                        )
                        VALUES (
                            %s,
                            %s,
                            %s,
                            %s,
                            %s,
                            %s
                        )
                        """,
                        (
                            int(row["user_id"]),
                            row["username"].strip(),
                            password_hash,
                            row["role"],
                            entity_id,
                            biro_id,
                        )
                    )

                    inserted += 1

                # -------------------------------------------------
                # 8. Sesuaikan sequence user_id
                # -------------------------------------------------
                cursor.execute(
                    """
                    SELECT pg_get_serial_sequence(
                        'public.users',
                        'user_id'
                    )
                    """
                )

                sequence_name = cursor.fetchone()[0]

                if sequence_name:
                    cursor.execute(
                        """
                        SELECT setval(
                            %s::regclass,
                            COALESCE(MAX(user_id), 1),
                            true
                        )
                        FROM public.users
                        """,
                        (sequence_name,)
                    )

                # -------------------------------------------------
                # 9. Verifikasi hasil sebelum commit
                # -------------------------------------------------
                cursor.execute(
                    """
                    SELECT COUNT(*)
                    FROM public.users
                    """
                )

                final_count = cursor.fetchone()[0]

                if final_count != 36:
                    raise RuntimeError(
                        f"Verifikasi gagal. "
                        f"Seharusnya 36 user, "
                        f"tetapi ditemukan {final_count}."
                    )

                cursor.execute(
                    """
                    SELECT role, COUNT(*)
                    FROM public.users
                    GROUP BY role
                    ORDER BY role
                    """
                )

                role_counts = cursor.fetchall()

                print("\nIMPORT BERHASIL")
                print("-" * 60)
                print(f"Inserted             : {inserted}")
                print(f"Existing hash        : {existing_hash}")
                print(f"Plaintext → hash     : {hashed_plaintext}")
                print(f"Total users          : {final_count}")
                print("\nRole:")
                
                for role, count in role_counts:
                    print(f"  {role}: {count}")

                print("-" * 60)
                print("Transaksi akan di-commit.")

        print("\nDatabase commit berhasil.")

    except Exception:
        conn.rollback()
        print("\nIMPORT DIBATALKAN.")
        print("Tidak ada perubahan yang disimpan.")
        raise

    finally:
        conn.close()


if __name__ == "__main__":
    main()