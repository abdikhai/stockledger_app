import os
import uuid
from datetime import datetime
from flask import (Blueprint, render_template, redirect, url_for,
                   flash, request, send_file, current_app, jsonify)
from flask_login import login_required, current_user
from extensions import db
from models import UploadLog
from modules.processor import process_file

dashboard_bp = Blueprint("dashboard", __name__)

ALLOWED_EXTENSIONS = {"xlsx", "xls", "csv"}


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


@dashboard_bp.route("/")
@login_required
def index():
    logs = (UploadLog.query
            .filter_by(user_id=current_user.id)
            .order_by(UploadLog.upload_at.desc())
            .limit(10).all())
    stats = {
        "total_uploads": UploadLog.query.filter_by(user_id=current_user.id).count(),
        "success": UploadLog.query.filter_by(user_id=current_user.id, status="success").count(),
        "failed":  UploadLog.query.filter_by(user_id=current_user.id, status="failed").count(),
    }
    return render_template("dashboard/index.html", logs=logs, stats=stats)


@dashboard_bp.route("/upload", methods=["GET", "POST"])
@login_required
def upload():
    if request.method == "POST":
        if "file" not in request.files:
            flash("Tidak ada file yang dipilih.", "danger")
            return redirect(request.url)

        file = request.files["file"]
        if file.filename == "":
            flash("Nama file kosong.", "danger")
            return redirect(request.url)

        if not allowed_file(file.filename):
            flash("Format file tidak didukung. Gunakan .xlsx, .xls, atau .csv", "danger")
            return redirect(request.url)

        year_input = request.form.get("year", "").strip()
        year = int(year_input) if year_input.isdigit() else None

        # Save uploaded file
        unique_name = f"{uuid.uuid4().hex}_{file.filename}"
        upload_path = os.path.join(current_app.config["UPLOAD_FOLDER"], unique_name)
        file.save(upload_path)

        # Create log entry
        log = UploadLog(
            user_id=current_user.id,
            filename=unique_name,
            original_filename=file.filename,
            status="pending",
        )
        db.session.add(log)
        db.session.commit()

        # Process
        try:
            output_path, meta = process_file(
                upload_path,
                current_app.config["OUTPUT_FOLDER"],
                year=year,
            )
            log.status           = "success"
            log.total_rows       = meta["total_rows"]
            log.unique_skus      = meta["unique_skus"]
            log.unique_branches  = meta["unique_branches"]
            log.output_filename  = meta["output_filename"]
            db.session.commit()

            flash(
                f"Berhasil diproses! {meta['total_rows']:,} baris, "
                f"{meta['unique_skus']} SKU, tahun {meta['year']}.",
                "success",
            )
            return redirect(url_for("dashboard.result", log_id=log.id))

        except Exception as e:
            log.status        = "failed"
            log.error_message = str(e)
            db.session.commit()
            flash(f"Proses gagal: {e}", "danger")
            return redirect(url_for("dashboard.upload"))

    return render_template("dashboard/upload.html", current_year=datetime.now().year)


@dashboard_bp.route("/result/<int:log_id>")
@login_required
def result(log_id):
    log = UploadLog.query.filter_by(id=log_id, user_id=current_user.id).first_or_404()
    return render_template("dashboard/result.html", log=log)


@dashboard_bp.route("/download/<int:log_id>")
@login_required
def download(log_id):
    log = UploadLog.query.filter_by(id=log_id, user_id=current_user.id).first_or_404()
    if not log.output_filename:
        flash("File output tidak tersedia.", "danger")
        return redirect(url_for("dashboard.index"))

    path = os.path.join(current_app.config["OUTPUT_FOLDER"], log.output_filename)
    if not os.path.exists(path):
        flash("File tidak ditemukan di server.", "danger")
        return redirect(url_for("dashboard.index"))

    return send_file(
        path,
        as_attachment=True,
        download_name=log.output_filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@dashboard_bp.route("/history")
@login_required
def history():
    page = request.args.get("page", 1, type=int)
    logs = (UploadLog.query
            .filter_by(user_id=current_user.id)
            .order_by(UploadLog.upload_at.desc())
            .paginate(page=page, per_page=15, error_out=False))
    return render_template("dashboard/history.html", logs=logs)


@dashboard_bp.route("/api/stats")
@login_required
def api_stats():
    logs = UploadLog.query.filter_by(user_id=current_user.id, status="success").all()
    monthly = {}
    for log in logs:
        key = log.upload_at.strftime("%Y-%m")
        monthly[key] = monthly.get(key, 0) + 1
    return jsonify({"monthly_uploads": monthly})
