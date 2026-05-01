from sqlalchemy.orm import Session
from . import models
from werkzeug.security import generate_password_hash, check_password_hash


# ---------- USERS ----------
def create_user(db: Session, username: str, password: str):
    hashed = generate_password_hash(password)
    user = models.User(username=username, password=hashed)
    db.add(user)
    db.commit()
    db.refresh(user)
    return user


def authenticate_user(db: Session, username: str, password: str):
    user = db.query(models.User).filter(models.User.username == username).first()
    if user and check_password_hash(user.password, password):
        return user
    return None


# ---------- DOCTORS ----------
def list_doctors(db: Session):
    return db.query(models.Doctor).all()


def create_doctor(db: Session, full_name: str, specialization: str,
                  experience: str, phone: str, email: str):
    doctor = models.Doctor(
        full_name=full_name,
        specialization=specialization,
        experience=experience,
        phone=phone,
        email=email
    )
    db.add(doctor)
    db.commit()
    db.refresh(doctor)
    return doctor


def delete_doctor(db: Session, doctor_id: int):
    doctor = db.query(models.Doctor).filter(models.Doctor.id == doctor_id).first()
    if doctor:
        db.delete(doctor)
        db.commit()
    return doctor


# ---------- PATIENTS ----------
def list_patients(db: Session):
    return db.query(models.Patient).all()


def create_patient(db: Session, full_name: str, age: int,
                   phone: str, email: str, condition: str, priority: str):
    patient = models.Patient(
        full_name=full_name,
        age=age,
        phone=phone,
        email=email,
        condition=condition,
        priority=priority
    )
    db.add(patient)
    db.commit()
    db.refresh(patient)
    return patient


def delete_patient(db: Session, patient_id: int):
    patient = db.query(models.Patient).filter(models.Patient.id == patient_id).first()
    if patient:
        db.delete(patient)
        db.commit()
    return patient


# ---------- APPOINTMENTS ----------
def list_appointments(db: Session):
    return db.query(models.Appointment).all()


def create_appointment(db: Session, patient_id: int, doctor_id: int,
                       date, type: str, duration: int):
    appointment = models.Appointment(
        patient_id=patient_id,
        doctor_id=doctor_id,
        date=date,
        type=type,
        duration=duration
    )
    db.add(appointment)
    db.commit()
    db.refresh(appointment)
    return appointment


def delete_appointment(db: Session, app_id: int):
    appointment = db.query(models.Appointment).filter(models.Appointment.id == app_id).first()
    if appointment:
        db.delete(appointment)
        db.commit()
    return appointment
