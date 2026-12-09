"""
Schedule Optimizer - curriculum
===============================

BS Information Technology, Curriculum 2024.  Year / semester grouping, course IDs,
titles and prerequisites are kept as printed on the curriculum sheets.

A course with an empty prerequisite tuple has "no prerequisite" (the sheet showed a
blank or "None").  The search may skip a course that has no prerequisite, or that no
later course needs.  Only a course that has one AND is needed later must be taken.
"""
from __future__ import annotations

import re
from dataclasses import dataclass


@dataclass(frozen=True)
class Course:
    code: str
    title: str
    year: int
    sem: int
    prereqs: tuple[str, ...] = ()
    aliases: tuple[str, ...] = ()      # short names people use in class schedules

    @property
    def has_prereq(self):
        return bool(self.prereqs)


def _c(year, sem, code, title, prereqs=(), aliases=()):
    return Course(code, title, year, sem, tuple(prereqs), tuple(aliases))


CURRICULUM = (
    # ------------------------------------------------ First Year, First Semester
    _c(1, 1, "GE C01", "Understanding the Self", aliases=("UTS",)),
    _c(1, 1, "GE E01", "Advanced English Grammar"),
    _c(1, 1, "GE E03", "Fernandino History, Culture, and Values"),
    _c(1, 1, "GE C02", "Mathematics in the Modern World", aliases=("MMW",)),
    _c(1, 1, "NSTP 01", "Civil Welfare Training Services 1", aliases=("CWTS 1", "NSTP 1")),
    _c(1, 1, "PE 01", "PATHFit 1 - Movement Competency Training or MCT", aliases=("PATHFit 1",)),
    _c(1, 1, "IT 101", "Introduction to Computing", aliases=("Intro to Computing",)),
    _c(1, 1, "IT 102", "Computer Programming 1", aliases=("ComProg 1", "Programming 1")),
    _c(1, 1, "GE E06", "Keyboarding"),
    # ------------------------------------------------ First Year, Second Semester
    _c(1, 2, "GE E02A", "Advanced English Language Proficiency in the Discipline", ["ENG01"]),
    _c(1, 2, "GE E05", "Logic and Critical Thinking", ["PHI01"]),
    _c(1, 2, "NSTP 02", "Civil Welfare Training Services 2", ["NSTP01"], ("CWTS 2", "NSTP 2")),
    _c(1, 2, "PE 02", "PATHFit 2 - Exercise-based Fitness Activities", ["PE01"], ("PATHFit 2",)),
    _c(1, 2, "ADV 02", "Introduction to Human Computer Interaction", ["IT101"], ("HCI",)),
    _c(1, 2, "MS 101", "Discrete Mathematics", aliases=("Discrete Math",)),
    _c(1, 2, "IT 103", "Computer Programming 2", ["IT102"], ("ComProg 2", "Programming 2")),
    _c(1, 2, "ITElec1", "Social and Professional Issues in IT", aliases=("SPI",)),
    # ------------------------------------------------ Second Year, First Semester
    _c(2, 1, "GE C03", "Purposive Communication", ["ENG02"], ("PurCom",)),
    _c(2, 1, "GE C04", "Readings in the Philippine History",
       aliases=("Readings in Philippine History", "RPH")),
    _c(2, 1, "PE 03", "PATHFit 3 - Choice of Dance, Sports, Martial Arts, Group Exercise, "
                      "Outdoor and Adventure Activities", ["PE02"], ("PATHFit 3",)),
    _c(2, 1, "IT 104", "Data Structures and Algorithm", ["IT102", "IT103"],
       ("DSA", "Data Structures", "Data Structures and Algorithms")),
    _c(2, 1, "IT Elec2", "Mobile Application", ["IT102", "IT103"], ("Mbapp", "Mobile App")),
    _c(2, 1, "IT FE1", "Professional Elective 1 (Internet of Things)",
       aliases=("Internet of Things", "IoT")),
    _c(2, 1, "MS 102", "Quantitative Methods", ["MS101"]),
    _c(2, 1, "IT 105", "Information Management", ["IT102"], ("InfoMan",)),
    # ------------------------------------------------ Second Year, Second Semester
    _c(2, 2, "GE C05", "The Contemporary World", aliases=("Contemporary World",)),
    _c(2, 2, "PE 04", "PATHFit 4 - Choice of Dance, Sports, Martial Arts, Group Exercise, "
                      "Outdoor and Adventure Activities", ["PE03"], ("PATHFit 4",)),
    _c(2, 2, "OrgMan", "Organization and Management Concepts"),
    _c(2, 2, "AVDBMS", "Advanced Database Systems", ["IT105"], ("AdvDBMS",)),
    _c(2, 2, "IT FE2", "Free Elective 2 (Foreign Language)", aliases=("Foreign Language",)),
    _c(2, 2, "NET 101", "Fundamentals of Networking", ["IT101"], ("Networking 1",)),
    _c(2, 2, "IPT 101", "Integrative Programming and Technologies 1", ["IT103", "IT104"], ("IPT",)),
    _c(2, 2, "ITFE3", "Free Elective 3 (Data Analytics)", aliases=("Data Analytics",)),
    # ------------------------------------------------ Third Year, First Semester
    _c(3, 1, "GE C07", "Art Appreciation", aliases=("ArtApp",)),
    _c(3, 1, "BusPro", "Business Process Management", ["OrgMan"], ("BPM",)),
    _c(3, 1, "ITTPE1", "Professional Elective 1 (Data Scalability and Analytics)", ["IT102", "IT103"],
       ("Data Scalability and Analytics", "DS and A", "DS&A")),
    _c(3, 1, "NET102", "Advanced Networking", ["NET101"], ("AdvNet",)),
    _c(3, 1, "SIA 101", "Systems Integration and Architecture 1 (PHP)", ["IT104", "IPT101"], ("SIA",)),
    _c(3, 1, "ITFE4", "Free Elective 4 (Quality Assurance)", aliases=("Quality Assurance", "QA")),
    # ------------------------------------------------ Third Year, Second Semester
    _c(3, 2, "GE E04", "Entrepreneurial Mind", aliases=("Entrep",)),
    _c(3, 2, "IT106", "Application Development and Emerging Technologies (Python Desktop App)",
       ["IT102", "IT103", "IT105"], ("AppDev",)),
    _c(3, 2, "IT PE2", "Professional Elective 2 (Integrative Programming 2 - Python Web App)",
       ["IT102", "IT103"], ("Integrative Programming 2", "IPT 2")),
    _c(3, 2, "IAS101", "Information Assurance and Security 1", ["IT101"], ("IAS 1",)),
    _c(3, 2, "IT Elec 3", "Cybersecurity Emerging Challenges", aliases=("Cybersecurity",)),
    _c(3, 2, "ITPE 3", "Professional Elective 3 (IT Audit and Controls)",
       aliases=("IT Audit and Controls", "IT Audit")),
    # ------------------------------------------------ Fourth Year, First Semester
    _c(4, 1, "GE C09", "Rizal's Life and Works", aliases=("Rizal",)),
    _c(4, 1, "GE C06", "Ethics"),
    _c(4, 1, "GE C08", "Science, Technology, and Society", aliases=("STS",)),
    _c(4, 1, "SA101", "Systems Administration and Maintenance", ["IAS101"], ("SysAd",)),
    _c(4, 1, "IAS102", "Information Assurance and Security 2", ["IAS101"], ("IAS 2",)),
    _c(4, 1, "ITPE4", "Professional Elective 4 (Cloud Computing)", ["IT102", "IT103"],
       ("Cloud Computing",)),
    _c(4, 1, "ITCAP101", "Capstone Project 1", aliases=("Capstone 1",)),
    # ------------------------------------------------ Fourth Year, Second Semester
    _c(4, 2, "ITPRAC101", "Practicum (On-the-Job Training) - 486 hrs.", ["4th Yr. Standing"],
       ("Practicum", "OJT")),
    _c(4, 2, "ITCAP102", "Capstone Project 2", ["ITCAP101"], ("Capstone 2",)),
)

# Some prerequisite cells use codes that no course on the sheet carries.  These two are an
# ASSUMPTION (affects the "needed for" notes and whether GE E02A may be skipped) - check them.
# PHI01 has no obvious match and is left as printed.
PREREQ_CODE_ALIASES = {"ENG01": "GE E01", "ENG02": "GE E02A"}


def _norm(text):
    """Compare names ignoring case, spacing and punctuation ('IT 101' == 'it101')."""
    return re.sub(r"[^a-z0-9]", "", str(text).lower().replace("&", "and"))


_LOOKUP = {}
for _course in CURRICULUM:
    for _name in (_course.code, _course.title, *_course.aliases):
        _LOOKUP[_norm(_name)] = _course


def find_course(subject):
    """The curriculum course a schedule's subject name refers to, or None."""
    return _LOOKUP.get(_norm(subject))


def can_skip(subject):
    """False only for a recognised course that has a prerequisite and is needed later."""
    course = find_course(subject)
    return course is None or not course.has_prereq or not required_by(course)


def is_skippable(subject, choices):
    """
    Whether the search may leave this subject out.  `choices` holds the user's explicit
    ticks {subject: bool}.  Without one, recognised courses that can_skip() are skippable
    and unrecognised subjects are not.  A course that fails can_skip() never is.
    """
    return can_skip(subject) and choices.get(subject, find_course(subject) is not None)


def required_by(course):
    """Courses that list `course` as a prerequisite."""
    want = _norm(course.code)
    return [c for c in CURRICULUM
            if any(_norm(PREREQ_CODE_ALIASES.get(p, p)) == want for p in c.prereqs)]


def prereq_text(course):
    return ", ".join(course.prereqs) if course.prereqs else "None"


def subject_note(subject):
    course = find_course(subject)
    if course is None:
        return "not in curriculum"
    needs = f"needs {prereq_text(course)}" if course.has_prereq else "no prerequisite"
    later = required_by(course)
    after = f"needed for {', '.join(c.code for c in later)}" if later else "not needed later"
    return f"{course.code} - {needs}; {after}"


def skipped_lines(subjects):
    """Text for the results panel: what was left out and what that would hold back."""
    if not subjects:
        return []
    lines = ["", "Skipped (not taken in this schedule):"]
    for subject in subjects:
        course = find_course(subject)
        later = required_by(course) if course else []
        note = f"   WARNING: needed for {', '.join(c.code for c in later)}" if later else ""
        lines.append(f"  {subject}{note}")
    return lines
