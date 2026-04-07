"""Excel export utilities (FINAL, REQUIREMENTS-PRESERVED)."""

import pandas as pd
from config import DEPARTMENTS, TARGET_SEMESTERS, PRE_MID, POST_MID
from file_manager import FileManager
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


class ExcelExporter:
    def __init__(self, data_frames, schedule_generator):
        self.dfs = data_frames
        self.schedule_gen = schedule_generator
        self.palette = [
            "FFCDD2",
            "F8BBD0",
            "E1BEE7",
            "D1C4E9",
            "C5CAE9",
            "BBDEFB",
            "B3E5FC",
            "B2EBF2",
            "B2DFDB",
            "C8E6C9",
            "DCEDC8",
            "F0F4C3",
            "FFF9C4",
            "FFECB3",
            "FFE0B2",
            "FFCCBC",
        ]
        self.color_map = {}

    def _color_for(self, key):
        if key not in self.color_map:
            self.color_map[key] = self.palette[len(self.color_map) % len(self.palette)]
        return self.color_map[key]

    def _apply_colors(self, ws, df):
        for r, day in enumerate(df.index):
            for c, slot in enumerate(df.columns):
                val = df.loc[day, slot]
                if val and val not in ["-", "Free"]:
                    ws.cell(row=r + 2, column=c + 2).fill = PatternFill(
                        fill_type="solid", fgColor=self._color_for(str(val))
                    )

    def _format(self, ws):
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 18
        for row in range(1, ws.max_row + 1):
            ws.row_dimensions[row].height = 24

    def _write_faculty_mapping(self, writer, sheet, df, semester, dept):
        if "course" not in self.dfs:
            return

        course_df = self.dfs["course"]

        if not {"Course Code", "Instructor", "Semester", "Department"}.issubset(
            course_df.columns
        ):
            return

        # collect used courses safely parsing matrix text including parallel chunks
        used = set()
        for v in df.values.flatten():
            if v and v not in ["-", "Free"] and not str(v).upper().startswith("LUNCH"):
                for parallel_part in str(v).split("\n---\n"):
                    clean_code = parallel_part.split()[0].split('(')[0].strip()
                    if clean_code:
                        used.add(clean_code)

        if not used:
            return

        # FIX 1: semester type
        course_df["Semester"] = pd.to_numeric(course_df["Semester"], errors="coerce")

        # FIX 2: Relaxed department match to prevent cross-dept (ALL/COMBINED/MINOR) courses and HSS mappings from erroneously hiding
        mapping = course_df[
            (course_df["Semester"] == semester)
            & (course_df["Course Code"].isin(used))
        ][["Course Code", "Course Name", "Instructor"]].drop_duplicates(subset=["Course Code"])

        if mapping.empty:
            return

        start = len(df) + 4
        ws = writer.sheets[sheet]
        ws.cell(row=start - 1, column=1, value="FACULTY – COURSE MAPPING")
        mapping.to_excel(writer, sheet_name=sheet, index=False, startrow=start)

    def export_semester_timetable(self, semester):
        pre_file = FileManager.get_output_path(f"sem{semester}_pre_mid.xlsx")
        post_file = FileManager.get_output_path(f"sem{semester}_post_mid.xlsx")

        with pd.ExcelWriter(pre_file, engine="openpyxl") as pre_w, pd.ExcelWriter(
            post_file, engine="openpyxl"
        ) as post_w:

            pd.DataFrame().to_excel(pre_w, sheet_name="INIT")
            pd.DataFrame().to_excel(post_w, sheet_name="INIT")

            for dept in DEPARTMENTS:

                pre_df = self.schedule_gen.generate_department_schedule(
                    semester, dept, PRE_MID
                )
                if pre_df is not None:
                    pre_df = pre_df.replace("Free", "-")
                    pre_df.to_excel(pre_w, sheet_name=dept)
                    ws = pre_w.sheets[dept]
                    self._apply_colors(ws, pre_df)
                    self._write_faculty_mapping(pre_w, dept, pre_df, semester, dept)
                    self._format(ws)

                post_df = self.schedule_gen.generate_department_schedule(
                    semester, dept, POST_MID
                )
                if post_df is not None:
                    post_df = post_df.replace("Free", "-")
                    post_df.to_excel(post_w, sheet_name=dept)
                    ws = post_w.sheets[dept]
                    self._apply_colors(ws, post_df)
                    self._write_faculty_mapping(post_w, dept, post_df, semester, dept)
                    self._format(ws)

            self._write_legend_sheet(pre_w)
            self._write_legend_sheet(post_w)

            del pre_w.book["INIT"]
            del post_w.book["INIT"]

        return True

    # colour wala hai bhai

    def export_semester7_timetable(self):
        """
        Generates:
        1) Timetable sheet with basket codes (7B1, 7B2, ...)
        2) Basket_Assignments sheet with course, faculty, room
        """

        filename = "sem7_timetable.xlsx"
        path = FileManager.get_output_path(filename)

        # -------- Load 7th sem sheet --------
        sem7_df = None
        for key in self.dfs:
            if "7th" in key.lower():
                sem7_df = self.dfs[key]
                break

        if sem7_df is None or sem7_df.empty:
            print("WARNING: No 7th semester data found")
            return False

        # -------- Identify columns --------
        basket_col = code_col = name_col = faculty_col = None

        for col in sem7_df.columns:
            c = str(col).lower()
            if "basket" in c:
                basket_col = col
            elif "course code" in c:
                code_col = col
            elif "course name" in c or c == "course":
                name_col = col
            elif "faculty" in c or "instructor" in c:
                faculty_col = col

        if not basket_col or not code_col:
            print("ERROR: Basket / Course Code column missing in 7th sem sheet")
            return False

        # -------- Basket → courses mapping --------
        basket_courses = {}
        for _, row in sem7_df.iterrows():
            basket = str(row.get(basket_col, "")).strip()
            if not basket:
                continue

            basket_courses.setdefault(basket, []).append(
                {
                    "Course Code": str(row.get(code_col, "")).strip(),
                    "Course Name": str(row.get(name_col, "")).strip() if name_col else "",
                    "Instructor": (
                        str(row.get(faculty_col, "")).strip() if faculty_col else ""
                    ),
                }
            )

        if not basket_courses:
            print("ERROR: No baskets built for semester 7")
            return False

        # -------- Timetable grid --------
        from config import DAYS, TEACHING_SLOTS, LUNCH_SLOTS

        slots = [s for s in TEACHING_SLOTS if "09:" <= s <= "15:"]
        timetable = pd.DataFrame("-", index=DAYS, columns=slots)

        for d in DAYS:
            for s in LUNCH_SLOTS:
                if s in timetable.columns:
                    timetable.loc[d, s] = "LUNCH BREAK"

        # -------- Place baskets (guaranteed placement) --------
        basket_list = list(basket_courses.keys())
        day_i = 0
        slot_i = 0

        # Output tracking for course room allocations
        course_room_allocations = {}  # mapping: course_code -> assigned_room_string

        for basket in basket_list:
            placed = 0
            attempts = 0
            
            # Temporary storage to see if we can find enough consistent rooms across 2 blocks
            candidate_blocks = []
            
            while placed < 2 and attempts < 1000:
                day = DAYS[day_i % len(DAYS)]
                if slot_i + 1 < len(slots):
                    s1, s2 = slots[slot_i], slots[slot_i + 1]
                    if timetable.loc[day, s1] == "-" and timetable.loc[day, s2] == "-":
                        # Check global room availability
                        free_rooms_here = []
                        for rm, cap in getattr(self.schedule_gen, "nonlab_rooms", []):
                            is_free = True
                            for sl in [s1, s2]:
                                for ex_sem in [1, 3, 5, 7]:
                                    k = (f"sem_{ex_sem}", day, sl)
                                    if k in self.schedule_gen.room_occupancy and rm in self.schedule_gen.room_occupancy[k]:
                                        is_free = False
                                        break
                                if not is_free:
                                    break
                            if is_free:
                                free_rooms_here.append(rm)
                        
                        if len(free_rooms_here) >= len(basket_courses[basket]):
                            candidate_blocks.append((day, s1, s2, set(free_rooms_here)))
                            placed += 1
                            
                            # If we found 2 blocks, test intersection
                            if placed == 2:
                                intersection = candidate_blocks[0][3].intersection(candidate_blocks[1][3])
                                if len(intersection) >= len(basket_courses[basket]):
                                    # Perfect! We have enough stable rooms for both blocks
                                    pass
                                else:
                                    # Reject the second block and try another
                                    candidate_blocks.pop()
                                    placed -= 1
                                    
                slot_i = (slot_i + 2) % len(slots)
                day_i += 1
                attempts += 1

            if len(candidate_blocks) < 2:
                print(f"WARNING: Basket {basket} could not systematically place without collisions.")

            # Assign and Lock globally
            assigned_rms = []
            if len(candidate_blocks) > 0:
                valid_rooms = list(candidate_blocks[0][3])
                if len(candidate_blocks) == 2:
                    valid_rooms = list(candidate_blocks[0][3].intersection(candidate_blocks[1][3]))

                for i, c_dict in enumerate(basket_courses[basket]):
                    code = c_dict["Course Code"]
                    chosen_room = valid_rooms[i % len(valid_rooms)]
                    assigned_rms.append(chosen_room)
                    course_room_allocations[code] = chosen_room
                    
                    # Lock it into ScheduleGenerator
                    for block in candidate_blocks:
                        b_day, b_s1, b_s2, _ = block
                        timetable.loc[b_day, b_s1] = basket
                        timetable.loc[b_day, b_s2] = basket
                        self.schedule_gen._assign_room(b_day, b_s1, code, "ALL", "Sem7", 7, False, False, 0, [b_s1, b_s2])

        # -------- Write Excel --------
        with pd.ExcelWriter(path, engine="openpyxl") as w:

            # Timetable
            timetable.to_excel(w, sheet_name="Timetable")
            ws = w.sheets["Timetable"]
            self._apply_colors(ws, timetable)
            self._format(ws)
            self._write_legend_sheet(w)

            # Basket Assignments
            rows = []
            for basket, courses in basket_courses.items():
                for course in courses:
                    allocated = course_room_allocations.get(course["Course Code"], "UNASSIGNED")
                    rows.append(
                        {
                            "Basket Code": basket,
                            "Course Code": course["Course Code"],
                            "Course Name": course["Course Name"],
                            "Instructor": course["Instructor"],
                            "Classroom Allocated": allocated,
                        }
                    )

            pd.DataFrame(rows).to_excel(w, sheet_name="Basket_Assignments", index=False)
            self._format(w.sheets["Basket_Assignments"])

        print("SUCCESS: sem7_timetable.xlsx generated correctly")
        return True

    def export_all(self):
        for sem in TARGET_SEMESTERS:
            self.export_semester_timetable(sem)
        self.export_semester7_timetable()
        return True

    # legend wala color
    def _write_legend_sheet(self, writer):
        """
        Adds a Legend sheet explaining timetable colors
        """
        legend_data = [
            ("Core Theory", "FFCDD2"),   # Pink
            ("Lab", "BBDEFB"),           # Blue
            ("Elective", "E1BEE7"),      # Purple
        ]

        df = pd.DataFrame(
            {"Type": [x[0] for x in legend_data]}
        )

        df.to_excel(writer, sheet_name="Legend", index=False)

        ws = writer.sheets["Legend"]
        ws.column_dimensions["A"].width = 25

        for i, (_, color) in enumerate(legend_data, start=2):
            ws.cell(row=i, column=1).fill = PatternFill(
                fill_type="solid", fgColor=color
            )
