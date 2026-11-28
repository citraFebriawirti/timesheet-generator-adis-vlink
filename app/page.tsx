import TimesheetApp from "@/components/TimesheetApp";

export default function Page() {
  return (
    <>
      <TimesheetApp />
      <footer className="no-print" style={{ textAlign: "center", padding: "16px", color: "#94a3b8", fontSize: 13 }}>
        Timesheet Generator · Citra Febriawirti
      </footer>
    </>
  );
}
