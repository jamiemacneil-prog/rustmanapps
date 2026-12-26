// Made-up meetings for trying the page without signing in: ?demo
// The people are computer voices, made with Kokoro (Apache 2.0). Each line starts at the time beside it.
export async function demoMeetings() {
  const make = (id, start, seconds, notes, lines, edits) => ({ id, start: +new Date(start), seconds, notes, edits, transcript: lines.map(([t, text]) => ({ t, text })) });
  const list = [
    make("demo-1", "2026-12-18T13:00", 21, { title: "Kitchen renovation kickoff",
      summary: "The team agreed on the layout and a January start. The cabinets are the one thing that could hold up the job.",
      key_points: ["The cabinets take four weeks to arrive", "The sink stays where it is"],
      decisions: ["Start the second week of January", "Go with the white oak cabinets"],
      to_do: ["Sam: send the drawings by Friday", "Alex: book the electrician"] },
      [
        [0.4, "Let's settle the layout first. The sink stays where it is."],
        [4.2, "Good, that saves moving the plumbing."],
        [6.6, "White oak for the cabinets, then?"],
        [9.5, "Yes, white oak. They take about four weeks to arrive."],
        [13.0, "So we start the second week of January."],
        [15.8, "That works. I'll send the drawings by Friday."],
        [18.8, "And I'll book the electrician."]],
      { star: true, folder: "Renovations", tags: ["follow up"], marks: [{ id: "a", t: 13, text: "January start", tag: "schedule" }] }),
    make("demo-2", "2026-12-15T09:30", 9, { title: "Monday team meeting",
      summary: "A short check-in. Two jobs are on schedule, and the Oak Street job needs a new date.",
      key_points: ["Two jobs are on schedule"], decisions: ["Move Oak Street to Thursday"], to_do: ["Jordan: call the Oak Street customer today"] },
      [
        [0.4, "Two jobs are on schedule this week."],
        [3.0, "Oak Street needs a new date."],
        [5.1, "Let's move it to Thursday."],
        [7.1, "I'll call them today."]],
      { marks: [{ t: 3 }, { t: 5.1 }] }), // made on the phone, so they have only a time
    make("demo-3", "2026-11-26T15:15", 8, { title: "Supplier visit",
      summary: "The supplier went over the spring prices and offered free delivery on larger orders.",
      key_points: ["Spring prices start March 1", "Free delivery on orders over $500"], decisions: [], to_do: ["Pat: compare the new price list with last year's"] },
      [
        [0.4, "The spring prices start on March first."],
        [3.3, "Is delivery included?"],
        [5.3, "It's free on orders over five hundred dollars."]]),
  ];
  await Promise.all(list.map(async c => {
    const r = await fetch(`demo/${c.id}.m4a`);
    if (r.ok) c.blob = await r.blob();
  }));
  return list;
}
