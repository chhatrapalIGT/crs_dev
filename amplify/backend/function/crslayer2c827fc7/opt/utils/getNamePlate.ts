const getNamePlate = async (pool: any, currentDate: string, email: string) => {
  try {
    const query: string = `
    SELECT DISTINCT ON (a.employeeid)
        ws.id AS "workspaceId",
        n.colorcode AS "timeColorCode",
        MIN(sph.stylecode) AS "seatColorCode",
        MAX(sph.stylecode) AS "mainColorCode",
        ws.active AS "workspaceActive",
        ws.type AS "workspaceType",
        ws."workspacenumber" AS "workspaceNumber",
        ws."workspacename" AS "workspaceName",
        n.locationid AS "locationId",
        COALESCE(date_part('year', age($2::date, w."hireDate")), 0) AS experience,
        COALESCE(date_part('year', age($2::date, w1."hireDate")), 0) AS experience1,
        w1.firstname AS firstName1,
        w1.lastname AS lastName1,
        w1.photo AS "employeeImage1",
        w1.department AS department1,
        w.firstname AS firstName,
        w.lastname AS lastName,
        w.photo AS "employeeImage",
        w.employeeid as employeeid,
        w1.employeeid as employeeid1,
        w.department AS department,
        ws."restrictedRoom" AS "restrictedRoom"
    FROM 
        public."workspaces" AS ws
    LEFT JOIN 
        public.neighborhoods AS n ON n.id = ws.neighborhood
    LEFT JOIN 
        "CRS"."screenPlaceHolders" AS sph ON sph.type = n.colorcode
    LEFT JOIN 
        public.assignments AS a ON a."workspace" = ws.id 
        AND a."assignmentDate" = $2
        AND a."updatedAt" > (
            SELECT i."createdAt" 
            FROM public.intentbydates i 
            WHERE i.employeeid = a.employeeid 
                AND i."date" = $2::date
            ORDER BY i.id DESC 
            LIMIT 1
        )
    LEFT JOIN 
        public.workers AS w ON w.employeeid = a.employeeid
    LEFT JOIN 
        public.workers AS w1 ON w1.permanentdesk = ws.id
    WHERE 
        LOWER(ws."officeEmail") = LOWER($1)
    GROUP BY 
        a.employeeid, ws.id, n.colorcode,  
        w.employeeid, w1.employeeid, ws.active, ws.type, ws."workspacenumber", ws."workspacename", n.locationid, 
        w."hireDate", w1."hireDate", w1.firstname, w1.lastname, w1.photo, w1.department, 
        w.firstname, w.lastname, w.photo, w.department, a."createdAt"
    ORDER BY 
        a.employeeid, a."createdAt" DESC;
    `;

    let data: any = await pool.query(query, [email, currentDate]);
    data = data.rows;

    if (data.length === 0) {
      throw new Error("No workspace found for the given email");
    }

    if (data[0]["employeeid1"]) {
      data[0]["firstName"] = data[0]["firstname1"];
      data[0]["lastName"] = data[0]["lastname1"];
      data[0]["employeeImage"] = data[0]["employeeImage1"];
      data[0]["department"] = data[0]["department1"];
      data[0]["experience"] = data[0]["experience1"];
      data[0]["employeeId"] = data[0]["employeeid1"];
    } else {
      data[0]["firstName"] = data[0]["firstname"];
      data[0]["lastName"] = data[0]["lastname"];
      data[0]["employeeImage"] = data[0]["employeeImage"];
      data[0]["department"] = data[0]["department"];
      data[0]["experience"] = data[0]["experience"];
      data[0]["employeeId"] = data[0]["employeeid"];
    }

    const workSapanceType = [
      "Conference Room",
      "Interview Room",
      "Conference",
      "Restricted Interview",
      "Assessment Room",
    ];
    const officeType = [
      "Flex Office",
      "Private Office",
      "Office",
      "Partner Office",
    ];
    const huddleRoom = ["Huddle Room", "Huddle"];
    const LactationRoom = ["Lactation Room", "Lactation"];
    const StudioRoom = ["Studio Room", "Studio"];
    const WellnessRoom = ["Wellness Room", "Wellness"];
    const PhoneRoom = ["Phone Room", "Phone"];
    const interviewRoom = ["Interview Room", "Interview"];

    if (
      workSapanceType.includes(data[0].workspaceType) &&
      data[0].restrictedRoom === "Yes"
    ) {
      data[0].workspaceType = "Restricted Conference Room";
    } else if (
      officeType.includes(data[0].workspaceType) &&
      data[0].restrictedRoom === "Yes"
    ) {
      data[0].workspaceType = "Restricted Private Office";
    } else if (
      PhoneRoom.includes(data[0].workspaceType) &&
      data[0].restrictedRoom === "Yes"
    ) {
      data[0].workspaceType = "Restricted Phone Room";
    } else if (
      interviewRoom.includes(data[0].workspaceType) &&
      data[0].restrictedRoom === "Yes"
    ) {
      data[0].workspaceType = "Restricted Interview Room";
    } else if (
      huddleRoom.includes(data[0].workspaceType) &&
      data[0].restrictedRoom === "Yes"
    ) {
      data[0].workspaceType = "Restricted Huddle Room";
    } else if (data[0].restrictedRoom !== "Yes") {
      if (workSapanceType.includes(data[0].workspaceType)) {
        data[0].workspaceType = "Conference Room";
      } else if (officeType.includes(data[0].workspaceType)) {
        data[0].workspaceType = "Permanent Office";
      } else if (huddleRoom.includes(data[0].workspaceType)) {
        data[0].workspaceType = "Huddle Room";
      } else if (LactationRoom.includes(data[0].workspaceType)) {
        data[0].workspaceType = "Lactation Room";
      } else if (StudioRoom.includes(data[0].workspaceType)) {
        data[0].workspaceType = "Studio Room";
      } else if (WellnessRoom.includes(data[0].workspaceType)) {
        data[0].workspaceType = "Wellness Room";
      } else if (PhoneRoom.includes(data[0].workspaceType)) {
        data[0].workspaceType = "Phone Room";
      }
    }

    delete data[0]["firstname1"];
    delete data[0]["lastname1"];
    delete data[0]["employeeImage1"];
    delete data[0]["department1"];
    delete data[0]["experience1"];
    delete data[0]["employeeid1"];

    let icons: { rows: any[] } | any =
      await pool.query(`select i.id ,i."name" ,i."imageUrl" ,i.customizable  from public."employeeIcon" ei
      inner join public.icons i on i.id = ei."pinId" and i.active = true
      where ei."employeeId" = ${data[0]["employeeId"]}  and ei.active = true;`);
    data[0]["icons"] = icons.rows;

    let screenPlaceHolderQuery: any = `select *, string_to_array(sph."type",'-') as "experienceArray"  from "CRS"."screenPlaceHolders" as sph where (sph."name" ='experienceIcon') and (sph."active" =true);`;

    let screenPlaceHolders: { rows: any[] } | any = await pool.query(
      screenPlaceHolderQuery
    );

    screenPlaceHolders = screenPlaceHolders.rows;
    screenPlaceHolders = screenPlaceHolders.filter(
      (obj: { experienceArray: any; name: string }) => {
        // if (
        //   data[0].employeeId &&
        //   obj.name === 'experienceIcon' &&
        //   ((Number(obj.experienceArray[0]) <= data[0].experience &&
        //     (obj.experienceArray[1] === '' ||
        //       Number(obj.experienceArray[1]) >= data[0].experience)) ||
        //     (data[0].experience === null && obj.experienceArray.includes('0')))
        // ) {
        //   return obj;
        // } else
        if (obj.name !== "experienceIcon") {
          return obj;
        }
      }
    );
    data[0]["screenPlaceHolders"] = screenPlaceHolders;
    delete data[0]["experience"];

    return data[0];
  } catch (error: any) {
    console.log("error>>>", JSON.stringify(error));
    throw new Error(error.message);
  }
};

export { getNamePlate };
