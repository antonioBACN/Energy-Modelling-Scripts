using EpNet;
using EpNet.GeometryHelpers;
using Microsoft.Win32.SafeHandles;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;

namespace Script___FDWR_Adjustment
{
    internal class Program
    {
        static void Main(string[] args)
        {
            ModuleInitializer.EpNetAssembly = Assembly.GetAssembly(typeof(ModuleInitializer));
            ModuleInitializer.Initialize();
            var prop = typeof(ModuleInitializer).GetProperty("IsEnabled", BindingFlags.Static | BindingFlags.Public);
            if (prop != null)
            {
                var setMethod = prop.GetSetMethod(true);
                if (setMethod != null)
                {
                    setMethod.Invoke(null, new object[] { true });
                }
            }
            if (!ModuleInitializer.IsEnabled)
            {
                Console.WriteLine("EpNet no está habilitado. Abortando.");
                return;
            }
            Console.WriteLine("EpNet está habilitado. Procediendo.");
            try
            {
                string iddPath = @"C:\EnergyPlusV25-1-0\Energy+.idd";
                string idfPath = @"C:\Antonio\Energy Modelling\DesignBuilder\EpNet\Script - FDWR Adjustement\Example.idf";

                var idd = new Idd(iddPath);
                var idf = new IdfReader(idfPath, idd);

                var building = new BuildingExtractor(idf).ExtractBuilding();
                var summary = building.Summary;
                int windows = 0;
                int doors = 0;

                foreach (var wall in building.Walls.Values)
                {
                    foreach (var opening in wall.Openings)
                    {
                        if (opening.SurfaceType == "Window") windows++;
                        else if (opening.SurfaceType == "Door") doors++;
                    }
                }

                var report = new StringWriter(System.Globalization.CultureInfo.InvariantCulture);
                report.WriteLine("BUILDING ENVELOPE SUMMARY");
                report.WriteLine("----------------------------------------");
                report.WriteLine("{0,-23}{1,9}", "Exterior walls", building.Walls.Count);
                report.WriteLine("{0,-23}{1,9}", "Windows", windows);
                report.WriteLine("{0,-23}{1,9}", "Opaque doors", doors);
                report.WriteLine();
                report.WriteLine("{0,-23}{1,9:F2} m\u00B2", "Gross wall area", summary.GrossWallArea);
                report.WriteLine("{0,-23}{1,9:F2} m\u00B2", "Total glazing area", summary.TotalGlazingArea);
                report.WriteLine("{0,-23}{1,9:F2} m\u00B2", "Total opaque door area", summary.TotalOpaqueDoorArea);
                report.WriteLine("{0,-23}{1,9:F2} m\u00B2", "Total opening area", summary.TotalOpeningArea);
                report.WriteLine();
                report.WriteLine("{0,-23}{1,9:F2} %", "FDWR", summary.FDWR * 100);
                report.WriteLine("{0,-23}{1,9:F2}", "Weighted SHGC", summary.WeightedSHGC);
                report.WriteLine();
                report.WriteLine("OPENING DISTRIBUTION");
                report.WriteLine("----------------------------------------");
                report.WriteLine("{0,-13}{1,9}{2,9}", "Orientation", "Glazing", "Doors");
                foreach (var orientation in new[] { Orientation.North, Orientation.South, Orientation.East, Orientation.West })
                {
                    report.WriteLine("{0,-13}{1,9:F2}{2,9:F2}", orientation,
                        summary.GlazingAreaByOrientation[orientation],
                        summary.DoorAreaByOrientation[orientation]);
                }

                Console.WriteLine(report.ToString());
                File.WriteAllText(Path.ChangeExtension(idfPath, "EnvelopeSummary.txt"),
                    report.ToString(), System.Text.Encoding.UTF8);

            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.ToString());
            }
        }
    }

    public abstract class Surface
    {
        public string Name { get; set; }
        public double Area { get; set; }
        public List<Point3D> Vertices { get; private set; }

        protected Surface(IdfObject surfaceObject)
        {
            this.Name = surfaceObject["Name"].Value;
            this.Vertices = ExtractVertices(surfaceObject);
            this.Area = CalculateArea();
        }
        private List<Point3D> ExtractVertices(IdfObject surfaceObject)
        {
            List<Point3D> vertices = new List<Point3D>();

            int numberOfVertices = (int)surfaceObject["Number of Vertices"].Number;

            for (int i = 1; i <= numberOfVertices; i++)
            {
                double x = surfaceObject["Vertex " + i + " X-coordinate"].Number;
                double y = surfaceObject["Vertex " + i + " Y-coordinate"].Number;
                double z = surfaceObject["Vertex " + i + " Z-coordinate"].Number;

                Point3D point = new Point3D(x, y, z);

                vertices.Add(point);
            }

            return vertices;
        }
        private double CalculateArea()
        {
            EpNet.Helpers.Geometry geometry = new EpNet.Helpers.Geometry(this.Vertices);

            return geometry.Area();
        }
    }

    public class Wall : Surface
    {
        public string Zone { get; set; }
        public double Azimuth { get; private set; }
        public Orientation OrientationWall { get; private set; }
        public List<Opening> Openings { get; set; }
        public bool IsRectangular { get; set; }
        public Point3D Origin { get; set; }
        public Point3D HorizontalUnitVector { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public Wall(IdfObject surfaceObject) : base(surfaceObject)
        {
            Zone = surfaceObject["Zone Name"].Value;
            Azimuth = CalculateAzimuth();
            DefineOrientation();
            Openings = new List<Opening>();
            VerifyIsRectangular();
        }
        private double CalculateAzimuth()
        {
            double normalX = 0;
            double normalY = 0;

            for (int i = 0; i < Vertices.Count; i++)
            {
                Point3D current = Vertices[i];
                Point3D next = Vertices[(i + 1) % Vertices.Count];

                normalX += (current.Y - next.Y) * (current.Z + next.Z);
                normalY += (current.Z - next.Z) * (current.X + next.X);
            }

            double azimuth = Math.Atan2(normalX, normalY) * 180.0 / Math.PI;

            if (azimuth < 0)
            {
                azimuth += 360;
            }

            return azimuth;
        }
        private void DefineOrientation()
        {
            if (this.Azimuth >= 0 && this.Azimuth < 45)
            {
                this.OrientationWall = Orientation.North;
            }
            else if (this.Azimuth >= 45 && this.Azimuth < 135)
            {
                this.OrientationWall = Orientation.East;
            }
            else if (this.Azimuth >= 135 && this.Azimuth < 225)
            {
                this.OrientationWall = Orientation.South;
            }
            else if (this.Azimuth >= 225 && this.Azimuth < 315)
            {
                this.OrientationWall = Orientation.West;
            }
            else if (this.Azimuth >= 315 && this.Azimuth <= 360)
            {
                this.OrientationWall = Orientation.North;
            }
        }
        public void AddOpening(Opening opening)
        {
            this.Openings.Add(opening);
        }
        private void VerifyIsRectangular()
        {
            if (this.Vertices.Count != 4)
            {
                this.IsRectangular = false;
                return;
            }

            Point3D[] unitEdgeVectors = new Point3D[4];

            for ( int i = 0; i < 4; i++ )
            {
                unitEdgeVectors[i] = this.Vertices[(i + 1) % 4] - this.Vertices[i];
                double length = Math.Sqrt(unitEdgeVectors[i].X * unitEdgeVectors[i].X + unitEdgeVectors[i].Y * unitEdgeVectors[i].Y + unitEdgeVectors[i].Z * unitEdgeVectors[i].Z);

                if (length < 0.000001)
                {
                    this.IsRectangular = false;
                    return;
                }

                unitEdgeVectors[i].X /= length;
                unitEdgeVectors[i].Y /= length;
                unitEdgeVectors[i].Z /= length;
            }

            double dotProduct = 0;

            for ( int i = 0; i < 4; i++ )
            {
                dotProduct = (unitEdgeVectors[(i + 1) % 4].X * unitEdgeVectors[i].X) + (unitEdgeVectors[(i + 1) % 4].Y * unitEdgeVectors[i].Y) + (unitEdgeVectors[(i + 1) % 4].Z * unitEdgeVectors[i].Z);

                if (Math.Abs(dotProduct) > 0.00001)
                {
                    this.IsRectangular = false;
                    return;
                }
            }
            this.IsRectangular = true;
        }
        public void CalculateOriginAndDimensions()
        {
            if (IsRectangular)
            {
                double zMin = Math.Min(Math.Min(this.Vertices[0].Z, this.Vertices[1].Z), this.Vertices[2].Z);
                double zMax = Math.Max(Math.Max(this.Vertices[0].Z, this.Vertices[1].Z), this.Vertices[2].Z);

                this.Height = zMax - zMin;

                int indexOrigin = -1;

                for ( int i = 0; i < this.Vertices.Count; i++)
                {
                    double z1 = this.Vertices[i].Z;
                    double z2 = this.Vertices[(i + 1) % 4].Z;

                    if ((z1 == z2) && (z1 == zMin))
                    {
                        this.Origin = this.Vertices[i];
                        indexOrigin = i;
                        break;
                    }
                }
                Point3D horizontalVector = Vertices[(indexOrigin + 1) % 4] - Origin;

                this.Width = Math.Sqrt(horizontalVector.X * horizontalVector.X + horizontalVector.Y * horizontalVector.Y);

                this.HorizontalUnitVector = new Point3D(horizontalVector.X / this.Width, horizontalVector.Y / this.Width, 0);     
            }
        }
    }
    public class Opening : Surface
    {
        public string BuildingSurfaceName { get; private set; }
        public string SurfaceType { get; private set; }
        public string ConstructionName { get; private set; }
        public string SimpleGlazingSystem { get; private set; }
        public double Multiplier { get; private set; }
        public double TotalArea
        {
            get { return Area * Multiplier; }
        }
        public Opening(IdfObject surfaceObject, Dictionary<string, IdfObject> constructionsByName) : base(surfaceObject)
        {
            this.BuildingSurfaceName = surfaceObject["Building Surface Name"].Value;
            this.SurfaceType = surfaceObject["Surface Type"].Value;
            this.ConstructionName = surfaceObject["Construction Name"].Value;
            this.Multiplier = surfaceObject["Multiplier"].Number;
            if (this.SurfaceType == "Window")
            {
                this.SimpleGlazingSystem = constructionsByName[this.ConstructionName]["Outside Layer"].Value;
            }
            else if (this.SurfaceType == "Door")
            {
                this.SimpleGlazingSystem = "None";
            }
        }
    }
    public enum Orientation
    {
        North,
        South,
        East,
        West
    }
    public class GlazingSystem
    {
        public string Name { get; private set; }
        public double UValue { get; private set; }
        public double SHGC { get; private set; }
        public double VT { get; private set; }
        public GlazingSystem(IdfObject simpleGlazingObject)
        {
            Name = simpleGlazingObject["Name"].Value;
            UValue = simpleGlazingObject["U-Factor"].Number;
            SHGC = simpleGlazingObject["Solar Heat Gain Coefficient"].Number;
            VT = simpleGlazingObject["Visible Transmittance"].Number;
        }

    }
    public class Building
    {
        public Dictionary<string, Wall> Walls { get; set; }
        public Dictionary<string, GlazingSystem> GlazingTypes { get; set; }
        public BuildingSummary Summary { get; set; }
        public Building()
        {
            Walls = new Dictionary<string, Wall>();
            GlazingTypes = new Dictionary<string, GlazingSystem>();
            Summary = new BuildingSummary();
        }
        public void AddWall(Wall wall)
        {
            Walls[wall.Name] = wall;
            Summary.AccumulateWallArea(wall.Area);
        }
        public void AddGlazingType(GlazingSystem glazingType)
        {
            GlazingTypes[glazingType.Name] = glazingType;
        }
        public void AssignOpeningToWall(Opening opening)
        {
            Wall wall;
            GlazingSystem glazingType;

            if (Walls.TryGetValue(opening.BuildingSurfaceName, out wall))
            {
                wall.AddOpening(opening);

                GlazingTypes.TryGetValue(opening.SimpleGlazingSystem, out glazingType);

                Summary.AccumulateOpening(opening, wall.OrientationWall, glazingType);
            }
        }
    }

    public class BuildingSummary
    {
        public double GrossWallArea { get; private set; }
        public double TotalGlazingArea
        {
            get { return GlazingAreaByOrientation.Values.Sum(); }
        }
        public double TotalOpaqueDoorArea
        {
            get { return DoorAreaByOrientation.Values.Sum(); }
        }
        public double TotalOpeningArea
        {
            get { return TotalGlazingArea + TotalOpaqueDoorArea; }
        }
        public double WeightedSHGCSum { get; private set; }
        public double WeightedSHGC
        {
            get { return WeightedSHGCSum / TotalGlazingArea; }
        }
        public double FDWR
        {
            get { return TotalOpeningArea / GrossWallArea; }
        }
        public Dictionary<Orientation, double> GlazingAreaByOrientation { get; private set; }
        public Dictionary<Orientation, double> DoorAreaByOrientation { get; private set; }
        public Dictionary<string, double> GlazingAreaBySystem { get; private set; }
        public BuildingSummary()
        {
            GlazingAreaByOrientation = new Dictionary<Orientation, double> { };
            DoorAreaByOrientation = new Dictionary<Orientation, double>() { };
            GlazingAreaBySystem = new Dictionary<string, double> { };

            foreach (Orientation orientation in Enum.GetValues(typeof(Orientation)))
            {
                GlazingAreaByOrientation.Add(orientation, 0);
                DoorAreaByOrientation.Add(orientation, 0);
            }
        }

        public void AccumulateWallArea(double area)
        {
            GrossWallArea += area;
        }
        public void AccumulateOpening(Opening opening, Orientation orientation, GlazingSystem glazingType)
        {
            if (opening.SurfaceType == "Window")
            {
                AccumulateGlazingArea(opening.TotalArea, orientation, glazingType);
                AccumulateWeightedSHGC(opening.TotalArea, glazingType);
            }
            else if (opening.SurfaceType == "Door")
            {
                AccumulateOpaqueDoorArea(opening.TotalArea, orientation);
            }
        }
        private void AccumulateGlazingArea(double area, Orientation orientation, GlazingSystem glazingType)
        {
            double currentArea;
            GlazingAreaBySystem.TryGetValue(glazingType.Name, out currentArea);
            GlazingAreaBySystem[glazingType.Name] = currentArea + area;
            GlazingAreaByOrientation[orientation] += area;
        }
        private void AccumulateOpaqueDoorArea(double area, Orientation orientation)
        {
            DoorAreaByOrientation[orientation] += area;
        }
        private void AccumulateWeightedSHGC(double area, GlazingSystem glazingType)
        {
            WeightedSHGCSum += area * glazingType.SHGC;
        }
    }
    public class BuildingExtractor
    {
        private readonly IdfReader idf;

        public BuildingExtractor(IdfReader idf)
        {
            this.idf = idf;
        }

        public Building ExtractBuilding()
        {
            Building building = new Building();
            ExtractExteriorWalls(building);
            ExtractGlazingConstructions(building);
            ExtractOpenings(building);
            return building;
        }

        private void ExtractGlazingConstructions(Building building)
        {
            List<IdfObject> glazingTypes = this.idf["WindowMaterial:SimpleGlazingSystem"];

            foreach (IdfObject glazingType in glazingTypes)
            {
                building.AddGlazingType(new GlazingSystem(glazingType));
            }
        }

        private void ExtractExteriorWalls(Building building)
        {
            List<IdfObject> buildingSurfaces = this.idf["BuildingSurface:Detailed"];

            foreach (IdfObject surface in buildingSurfaces)
            {
                if (surface["Surface Type"].Value == "Wall" && surface["Outside Boundary Condition"].Value == "Outdoors")
                {
                    building.AddWall(new Wall(surface));
                }
            }
        }
        private void ExtractOpenings(Building building)
        {
            List<IdfObject> fenestrationSurfaces = this.idf["FenestrationSurface:Detailed"];
            Dictionary<string, IdfObject> constructionsByName = this.idf["Construction"].ToDictionary(x => x["Name"].Value, x => x);

            foreach (IdfObject surface in fenestrationSurfaces)
            {
                building.AssignOpeningToWall(new Opening(surface, constructionsByName));
            }
        }
    }
    public class NECBCalculator
    {
        private Building ProposedBuilding { get; set; }
        private int HDD {  get;  set; }
        public double MaxFDWR {  get; private set; }
        public double AdjustmentFactor { get; private set; }
        public Dictionary<Orientation, double> AdjustedGlazingAreaByOrientation { get; private set; }
        public Dictionary<Orientation, double> AdjustedDoorAreaByOrientation { get; private set; }
        public Dictionary<Orientation, double> AditionalGlazingAreaByOrientation { get; set; }
        public Dictionary<Orientation, double> AditionalDoorAreaByOrientation { get; set; }
        public NECBCalculator(Building proposedBuilding, int hdd)
        {
            ProposedBuilding = proposedBuilding;
            HDD = hdd;
            CalculateMaximumFDWR();
            CalculateAdjustmentFactor();
            AdjustGlazingAreaByOrientation();
            AdjustDoorAreaByOrientation();
        }
        private void CalculateMaximumFDWR()
        {
            if (this.HDD <= 4000)
            {
                this.MaxFDWR = 0.4;
            }
            else if (this.HDD > 4000 && this.HDD < 7000)
            {
                this.MaxFDWR = (2000 - 0.2 * this.HDD) / 3000;
            }
            else
            {
                this.MaxFDWR = 0.2;
            }
        }
        private void CalculateAdjustmentFactor()
        {
            this.AdjustmentFactor = this.MaxFDWR / ProposedBuilding.Summary.FDWR;
        }
        private void AdjustGlazingAreaByOrientation()
        {
            this.AdjustedGlazingAreaByOrientation = new Dictionary<Orientation, double>();
            this.AditionalGlazingAreaByOrientation = new Dictionary<Orientation, double>();

            foreach (Orientation orientation in ProposedBuilding.Summary.GlazingAreaByOrientation.Keys)
            {
                this.AdjustedGlazingAreaByOrientation[orientation] = ProposedBuilding.Summary.GlazingAreaByOrientation[orientation] * this.AdjustmentFactor;
                this.AditionalGlazingAreaByOrientation[orientation] = this.AdjustedGlazingAreaByOrientation[orientation] - ProposedBuilding.Summary.GlazingAreaByOrientation[orientation];
            }
        }
        private void AdjustDoorAreaByOrientation()
        {
            this.AdjustedDoorAreaByOrientation = new Dictionary<Orientation, double>();
            this.AditionalDoorAreaByOrientation = new Dictionary<Orientation, double>();

            foreach (Orientation orientation in ProposedBuilding.Summary.DoorAreaByOrientation.Keys)
            {
                this.AdjustedDoorAreaByOrientation[orientation] = ProposedBuilding.Summary.DoorAreaByOrientation[orientation] * this.AdjustmentFactor;
                this.AditionalDoorAreaByOrientation[orientation] = this.AdjustedDoorAreaByOrientation[orientation] - ProposedBuilding.Summary.DoorAreaByOrientation[orientation];
            }
        }
    }
}

