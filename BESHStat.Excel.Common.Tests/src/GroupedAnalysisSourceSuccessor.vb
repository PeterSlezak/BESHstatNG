Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json.Nodes

' Finite prospective source edges, separate from the immutable three-stage predecessor.
' Every edge keeps a pinned predecessor and successor.
Friend NotInheritable Class GroupedAnalysisSourceSuccessor
    Friend Const ManifestPath As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/descriptive-successor.v1.json"
    Friend Const ManifestHash As String = "f7bcec43a5238bb091e9c37b46c95969e3682451c0c73215c89cec4ace7c0a43"
    Friend Const SnapshotPath As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/SpreadsheetAnalysisContracts.descriptive-successor.txt"
    Friend Const PredecessorHash As String = "1a325a04adf72d1909429e23806b9d7b9d4096e82128e6ede1a7b3f147437edf"
    Friend Const SuccessorHash As String = "5d358a2ad7c16b6cbc8b1b472dbe72fd0ff61f2e82d9efe1607e53e39e4cbbb3"
    Private Const OutlierSuccessorHash As String = "98f8e9ac274719fc0a35a02ae65470f3908fe65b2292e4a677afdfdbaca026e4"
    Private Const VarianceSymmetrySuccessorHash As String = "b779f1e7e940089584e1e330fb4448f3a4cac8fdd1cddee2fe1b97ed6c26ea57"
    Private Const PairedTTestSuccessorHash As String = "76b092db0fbc06a9ee1640421beba8a3a1ab08dd1643de88278adfdb2c3d10d8"
    Private Const AnovaCorrectedHash As String = "b1be2b3648efedff2b99d1508277cd12c074120c5859405c74a263dc8ac9a40e"
    Private Const AnovaDnSuccessorHash As String = "8204f0205767d6be4679a24d42fa32f1121b4f70c3419d0dc656009633fcf21b"
    Friend Const AncovaMember As String = "        Ancova = 69" & vbLf
    Friend Shared Function AppendFactorEnum(predecessor As Byte()) As Byte()
        Return AppendPinnedEnum(predecessor, "        HierarchicalClustering = 66" & vbLf, "        FactorAnalysis = 67" & vbLf,
            "c100abe9af8789564ec44fe03824482dc380a3ab67f83ed674caaaf263357c84",
            "4392c1ecb24e222ccbb142f7c93d01d0d617e6fae46c94a874cb599ecdc591da")
    End Function

    Friend Shared Function AppendDiscriminantEnum(predecessor As Byte()) As Byte()
        Return AppendPinnedEnum(predecessor, "        FactorAnalysis = 67" & vbLf, "        DiscriminantAnalysis = 68" & vbLf,
            "4392c1ecb24e222ccbb142f7c93d01d0d617e6fae46c94a874cb599ecdc591da",
            "47e711a87c8241216132cb14929493ad87068528ac85ac70e59fa2f0e067ad9a")
    End Function

    Friend Shared Function AppendAncovaEnum(predecessor As Byte()) As Byte()
        Return AppendPinnedEnum(predecessor, "        DiscriminantAnalysis = 68" & vbLf, AncovaMember,
            "47e711a87c8241216132cb14929493ad87068528ac85ac70e59fa2f0e067ad9a",
            "0e4bf7d6a27b528f76c328e4c48a9c3f342e3ea39510ad0bee6c09c2b71e9562")
    End Function

    ' The intervening Phase 09 publication appends exactly these three identities.
    Friend Shared Function AppendPhase09Enums(predecessor As Byte()) As Byte()
        Const additions As String = "        ControlCharts = 70" & vbLf &
            "        MultivariateControlCharts = 71" & vbLf & "        PropensityScoreMatching = 72" & vbLf
        Return AppendPinnedEnum(predecessor, AncovaMember, additions,
            "0e4bf7d6a27b528f76c328e4c48a9c3f342e3ea39510ad0bee6c09c2b71e9562",
            "3b7999f8edcc7fc01d2f508ac78e0333520cacbaa43281198739a3eb5398325a")
    End Function

    Private Shared Function AppendPinnedEnum(predecessor As Byte(), former As String, member As String,
                                             beforeHash As String, afterHash As String) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = beforeHash, "Retain the exact enum predecessor: " & former.Trim())
        Dim boundary = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact enum boundary: " & former.Trim())
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, member))
        Require(Hash(successor) = afterHash, "Exact enum-only successor: " & member.Trim())
        Return successor
    End Function
    Friend Shared Function ReadManifest() As Byte()
        Return File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), ManifestPath))
    End Function
    Friend Shared Function Resolve(relative As String, predecessor As Byte()) As Byte()
        If relative <> GroupedAnalysisSourceLineage.ContractsPath Then
            Require(relative = GroupedAnalysisSourceLineage.AnovaPath OrElse relative = GroupedAnalysisSourceLineage.KruskalPath, "Finite source successor path")
            Dim historical = GroupedAnalysisSourceLineage.ValidateRegistry(GroupedAnalysisSourceLineage.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot)
            Require(predecessor IsNot Nothing AndAlso predecessor.SequenceEqual(historical(relative)), "Untouched source must retain its exact corrected stage")
            If relative = GroupedAnalysisSourceLineage.AnovaPath Then Return AppendAnovaClassicalResidual(predecessor)
            Return ApplyKruskalPostHocService(predecessor)
        End If
        Return ApplyKruskalPostHocOptions(AppendPhase09Enums(ResolveAncovaContracts(predecessor)))
    End Function

    Friend Shared Function ResolveAncovaContracts(predecessor As Byte()) As Byte()
        Dim relative = GroupedAnalysisSourceLineage.ContractsPath
        Dim descriptive = ValidateRegistry(ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot, predecessor)
        Dim unpaired = UnpairedAnalysisSourceSuccessor.Resolve(relative, descriptive)
        Dim mannWhitney = MannWhitneySourceSuccessor.Resolve(relative, unpaired)
        Dim normality = AppendNormalityEnum(mannWhitney)
        Dim agreement = AppendAgreementEnums(AppendCategoricalEnums(AppendBlockedEnums(AppendWilcoxonEnum(AppendSpearmanEnum(AppendPairedTTestEnum(AppendVarianceSymmetryEnums(AppendOutlierEnum(normality))))))))
        Dim omnibus = AppendBlockedOmnibusEnums(AppendPairedRankEnums(AppendAdvancedSizingEnums(AppendKappaLinEnums(AppendDemingBlandAltmanEnums(AppendSampleSizeEnums(agreement))))))
        Dim nb2 = AppendNegativeBinomial2Enum(AppendGaussianIdentityEnum(AppendCategoricalLogitEnums(AppendGeeEnum(AppendPoissonLogEnum(AppendLinearModelEnum(omnibus))))))
        Dim mmrm = AppendMmrmEnum(AppendCoxEnum(AppendSurvivalEnums(AppendZipEnum(AppendGammaGlmEnum(AppendBinomialGlmEnum(nb2))))))
        Dim distribution = AppendDistributionEnums(AppendCompetingRiskEnums(AppendLmmEnum(mmrm)))
        Dim multivariate = AppendMultivariateEnums(AppendDistributionCurveEnums(distribution))
        Dim clustering = AppendClusteringEnums(AppendCorrespondenceEnums(multivariate))
        Return AppendAncovaEnum(AppendDiscriminantEnum(AppendFactorEnum(clustering)))
    End Function

    ' Exact, scoped source identity edges for the existing KW handler and KW options.
    ' The unchanged numerical fixtures still compare against their original admitted observations.
    Private Const KruskalSnapshotDirectory As String = "BESHStat.Excel.Common.Tests/TestData/SourceProvenance/GroupedAnalysis/"

    Private Shared Function ApplyKruskalPostHocService(predecessor As Byte()) As Byte()
        Require(Hash(predecessor) = "e1ddcde8d41039d55a15bb62e375c2ff8b22bd08ae8cd170b00e8069a5c94da7",
                "Exact Kruskal-Wallis service before post hoc selection")
        Dim successor = GroupedAnalysisSourceLineage.ReadSnapshot(KruskalSnapshotDirectory & "KruskalWallisApplicationService.post-hoc.txt")
        Require(Hash(successor) = "ebe3db59650422175e79b16802c2441b1ab6661077eb40b53566f237558d5d10",
                "Exact Kruskal-Wallis post hoc service")
        Return successor
    End Function

    Friend Shared Function ApplyKruskalPostHocOptions(predecessor As Byte()) As Byte()
        Require(Hash(predecessor) = "3b7999f8edcc7fc01d2f508ac78e0333520cacbaa43281198739a3eb5398325a",
                "Exact Phase 09 contracts before Kruskal-Wallis post hoc options")
        Dim source = Encoding.UTF8.GetString(predecessor)
        Dim first = source.IndexOf("    ''' <summary>" & vbLf & "    ''' Options for the Kruskal-Wallis workflow.", StringComparison.Ordinal)
        Dim last = source.IndexOf("    ''' <summary>" & vbLf & "    ''' Generic request crossing", StringComparison.Ordinal)
        Require(first >= 0 AndAlso last > first, "Kruskal-Wallis options replacement bounds")
        Dim fragment = GroupedAnalysisSourceLineage.ReadSnapshot(KruskalSnapshotDirectory & "KruskalWallisAnalysisOptions.post-hoc.txt")
        Dim successor = Encoding.UTF8.GetBytes(source.Remove(first, last - first).Insert(first, Encoding.UTF8.GetString(fragment) & vbLf))
        Require(Hash(successor) = "a60108e28fb969d415261c15c5597de2971abc027ddf9d12d1abe93027f365e7",
                "Exact contracts with only Kruskal-Wallis post hoc options changed")
        Return successor
    End Function

    ' The two source edits in 7c54296e7a4a78fbbdd6d24a9d9f38589907787a.
    Private Shared Function AppendAnovaClassicalResidual(predecessor As Byte()) As Byte()
        Require(Hash(predecessor) = AnovaCorrectedHash, "Exact corrected One-Way ANOVA source before DN1–DN9")
        Const tableProperty As String = "        Public ReadOnly Property Table As Global.BESHStatNG.Core.ResultTableOutputModel" & vbLf
        Const residualMembers As String =
            "        Friend Property ClassicalResidual As (DegreesOfFreedom As Double, MeanSquareError As Double)?" & vbLf & vbLf &
            "        Friend Function GetClassicalResidual() As (DegreesOfFreedom As Double, MeanSquareError As Double)" & vbLf &
            "            If ClassicalResidual.HasValue Then Return ClassicalResidual.Value" & vbLf & vbLf &
            "            ' Public result constructors also accept a caller-supplied ANOVA table." & vbLf &
            "            Dim primary = Table, cells = primary.Values" & vbLf &
            "            Dim row = primary.TitleRows + primary.HeaderTopRows + 1" & vbLf &
            "            Return (Convert.ToDouble(cells(row, primary.HeaderLeftColumns + 1), CultureInfo.InvariantCulture)," & vbLf &
            "                    Convert.ToDouble(cells(row, primary.HeaderLeftColumns + 2), CultureInfo.InvariantCulture))" & vbLf &
            "        End Function" & vbLf & vbLf
        Const plotArguments As String =
            "                model.FisherLSDPlotData," & vbLf &
            "                model.BonferroniPlotData," & vbLf &
            "                model.TukeyKramerPlotData," & vbLf &
            "                model.GamesHowellPlotData)"
        Const workflow As String =
            "            Dim workflow As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, safeOptions.Dunnett, safeOptions.HsuMcb," & vbLf
        Const residualInitializer As String = " With {" & vbLf &
            "                    .ClassicalResidual = model.ClassicalResidual" & vbLf &
            "                }"

        Dim utf8 As New UTF8Encoding(encoderShouldEmitUTF8Identifier:=False, throwOnInvalidBytes:=True)
        Dim source = utf8.GetString(predecessor)
        Require(source.Length > 0 AndAlso source(0) <> Convert.ToChar(&HFEFF) AndAlso
            Not source.Contains(vbCr, StringComparison.Ordinal) AndAlso source.EndsWith(vbLf, StringComparison.Ordinal),
            "Canonical One-Way ANOVA source bytes")
        source = ReplaceUniqueAnovaAnchor(source, tableProperty, residualMembers & tableProperty)
        source = ReplaceUniqueAnovaAnchor(source, plotArguments & vbLf & workflow, plotArguments & residualInitializer & vbLf & workflow)
        Dim successor = utf8.GetBytes(source)
        Require(Hash(successor) = AnovaDnSuccessorHash, "Exact approved One-Way ANOVA DN1–DN9 source")
        Return successor
    End Function

    Private Shared Function ReplaceUniqueAnovaAnchor(source As String, anchor As String, replacement As String) As String
        Dim start = source.IndexOf(anchor, StringComparison.Ordinal)
        Require(start >= 0 AndAlso start = source.LastIndexOf(anchor, StringComparison.Ordinal), "Exact unique One-Way ANOVA source anchor")
        Return source.Remove(start, anchor.Length).Insert(start, replacement)
    End Function

    Friend Shared Function AppendClusteringEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "32fd5f9b366527c4d8f4512c142a6c3f46435f094d0e4eeb281c741e85e431bc",
                "Retain the exact integrated 08.02 correspondence predecessor")
        Const former As String = "        MultipleCorrespondenceAnalysis = 64" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        KMeans = 65" & vbLf & "        HierarchicalClustering = 66" & vbLf))
        Require(Hash(successor) = "c100abe9af8789564ec44fe03824482dc380a3ab67f83ed674caaaf263357c84",
                "Exact 08.03 clustering enum-only successor")
        Return successor
    End Function

    Friend Shared Function AppendCorrespondenceEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "96d21d67fab01a0c5df41a012bdba1c65e2465d619ab50465cfb7c83a1391320",
                "Retain the exact integrated 08.01 multivariate predecessor")
        Const former As String = "        Hotelling = 62" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        CorrespondenceAnalysis = 63" & vbLf & "        MultipleCorrespondenceAnalysis = 64" & vbLf))
        Require(Hash(successor) = "32fd5f9b366527c4d8f4512c142a6c3f46435f094d0e4eeb281c741e85e431bc",
                "Exact 08.02 correspondence enum-only successor")
        Return successor
    End Function

    Friend Shared Function AppendMultivariateEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "9885a61cf14d00e80e92851eb19c5e5f80d658126c9b74afe3771ee676e7f1fc",
                "Retain the exact integrated distribution curve predecessor")
        Const former As String = "        NormalPlot = 60" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        Pca = 61" & vbLf & "        Hotelling = 62" & vbLf))
        Require(Hash(successor) = "96d21d67fab01a0c5df41a012bdba1c65e2465d619ab50465cfb7c83a1391320",
                "Exact multivariate enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendDistributionCurveEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "f7adb47cd71fc4fd331bddb7222081f9f4b916c58cd4e3fb57a56d4c214747dc",
                "Retain the exact integrated distribution predecessor")
        Const former As String = "        ViolinPlot = 57" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        CumulativeDistributionPlot = 58" & vbLf & "        RocCurve = 59" & vbLf & "        NormalPlot = 60" & vbLf))
        Require(Hash(successor) = "9885a61cf14d00e80e92851eb19c5e5f80d658126c9b74afe3771ee676e7f1fc", "Exact distribution curve enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendDistributionEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "3950b956f6fb661a8b5d0ca66448a36f5587fee983a0107d85ddf0c41aedacd2",
                "Retain the exact integrated competing-risk predecessor")
        Const former As String = "        FineGray = 53" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Const additions As String = "        Histogram = 54" & vbLf & "        CategoricalHistogram = 55" & vbLf &
            "        BoxAndWhiskers = 56" & vbLf & "        ViolinPlot = 57" & vbLf
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, additions))
        Require(Hash(successor) = "f7adb47cd71fc4fd331bddb7222081f9f4b916c58cd4e3fb57a56d4c214747dc", "Exact distribution enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendCompetingRiskEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "e99eb5b60ab4182c0136962980c8aa1a7234cc8b66f77db8cd089a8bbdf8d797",
                "Retain the exact integrated LMM predecessor")
        Const former As String = "        Lmm = 51" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        AalenJohansen = 52" & vbLf & "        FineGray = 53" & vbLf))
        Require(Hash(successor) = "3950b956f6fb661a8b5d0ca66448a36f5587fee983a0107d85ddf0c41aedacd2",
                "Exact competing-risk enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendLmmEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "356276053713a2a18c70d333d749fd105dbd3a0c4bada6e12457f2faffdacaa2",
                "Retain the exact integrated MMRM predecessor")
        Const former As String = "        Mmrm = 50" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        Lmm = 51" & vbLf))
        Require(Hash(successor) = "e99eb5b60ab4182c0136962980c8aa1a7234cc8b66f77db8cd089a8bbdf8d797", "Exact LMM enum successor")
        Return successor
    End Function
    Friend Shared Function AppendMmrmEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "0f1d1f8448017ce87f38ada95f9c324e79d2a8c1da4597bab160b6c327f047bc",
                "Retain the exact integrated Cox predecessor")
        Const former As String = "        CoxPh = 49" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        Mmrm = 50" & vbLf))
        Require(Hash(successor) = "356276053713a2a18c70d333d749fd105dbd3a0c4bada6e12457f2faffdacaa2", "Exact MMRM enum successor")
        Return successor
    End Function
    Friend Shared Function AppendCoxEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "6c351c046377ad18b724f734a46c1c6bffb141bc4ee349a1db41d2d51dc9f9d7",
                "Retain the exact integrated survival predecessor")
        Const former As String = "        SurvivalLogRank = 48" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        CoxPh = 49" & vbLf))
        Require(Hash(successor) = "0f1d1f8448017ce87f38ada95f9c324e79d2a8c1da4597bab160b6c327f047bc", "Exact Cox enum successor")
        Return successor
    End Function
    Friend Shared Function AppendSurvivalEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "20d5becab0889e879eb004b885cedd8ea00c93db78c5870b66009b1e89e762fa",
                "Retain the exact integrated ZIP predecessor")
        Const former As String = "        ZeroInflatedPoisson = 46" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim newMembers = "        KaplanMeier = 47" & vbLf & "        SurvivalLogRank = 48" & vbLf
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, newMembers))
        Require(Hash(successor) = "6c351c046377ad18b724f734a46c1c6bffb141bc4ee349a1db41d2d51dc9f9d7", "Exact survival enum successor")
        Return successor
    End Function
    Friend Shared Function AppendZipEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "eef5695d713fd35f5b4656ecb982c270be3a61479824cd5c30b1eae18920a7d9",
                "Retain the exact integrated Gamma GLM predecessor")
        Const former As String = "        GammaGlm = 45" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        ZeroInflatedPoisson = 46" & vbLf))
        Require(Hash(successor) = "20d5becab0889e879eb004b885cedd8ea00c93db78c5870b66009b1e89e762fa", "Exact ZIP enum successor")
        Return successor
    End Function

    Friend Shared Function AppendGammaGlmEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "7c1a0c47de75265641cdebe081e7835c94a57589566a8c8aff7eb5bdabc03e35",
                "Retain the exact integrated Binomial GLM predecessor")
        Const former As String = "        BinomialGlm = 44" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        GammaGlm = 45" & vbLf))
        Require(Hash(successor) = "eef5695d713fd35f5b4656ecb982c270be3a61479824cd5c30b1eae18920a7d9", "Exact Gamma GLM enum successor")
        Return successor
    End Function
    Friend Shared Function AppendBinomialGlmEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "a9ed69dcd24137ee64cfd12bd042cfbe413c2353a6ab7fca1c624ca6e6424ee4",
                "Retain the exact integrated NB2 predecessor")
        Const former As String = "        NegativeBinomial2 = 43" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        BinomialGlm = 44" & vbLf))
        Require(Hash(successor) = "7c1a0c47de75265641cdebe081e7835c94a57589566a8c8aff7eb5bdabc03e35", "Exact Binomial GLM enum successor")
        Return successor
    End Function
    Friend Shared Function AppendNegativeBinomial2Enum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "b562eec4514bc1838e97dd9bbc15f77336dcefb5c0d5d267295ddda39ea08a27",
                "Retain the exact integrated Gaussian identity predecessor")
        Const former As String = "        GaussianIdentity = 42" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        NegativeBinomial2 = 43" & vbLf))
        Require(Hash(successor) = "a9ed69dcd24137ee64cfd12bd042cfbe413c2353a6ab7fca1c624ca6e6424ee4", "Exact estimated-dispersion NB2 enum successor")
        Return successor
    End Function
    Friend Shared Function AppendGaussianIdentityEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "f954dca3ef37f2b35b89aa5360f8e51e89b7c0decc2f9b0f686951823eece4b0",
                "Retain the exact integrated categorical logistic predecessor")
        Const former As String = "        OrdinalLogit = 41" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        GaussianIdentity = 42" & vbLf))
        Require(Hash(successor) = "b562eec4514bc1838e97dd9bbc15f77336dcefb5c0d5d267295ddda39ea08a27", "Exact Gaussian identity enum successor")
        Return successor
    End Function
    Friend Shared Function AppendCategoricalLogitEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "e6ac8c6d9268c3e5397e7338be68a9ad8dd064cbaac70e1944cd5c89d6b13710",
                "Retain the exact integrated GEE predecessor")
        Const former As String = "        Gee = 39" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        MultinomialLogit = 40" & vbLf & "        OrdinalLogit = 41" & vbLf))
        Require(Hash(successor) = "f954dca3ef37f2b35b89aa5360f8e51e89b7c0decc2f9b0f686951823eece4b0", "Exact categorical logistic enum successor")
        Return successor
    End Function
    Friend Shared Function AppendGeeEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "eb05680297e2fff0821f55c3563f2a0539644fbdcdbeeb84c1d387889abec318",
                "Retain the exact integrated Poisson/log predecessor")
        Const former As String = "        PoissonLog = 38" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        Gee = 39" & vbLf))
        Require(Hash(successor) = "e6ac8c6d9268c3e5397e7338be68a9ad8dd064cbaac70e1944cd5c89d6b13710", "Exact GEE enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendPoissonLogEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "f5412b781cf670cad7d0e69aebda05f75c16a75efbffb5c43cce2b7290f5e9d2",
                "Retain the exact integrated linear model predecessor")
        Const former As String = "        LinearModel = 37" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        PoissonLog = 38" & vbLf))
        Require(Hash(successor) = "eb05680297e2fff0821f55c3563f2a0539644fbdcdbeeb84c1d387889abec318", "Exact Poisson/log enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendLinearModelEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "f374f6da72dd9da2b1c4d01ede25382f9a1ece4ad0c3f27584f958eb1732ef9e",
                "Retain the exact integrated blocked omnibus predecessor")
        Const former As String = "        SkillingsMack = 36" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        LinearModel = 37" & vbLf))
        Require(Hash(successor) = "f5412b781cf670cad7d0e69aebda05f75c16a75efbffb5c43cce2b7290f5e9d2", "Exact linear model enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendBlockedOmnibusEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "9505f782356cde7ac24008dd1be0529d49fcc5c04c33bd17896d9a429da392f1",
                "Retain the exact integrated paired rank predecessor")
        Const former As String = "        TheilSenSimpleRegression = 34" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        CochranQ = 35" & vbLf & "        SkillingsMack = 36" & vbLf))
        Require(Hash(successor) = "f374f6da72dd9da2b1c4d01ede25382f9a1ece4ad0c3f27584f958eb1732ef9e", "Exact blocked omnibus enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendPairedRankEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "b2060c372426e4e4229acf9b71b1b3719c8d684b0567309fe13dfc540e8a1279",
                "Retain exact advanced sizing analysis predecessor")
        Const former As String = "        SampleSizeBlandAltman = 32" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        KendallRankCorrelation = 33" & vbLf & "        TheilSenSimpleRegression = 34" & vbLf))
        Require(Hash(successor) = "9505f782356cde7ac24008dd1be0529d49fcc5c04c33bd17896d9a429da392f1", "Exact paired rank enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendAdvancedSizingEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "fc86d5a97cabe70f1baa7a1a2a5aa5ce7899e4e0ae292d5a7f70437085194602",
                "Retain exact Kappa and Lin analysis predecessor")
        Const former As String = "        LinConcordance = 28" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        SampleSizeLogRank = 29" & vbLf & "        SampleSizeCox = 30" & vbLf &
            "        SampleSizeIcc = 31" & vbLf & "        SampleSizeBlandAltman = 32" & vbLf))
        Require(Hash(successor) = "b2060c372426e4e4229acf9b71b1b3719c8d684b0567309fe13dfc540e8a1279", "Exact advanced sizing enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendKappaLinEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "cfff0b38a5b0bed7cef475d956a0887c24baf34f5151bf244ed4941523c7c93f",
                "Retain exact Deming and Bland–Altman analysis predecessor")
        Const former As String = "        BlandAltman = 26" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        Kappa = 27" & vbLf & "        LinConcordance = 28" & vbLf))
        Require(Hash(successor) = "fc86d5a97cabe70f1baa7a1a2a5aa5ce7899e4e0ae292d5a7f70437085194602", "Exact Kappa and Lin enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendDemingBlandAltmanEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "5d1ba8a487da9b2adfcf7fc6ac33600e622b4726806dbaff859e64ee79640d97",
                "Retain exact sample-size analysis predecessor")
        Const former As String = "        SampleSizeIndependentProportions = 24" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length, "        Deming = 25" & vbLf & "        BlandAltman = 26" & vbLf))
        Require(Hash(successor) = "cfff0b38a5b0bed7cef475d956a0887c24baf34f5151bf244ed4941523c7c93f",
                "Exact Deming and Bland–Altman enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendSampleSizeEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "45618b9a39d1763a8754f88eb40872fd74b07841ce94aec183e786303b33f858",
                "Retain exact agreement analysis predecessor")
        Const former As String = "        Icc = 20" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        SampleSizePairedTTest = 21" & vbLf & "        SampleSizeUnpairedTTest = 22" & vbLf &
            "        SampleSizeSingleProportion = 23" & vbLf & "        SampleSizeIndependentProportions = 24" & vbLf))
        Require(Hash(successor) = "5d1ba8a487da9b2adfcf7fc6ac33600e622b4726806dbaff859e64ee79640d97", "Exact sample size enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendAgreementEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "3d6839f624b3ebc1aa9ea99fbbdfe8048763c9d7bc2bcb5d1a1dbfd977536e19",
                "Retain exact categorical-analysis predecessor")
        Const former As String = "        MantelHaenszel = 18" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        PassingBablok = 19" & vbLf & "        Icc = 20" & vbLf))
        Require(Hash(successor) = "45618b9a39d1763a8754f88eb40872fd74b07841ce94aec183e786303b33f858", "Exact agreement enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendCategoricalEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "17ca4a17980afc17a3870902c247cd622650dcc81d13136abafaf80328b93a68",
                "Retain exact blocked-analysis predecessor")
        Const former As String = "        Friedman = 14" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        TwoByTwoTable = 15" & vbLf & "        Proportions = 16" & vbLf &
            "        RxCTable = 17" & vbLf & "        MantelHaenszel = 18" & vbLf))
        Require(Hash(successor) = "3d6839f624b3ebc1aa9ea99fbbdfe8048763c9d7bc2bcb5d1a1dbfd977536e19", "Exact categorical enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendBlockedEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "a8c10e9f4e7261b265cc12627d1a5f79c24319a8d003146582ea95cfa3f6a032",
                "Retain exact Wilcoxon predecessor")
        Const former As String = "        WilcoxonSignedRank = 12" & vbLf
        Const boundary As String = former & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim position = prior.IndexOf(boundary, StringComparison.Ordinal)
        Require(position >= 0 AndAlso position = prior.LastIndexOf(boundary, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(position + former.Length,
            "        RepeatedMeasuresAnova = 13" & vbLf & "        Friedman = 14" & vbLf))
        Require(Hash(successor) = "17ca4a17980afc17a3870902c247cd622650dcc81d13136abafaf80328b93a68", "Exact blocked-analysis enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendWilcoxonEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "850435c254a522bfaf1483522e0481181461b8df9b86a3eb067670c1a8b376c4",
                "Retain exact Spearman predecessor")
        Const lastMember As String = vbLf & "        SpearmanRankCorrelation = 11" & vbLf
        Const enumTail As String = lastMember & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim offset = prior.IndexOf(enumTail, StringComparison.Ordinal)
        Require(offset >= 0 AndAlso offset = prior.LastIndexOf(enumTail, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(offset + lastMember.Length, "        WilcoxonSignedRank = 12" & vbLf))
        Require(Hash(successor) = "a8c10e9f4e7261b265cc12627d1a5f79c24319a8d003146582ea95cfa3f6a032", "Exact Wilcoxon enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendSpearmanEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = PairedTTestSuccessorHash,
                "Retain exact paired t-test predecessor")
        Const lastMember As String = vbLf & "        PairedTTest = 10" & vbLf
        Const enumTail As String = lastMember & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim offset = prior.IndexOf(enumTail, StringComparison.Ordinal)
        Require(offset >= 0 AndAlso offset = prior.LastIndexOf(enumTail, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(offset + lastMember.Length, "        SpearmanRankCorrelation = 11" & vbLf))
        Require(Hash(successor) = "850435c254a522bfaf1483522e0481181461b8df9b86a3eb067670c1a8b376c4", "Exact Spearman enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendPairedTTestEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = VarianceSymmetrySuccessorHash,
                "Retain exact variance and symmetry predecessor")
        Const lastMember As String = vbLf & "        Symmetry = 9" & vbLf
        Const enumTail As String = lastMember & "    End Enum" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim offset = prior.IndexOf(enumTail, StringComparison.Ordinal)
        Require(offset >= 0 AndAlso offset = prior.LastIndexOf(enumTail, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(offset + lastMember.Length, "        PairedTTest = 10" & vbLf))
        Require(Hash(successor) = PairedTTestSuccessorHash, "Exact paired t-test enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendVarianceSymmetryEnums(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = OutlierSuccessorHash,
                "Retain exact Univariate Outliers predecessor")
        Const lastMember As String = vbLf & "        UnivariateOutliers = 7" & vbLf
        Const enumTail As String = lastMember & "    End Enum" & vbLf
        Const additions As String = "        HomogeneityOfVariance = 8" & vbLf & "        Symmetry = 9" & vbLf
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim offset = prior.IndexOf(enumTail, StringComparison.Ordinal)
        Require(offset >= 0 AndAlso offset = prior.LastIndexOf(enumTail, StringComparison.Ordinal), "Exact spreadsheet analysis enum boundary")
        Dim successor = Encoding.UTF8.GetBytes(prior.Insert(offset + lastMember.Length, additions))
        Require(Hash(successor) = VarianceSymmetrySuccessorHash, "Exact homogeneity and symmetry enum-only successor")
        Return successor
    End Function

    Friend Shared Function AppendOutlierEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = "c2304887a8ba58a10acc2b6d22faf54dd570811ee6b43a604782ff252a7f7204",
                "Retain exact Normality predecessor")
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim successor = Encoding.UTF8.GetBytes(prior.Replace("NormalityTests = 6", "NormalityTests = 6" & vbLf & "        UnivariateOutliers = 7"))
        Require(Hash(successor) = OutlierSuccessorHash,
                "Exact Univariate Outliers enum-only successor")
        Return successor
    End Function
    Friend Shared Function AppendNormalityEnum(predecessor As Byte()) As Byte()
        Require(predecessor IsNot Nothing AndAlso Hash(predecessor) = MannWhitneySourceSuccessor.SuccessorHash, "Retain exact Mann-Whitney predecessor")
        Dim prior = Encoding.UTF8.GetString(predecessor)
        Dim nextVersion = Encoding.UTF8.GetBytes(prior.Replace("MannWhitney = 5", "MannWhitney = 5" & vbLf & "        NormalityTests = 6"))
        Require(Hash(nextVersion) = "c2304887a8ba58a10acc2b6d22faf54dd570811ee6b43a604782ff252a7f7204", "Exact Normality enum-only successor")
        Return nextVersion
    End Function

    Friend Shared Function ValidateRegistry(raw As Byte(), read As Func(Of String, Byte()), predecessor As Byte()) As Byte()
        Dim historical = GroupedAnalysisSourceLineage.ValidateRegistry(GroupedAnalysisSourceLineage.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot)
        Require(predecessor IsNot Nothing AndAlso predecessor.SequenceEqual(historical(GroupedAnalysisSourceLineage.ContractsPath)) AndAlso Hash(predecessor) = PredecessorHash, "Exact corrected predecessor source retained")
        Require(raw IsNot Nothing AndAlso read IsNot Nothing AndAlso Hash(raw) = ManifestHash, "Exact prospective source manifest")
        Dim root = JsonNode.Parse(Encoding.UTF8.GetString(raw)).AsObject()
        Require(root.Count = 5 AndAlso root("schema").GetValue(Of String)() = "beshstat.test.grouped-analysis-prospective-successor" AndAlso root("version").GetValue(Of Integer)() = 1 AndAlso root("classification").GetValue(Of String)() = "SOURCE_IDENTITY_ONLY_NOT_SCIENTIFIC_GOLDEN", "Prospective source manifest identity")
        Require(root("predecessor_manifest")("path").GetValue(Of String)() = GroupedAnalysisSourceLineage.ManifestRelativePath AndAlso root("predecessor_manifest")("sha256").GetValue(Of String)() = GroupedAnalysisSourceLineage.ManifestSha256, "Three-stage predecessor manifest retained")
        Dim rows = root("entries").AsArray()
        Require(rows.Count = 1, "Exactly one prospective source edge")
        Dim row = rows(0)
        Require(row("path").GetValue(Of String)() = GroupedAnalysisSourceLineage.ContractsPath AndAlso row("predecessor_stage").GetValue(Of String)() = "corrected-successor" AndAlso row("predecessor_sha256").GetValue(Of String)() = PredecessorHash AndAlso row("successor_stage").GetValue(Of String)() = "descriptive-enum-successor" AndAlso row("successor_sha256").GetValue(Of String)() = SuccessorHash AndAlso row("successor_snapshot").GetValue(Of String)() = SnapshotPath, "Finite named source edge")
        Dim successor = read(SnapshotPath)
        Require(successor IsNot Nothing AndAlso successor.Length = row("successor_bytes").GetValue(Of Integer)() AndAlso Hash(successor) = SuccessorHash, "Exact prospective source snapshot")
        Dim oldText = Encoding.UTF8.GetString(predecessor), newText = Encoding.UTF8.GetString(successor)
        Require(oldText.Replace("KruskalWallis = 2", "KruskalWallis = 2" & vbLf & "        DescriptiveStatistics = 3") = newText, "Only additive descriptive enum capability")
        Return successor
    End Function
    Private Shared Function Hash(raw As Byte()) As String
        Return Convert.ToHexString(Security.Cryptography.SHA256.HashData(raw)).ToLowerInvariant()
    End Function
    Private Shared Sub Require(condition As Boolean, message As String)
        If Not condition Then Throw New InvalidDataException(message)
    End Sub
End Class
