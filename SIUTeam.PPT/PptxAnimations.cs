using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Presentation;

namespace SIUTeam.PPT;

public enum PptxAnimationStartMode
{
    OnClick,
    WithPrevious,
    AfterPrevious
}

public enum PptxAnimationTriggerType
{
    Default,
    OnClick,
    OnClickShape,
    OnDoubleClickShape,
    OnMouseOverShape,
    OnMouseOutShape,
    OnNext,
    OnPrevious,
    WithPrevious,
    AfterPrevious
}

public enum PptxTextAnimationMode
{
    None,
    AllAtOnce,
    ByParagraph,
    ByWord,
    ByLetter
}

public enum PptxAnimationEffect
{
    Appear,
    Fade,
    FlyIn,
    FloatIn,
    Split,
    Wipe,
    Shape,
    Wheel,
    RandomBars,
    GrowAndTurn,
    Zoom,
    Swivel,
    Bounce,
    Pulse,
    ColorPulse,
    Teeter,
    Spin,
    GrowShrink,
    Desaturate,
    Darken,
    Lighten,
    Transparency,
    ObjectColor,
    ComplementaryColor,
    LineColor,
    FillColor,
    Disappear,
    FlyOut,
    FloatOut,
    ShrinkAndTurn,
    PathLine,
    PathArc,
    PathTurn,
    PathShape,
    PathLoop,
    CustomPath
}

public sealed class PptxAnimationOptions
{
    public PptxAnimationStartMode Start { get; set; } = PptxAnimationStartMode.OnClick;
    public PptxAnimationTriggerType TriggerType { get; set; } = PptxAnimationTriggerType.Default;
    public int DurationMs { get; set; } = 600;
    public int DelayMs { get; set; } = 0;
    public string? TriggerShapeName { get; set; }
    public PptxTextAnimationMode TextAnimation { get; set; } = PptxTextAnimationMode.None;
    public int TextParagraphDelayMs { get; set; } = 180;
    public bool TextReverseOrder { get; set; }
    public string? CustomPath { get; set; }

    public int RepeatCount { get; set; } = 1;
    public bool AutoReverse { get; set; }
    public bool RewindWhenDone { get; set; }

    public int SmoothStartPercent { get; set; }
    public int SmoothEndPercent { get; set; }
}

public sealed record PptxAnimationInfo(
    uint GroupId,
    uint TargetShapeId,
    PptxAnimationEffect Effect,
    PptxAnimationTriggerType TriggerType,
    int Order);

internal enum PptxAnimationCategory
{
    Entrance,
    Emphasis,
    Exit,
    MotionPath
}

internal sealed record PptxAnimationDescriptor(
    PptxAnimationCategory Category,
    string? Filter,
    string? MotionPath,
    TimeNodePresetClassValues PresetClass,
    int PresetId,
    int PresetSubtype = 0);

public sealed partial class PptxSlide
{
    public PptxSlide AddAnimation(string targetShapeName, PptxAnimationEffect effect, Action<PptxAnimationOptions>? configure = null)
    {
        var options = new PptxAnimationOptions();
        configure?.Invoke(options);
        _ = AddAnimationInternalCore(ResolveShapeId(targetShapeName), effect, options);
        return this;
    }

    public PptxSlide AddAnimation(uint targetShapeId, PptxAnimationEffect effect, Action<PptxAnimationOptions>? configure = null)
    {
        var options = new PptxAnimationOptions();
        configure?.Invoke(options);
        _ = AddAnimationInternalCore(targetShapeId, effect, options);
        return this;
    }

    public PptxSlide AddAnimationPreset(string presetName)
    {
        if (!TryMapPresetName(presetName, out var effect))
        {
            throw new NotSupportedException($"Animation preset '{presetName}' is not supported.");
        }

        var shapeId = GetLastDrawableShapeId();
        _ = AddAnimationInternalCore(shapeId, effect, new PptxAnimationOptions());
        return this;
    }

    public IReadOnlyList<PptxAnimationInfo> GetAnimations()
    {
        var entries = EnumerateAnimationEntries();
        return entries
            .Select((x, index) => new PptxAnimationInfo(
                x.GroupId,
                x.TargetShapeId,
                x.Effect,
                x.TriggerType,
                index))
            .ToList();
    }

    public bool RemoveAnimation(uint animationGroupId)
    {
        var sequenceNode = EnsureMainSequence();
        var childList = sequenceNode.CommonTimeNode?.ChildTimeNodeList;
        if (childList is null)
        {
            return false;
        }

        var entry = EnumerateAnimationEntries().FirstOrDefault(x => x.GroupId == animationGroupId);
        if (entry is null)
        {
            return false;
        }

        childList.RemoveChild(entry.Container);
        RemoveBuildByGroup(animationGroupId);
        Slide.Save();
        return true;
    }

    public bool ReorderAnimation(uint animationGroupId, int newIndex)
    {
        var sequenceNode = EnsureMainSequence();
        var childList = sequenceNode.CommonTimeNode?.ChildTimeNodeList;
        if (childList is null)
        {
            return false;
        }

        var entries = EnumerateAnimationEntries();
        var currentIndex = entries.FindIndex(x => x.GroupId == animationGroupId);
        if (currentIndex < 0)
        {
            return false;
        }

        var clampedIndex = Math.Max(0, Math.Min(newIndex, entries.Count - 1));
        if (clampedIndex == currentIndex)
        {
            return true;
        }

        var movedContainer = entries[currentIndex].Container;
        childList.RemoveChild(movedContainer);

        var movedEntry = entries[currentIndex];
        entries.RemoveAt(currentIndex);
        entries.Insert(clampedIndex, movedEntry);

        if (clampedIndex >= entries.Count - 1)
        {
            childList.Append(movedContainer);
        }
        else
        {
            var targetContainer = entries[clampedIndex + 1].Container;
            childList.InsertBefore(movedContainer, targetContainer);
        }

        Slide.Save();
        return true;
    }

    public bool UpdateAnimation(uint animationGroupId, Action<PptxAnimationOptions> configure)
    {
        var entries = EnumerateAnimationEntries();
        var index = entries.FindIndex(x => x.GroupId == animationGroupId);
        if (index < 0)
        {
            return false;
        }

        var existing = entries[index];
        var options = existing.Options;
        configure(options);

        _ = RemoveAnimation(animationGroupId);
        var newGroup = AddAnimationInternalCore(existing.TargetShapeId, existing.Effect, options);
        _ = ReorderAnimation(newGroup, index);
        return true;
    }

    private uint AddAnimationInternalCore(uint targetShapeId, PptxAnimationEffect effect, PptxAnimationOptions options)
    {
        if (options.DurationMs <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options.DurationMs), "DurationMs must be > 0.");
        }

        if (options.DelayMs < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options.DelayMs), "DelayMs must be >= 0.");
        }

        if (options.RepeatCount < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(options.RepeatCount), "RepeatCount must be >= 1.");
        }

        var descriptor = GetDescriptor(effect, options);
        var trigger = ResolveTriggerType(options);
        var sequenceNode = EnsureMainSequence();
        var parentTimeNode = sequenceNode.CommonTimeNode ?? throw new InvalidOperationException("Main animation sequence is not initialized.");
        parentTimeNode.ChildTimeNodeList ??= new ChildTimeNodeList();

        var nextTimeNodeId = NextTimeNodeId();
        var animationGroupId = nextTimeNodeId;
        var wrapperTimeNodeId = nextTimeNodeId + 1U;
        var behaviorTimeNodeId = nextTimeNodeId + 2U;
        var clickGateTimeNodeId = nextTimeNodeId + 3U;
        var clickContainerTimeNodeId = nextTimeNodeId + 4U;

        var startCondition = BuildStartCondition(options, trigger);
        var wrapperTimeNode = new CommonTimeNode(
            new StartConditionList(startCondition),
            new ChildTimeNodeList(
                CreateAnimationBehaviors(descriptor, targetShapeId, behaviorTimeNodeId, options).ToArray()))
        {
            Id = wrapperTimeNodeId,
            Fill = options.RewindWhenDone ? TimeNodeFillValues.Remove : TimeNodeFillValues.Hold,
            NodeType = MapNodeType(trigger),
            GroupId = animationGroupId,
            PresetClass = descriptor.PresetClass,
            PresetId = descriptor.PresetId,
            PresetSubtype = descriptor.PresetSubtype,
            AutoReverse = options.AutoReverse,
            Acceleration = ClampTimingPercent(options.SmoothStartPercent),
            Deceleration = ClampTimingPercent(options.SmoothEndPercent)
        };

        if (options.RepeatCount > 1)
        {
            wrapperTimeNode.RepeatCount = options.RepeatCount.ToString(CultureInfo.InvariantCulture);
        }

        if (options.TextAnimation is PptxTextAnimationMode.ByWord or PptxTextAnimationMode.ByLetter)
        {
            wrapperTimeNode.Iterate = new Iterate
            {
                Type = options.TextAnimation == PptxTextAnimationMode.ByWord ? IterateValues.Word : IterateValues.Letter,
                Backwards = options.TextReverseOrder,
                TimeAbsolute = new TimeAbsolute { Val = Math.Max(0, options.TextParagraphDelayMs).ToString(CultureInfo.InvariantCulture) }
            };
        }

        var wrapper = new ParallelTimeNode(wrapperTimeNode);

        if (RequiresInteractiveGate(trigger))
        {
            var clickGate = new ParallelTimeNode(
                new CommonTimeNode(
                    new StartConditionList(new Condition { Delay = "0" }),
                    new ChildTimeNodeList(wrapper))
                {
                    Id = clickGateTimeNodeId,
                    Fill = TimeNodeFillValues.Hold
                });

            var clickContainer = new ParallelTimeNode(
                new CommonTimeNode(
                    new StartConditionList(new Condition { Delay = "indefinite" }),
                    new ChildTimeNodeList(clickGate))
                {
                    Id = clickContainerTimeNodeId,
                    Fill = TimeNodeFillValues.Hold
                });

            parentTimeNode.ChildTimeNodeList.Append(clickContainer);
        }
        else
        {
            parentTimeNode.ChildTimeNodeList.Append(wrapper);
        }

        ApplyTextAnimationBuild(targetShapeId, animationGroupId, options);
        Slide.Save();
        return animationGroupId;
    }

    private List<AnimationEntry> EnumerateAnimationEntries()
    {
        var sequenceNode = EnsureMainSequence();
        var childList = sequenceNode.CommonTimeNode?.ChildTimeNodeList;
        var result = new List<AnimationEntry>();

        if (childList is null)
        {
            return result;
        }

        foreach (var child in childList.Elements<OpenXmlElement>())
        {
            var info = FindAnimationEntry(child);
            if (info is null)
            {
                continue;
            }

            result.Add(info);
        }

        return result;
    }

    private AnimationEntry? FindAnimationEntry(OpenXmlElement container)
    {
        var groupNode = container
            .Descendants<CommonTimeNode>()
            .FirstOrDefault(x => x.GroupId?.Value is not null && x.PresetId?.Value is not null);

        if (groupNode?.GroupId?.Value is null)
        {
            return null;
        }

        var targetShapeIdText = container
            .Descendants<ShapeTarget>()
            .Select(x => x.ShapeId?.Value)
            .FirstOrDefault(x => !string.IsNullOrWhiteSpace(x));

        if (!uint.TryParse(targetShapeIdText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var targetShapeId))
        {
            targetShapeId = 0;
        }

        if (!TryResolveEffect(groupNode, out var effect))
        {
            effect = PptxAnimationEffect.Fade;
        }

        var triggerType = ResolveTriggerTypeFromNode(groupNode);
        var options = ReadOptionsFromEntry(container, groupNode, triggerType);

        return new AnimationEntry(container, groupNode.GroupId!.Value, targetShapeId, effect, triggerType, options);
    }

    private static bool TryResolveEffect(CommonTimeNode groupNode, out PptxAnimationEffect effect)
    {
        foreach (var candidate in Enum.GetValues<PptxAnimationEffect>())
        {
            var descriptor = GetDescriptor(candidate, new PptxAnimationOptions());
            if (groupNode.PresetClass?.Value == descriptor.PresetClass &&
                groupNode.PresetId?.Value == descriptor.PresetId &&
                groupNode.PresetSubtype?.Value == descriptor.PresetSubtype)
            {
                effect = candidate;
                return true;
            }
        }

        effect = PptxAnimationEffect.Fade;
        return false;
    }

    private PptxAnimationOptions ReadOptionsFromEntry(OpenXmlElement container, CommonTimeNode groupNode, PptxAnimationTriggerType triggerType)
    {
        var behaviorNode = container.Descendants<CommonTimeNode>()
            .FirstOrDefault(x => x.Id?.Value != groupNode.Id?.Value && x.Duration?.Value is not null);

        var options = new PptxAnimationOptions
        {
            TriggerType = triggerType,
            Start = triggerType switch
            {
                PptxAnimationTriggerType.WithPrevious => PptxAnimationStartMode.WithPrevious,
                PptxAnimationTriggerType.AfterPrevious => PptxAnimationStartMode.AfterPrevious,
                _ => PptxAnimationStartMode.OnClick
            },
            DurationMs = ParseInt(behaviorNode?.Duration?.Value, 600),
            DelayMs = ParseInt(groupNode.StartConditionList?.Elements<Condition>().FirstOrDefault()?.Delay?.Value, 0),
            RepeatCount = ParseInt(groupNode.RepeatCount?.Value, 1),
            AutoReverse = groupNode.AutoReverse?.Value ?? false,
            RewindWhenDone = groupNode.Fill?.Value == TimeNodeFillValues.Remove,
            SmoothStartPercent = ParseInt(groupNode.Acceleration?.Value, 0),
            SmoothEndPercent = ParseInt(groupNode.Deceleration?.Value, 0)
        };

        var iterate = groupNode.Iterate;
        if (iterate is not null)
        {
            var iterateType = iterate.Type?.Value;
            if (iterateType == IterateValues.Word)
            {
                options.TextAnimation = PptxTextAnimationMode.ByWord;
            }
            else if (iterateType == IterateValues.Letter)
            {
                options.TextAnimation = PptxTextAnimationMode.ByLetter;
            }
            else
            {
                options.TextAnimation = PptxTextAnimationMode.None;
            }

            options.TextReverseOrder = iterate.Backwards?.Value ?? false;
            options.TextParagraphDelayMs = ParseInt(iterate.TimeAbsolute?.Val?.Value, options.TextParagraphDelayMs);
        }

        var conditionTargetShape = groupNode.StartConditionList?
            .Elements<Condition>()
            .Select(x => x.TargetElement?.GetFirstChild<ShapeTarget>()?.ShapeId?.Value)
            .FirstOrDefault(x => !string.IsNullOrWhiteSpace(x));

        options.TriggerShapeName = conditionTargetShape;

        if (Slide.Timing?.BuildList is not null && groupNode.GroupId?.Value is uint gid)
        {
            var build = Slide.Timing.BuildList.Elements<BuildParagraph>().FirstOrDefault(x => x.GroupId?.Value == gid);
            if (build is not null)
            {
                var buildValue = build.Build?.Value;
                if (buildValue == ParagraphBuildValues.AllAtOnce || buildValue == ParagraphBuildValues.Whole)
                {
                    options.TextAnimation = PptxTextAnimationMode.AllAtOnce;
                }
                else if (buildValue == ParagraphBuildValues.Paragraph)
                {
                    options.TextAnimation = PptxTextAnimationMode.ByParagraph;
                }

                options.TextReverseOrder = build.Reverse?.Value ?? options.TextReverseOrder;
                options.TextParagraphDelayMs = ParseInt(build.AutoAdvance?.Value, options.TextParagraphDelayMs);
            }
        }

        return options;
    }

    private static int ParseInt(string? value, int fallback)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return fallback;
        }

        if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed))
        {
            return parsed;
        }

        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedDouble))
        {
            return (int)Math.Round(parsedDouble, MidpointRounding.AwayFromZero);
        }

        return fallback;
    }

    private static int ParseInt(int? value, int fallback)
    {
        return value ?? fallback;
    }

    private void RemoveBuildByGroup(uint animationGroupId)
    {
        if (Slide.Timing?.BuildList is null)
        {
            return;
        }

        var matches = Slide.Timing.BuildList.Elements<BuildParagraph>().Where(x => x.GroupId?.Value == animationGroupId).ToList();
        foreach (var match in matches)
        {
            Slide.Timing.BuildList.RemoveChild(match);
        }

        if (!Slide.Timing.BuildList.Elements<OpenXmlElement>().Any())
        {
            Slide.Timing.BuildList = null;
        }
    }

    private static int ClampTimingPercent(int percent)
    {
        return Math.Max(0, Math.Min(100000, percent));
    }

    private static bool RequiresInteractiveGate(PptxAnimationTriggerType trigger)
    {
        return trigger is PptxAnimationTriggerType.OnClick
            or PptxAnimationTriggerType.OnClickShape
            or PptxAnimationTriggerType.OnDoubleClickShape
            or PptxAnimationTriggerType.OnMouseOverShape
            or PptxAnimationTriggerType.OnMouseOutShape;
    }

    private static PptxAnimationTriggerType ResolveTriggerType(PptxAnimationOptions options)
    {
        if (options.TriggerType != PptxAnimationTriggerType.Default)
        {
            return options.TriggerType;
        }

        return options.Start switch
        {
            PptxAnimationStartMode.WithPrevious => PptxAnimationTriggerType.WithPrevious,
            PptxAnimationStartMode.AfterPrevious => PptxAnimationTriggerType.AfterPrevious,
            _ => PptxAnimationTriggerType.OnClick
        };
    }

    private static PptxAnimationTriggerType ResolveTriggerTypeFromNode(CommonTimeNode groupNode)
    {
        var condition = groupNode.StartConditionList?.Elements<Condition>().FirstOrDefault();
        var evt = condition?.Event?.Value;

        if (evt == TriggerEventValues.OnPrevious)
        {
            return PptxAnimationTriggerType.OnPrevious;
        }

        if (evt == TriggerEventValues.OnNext)
        {
            return PptxAnimationTriggerType.OnNext;
        }

        if (evt == TriggerEventValues.OnDoubleClick)
        {
            return PptxAnimationTriggerType.OnDoubleClickShape;
        }

        if (evt == TriggerEventValues.OnMouseOver)
        {
            return PptxAnimationTriggerType.OnMouseOverShape;
        }

        if (evt == TriggerEventValues.OnMouseOut)
        {
            return PptxAnimationTriggerType.OnMouseOutShape;
        }

        if (evt == TriggerEventValues.OnClick)
        {
            return condition?.TargetElement?.GetFirstChild<ShapeTarget>() is null
                ? PptxAnimationTriggerType.OnClick
                : PptxAnimationTriggerType.OnClickShape;
        }

        var nodeType = groupNode.NodeType?.Value;
        if (nodeType == TimeNodeValues.WithEffect)
        {
            return PptxAnimationTriggerType.WithPrevious;
        }

        if (nodeType == TimeNodeValues.AfterEffect)
        {
            return PptxAnimationTriggerType.AfterPrevious;
        }

        return PptxAnimationTriggerType.OnClick;
    }

    private IEnumerable<OpenXmlElement> CreateAnimationBehaviors(
        PptxAnimationDescriptor descriptor,
        uint targetShapeId,
        uint behaviorTimeNodeId,
        PptxAnimationOptions options)
    {
        var behaviorCommon = new CommonBehavior(
            new CommonTimeNode(
                new StartConditionList(new Condition { Delay = "0" }))
            {
                Id = behaviorTimeNodeId,
                Duration = options.DurationMs.ToString(CultureInfo.InvariantCulture),
                Fill = TimeNodeFillValues.Hold,
                PresetClass = descriptor.PresetClass,
                PresetId = descriptor.PresetId,
                PresetSubtype = descriptor.PresetSubtype
            },
            new TargetElement(new ShapeTarget { ShapeId = targetShapeId.ToString(CultureInfo.InvariantCulture) }))
        {
            Additive = BehaviorAdditiveValues.Base
        };

        var childBehaviors = new List<OpenXmlElement>();

        if (descriptor.Category == PptxAnimationCategory.Entrance)
        {
            childBehaviors.Add(CreateEntranceVisibilityBehavior(targetShapeId, behaviorTimeNodeId + 1000U));
        }

        if (descriptor.Category == PptxAnimationCategory.MotionPath)
        {
            childBehaviors.Add(new AnimateMotion(behaviorCommon)
            {
                Origin = AnimateMotionBehaviorOriginValues.Parent,
                Path = descriptor.MotionPath,
                PathEditMode = AnimateMotionPathEditModeValues.Relative
            });

            return childBehaviors;
        }

        childBehaviors.Add(new AnimateEffect(behaviorCommon)
        {
            Transition = MapTransition(descriptor.Category),
            Filter = descriptor.Filter
        });

        return childBehaviors;
    }

    private static OpenXmlElement CreateEntranceVisibilityBehavior(uint targetShapeId, uint behaviorTimeNodeId)
    {
        return new SetBehavior(
            new CommonBehavior(
                new CommonTimeNode(
                    new StartConditionList(new Condition { Delay = "0" }))
                {
                    Id = behaviorTimeNodeId,
                    Duration = "1",
                    Fill = TimeNodeFillValues.Hold
                },
                new TargetElement(new ShapeTarget { ShapeId = targetShapeId.ToString(CultureInfo.InvariantCulture) }),
                new AttributeNameList(new AttributeName { Text = "style.visibility" })),
            new ToVariantValue(new StringVariantValue { Val = "visible" }));
    }

    private void ApplyTextAnimationBuild(uint targetShapeId, uint animationGroupId, PptxAnimationOptions options)
    {
        Slide.Timing ??= new Timing();

        if (Slide.Timing.BuildList is not null)
        {
            var existing = Slide.Timing.BuildList
                .Elements<BuildParagraph>()
                .FirstOrDefault(x => x.GroupId?.Value == animationGroupId || x.ShapeId?.Value == targetShapeId.ToString(CultureInfo.InvariantCulture));

            if (existing is not null)
            {
                Slide.Timing.BuildList.RemoveChild(existing);
            }
        }

        if (options.TextAnimation is PptxTextAnimationMode.None or PptxTextAnimationMode.ByWord or PptxTextAnimationMode.ByLetter)
        {
            if (Slide.Timing.BuildList is not null && !Slide.Timing.BuildList.Elements<OpenXmlElement>().Any())
            {
                Slide.Timing.BuildList = null;
            }

            return;
        }

        Slide.Timing.BuildList ??= new BuildList();

        var build = options.TextAnimation switch
        {
            PptxTextAnimationMode.AllAtOnce => ParagraphBuildValues.AllAtOnce,
            PptxTextAnimationMode.ByParagraph => ParagraphBuildValues.Paragraph,
            _ => ParagraphBuildValues.AllAtOnce
        };

        var paragraphBuild = new BuildParagraph
        {
            ShapeId = targetShapeId.ToString(CultureInfo.InvariantCulture),
            GroupId = animationGroupId,
            UiExpand = true,
            Build = build,
            Reverse = options.TextReverseOrder,
            AutoAdvance = options.TextParagraphDelayMs.ToString(CultureInfo.InvariantCulture)
        };

        Slide.Timing.BuildList.Append(paragraphBuild);
    }

    private SequenceTimeNode EnsureMainSequence()
    {
        Slide.Timing ??= new Timing();

        if (Slide.Timing.TimeNodeList?.ParallelTimeNode?.CommonTimeNode?.ChildTimeNodeList?.Elements<SequenceTimeNode>().FirstOrDefault() is SequenceTimeNode sequence)
        {
            return sequence;
        }

        var rootCtn = new CommonTimeNode(
            new ChildTimeNodeList(
                new SequenceTimeNode(
                    new CommonTimeNode(new ChildTimeNodeList())
                    {
                        Id = 2U,
                        Duration = "indefinite",
                        NodeType = TimeNodeValues.MainSequence
                    },
                    new PreviousConditionList(
                        new Condition
                        {
                            Event = TriggerEventValues.OnPrevious,
                            Delay = "0",
                            TargetElement = new TargetElement(new SlideTarget())
                        }),
                    new NextConditionList(
                        new Condition
                        {
                            Event = TriggerEventValues.OnNext,
                            Delay = "0",
                            TargetElement = new TargetElement(new SlideTarget())
                        }))
                {
                    Concurrent = true,
                    PreviousAction = PreviousActionValues.SkipTimed,
                    NextAction = NextActionValues.Seek
                }))
        {
            Id = 1U,
            Duration = "indefinite",
            Restart = TimeNodeRestartValues.Never,
            NodeType = TimeNodeValues.TmingRoot
        };

        Slide.Timing.TimeNodeList = new TimeNodeList(new ParallelTimeNode(rootCtn));

        return Slide.Timing.TimeNodeList.ParallelTimeNode?.CommonTimeNode?.ChildTimeNodeList?.Elements<SequenceTimeNode>().First()
            ?? throw new InvalidOperationException("Failed to initialize timing sequence.");
    }

    private Condition BuildStartCondition(PptxAnimationOptions options, PptxAnimationTriggerType trigger)
    {
        var condition = new Condition
        {
            Delay = options.DelayMs.ToString(CultureInfo.InvariantCulture)
        };

        switch (trigger)
        {
            case PptxAnimationTriggerType.OnClick:
                condition.Event = TriggerEventValues.OnClick;
                break;
            case PptxAnimationTriggerType.OnClickShape:
                condition.Event = TriggerEventValues.OnClick;
                condition.TargetElement = new TargetElement(new ShapeTarget { ShapeId = ResolveTriggerShapeId(options) });
                break;
            case PptxAnimationTriggerType.OnDoubleClickShape:
                condition.Event = TriggerEventValues.OnDoubleClick;
                condition.TargetElement = new TargetElement(new ShapeTarget { ShapeId = ResolveTriggerShapeId(options) });
                break;
            case PptxAnimationTriggerType.OnMouseOverShape:
                condition.Event = TriggerEventValues.OnMouseOver;
                condition.TargetElement = new TargetElement(new ShapeTarget { ShapeId = ResolveTriggerShapeId(options) });
                break;
            case PptxAnimationTriggerType.OnMouseOutShape:
                condition.Event = TriggerEventValues.OnMouseOut;
                condition.TargetElement = new TargetElement(new ShapeTarget { ShapeId = ResolveTriggerShapeId(options) });
                break;
            case PptxAnimationTriggerType.OnNext:
                condition.Event = TriggerEventValues.OnNext;
                condition.TargetElement = new TargetElement(new SlideTarget());
                break;
            case PptxAnimationTriggerType.OnPrevious:
                condition.Event = TriggerEventValues.OnPrevious;
                condition.TargetElement = new TargetElement(new SlideTarget());
                break;
        }

        return condition;
    }

    private string ResolveTriggerShapeId(PptxAnimationOptions options)
    {
        if (string.IsNullOrWhiteSpace(options.TriggerShapeName))
        {
            throw new InvalidOperationException("TriggerShapeName is required for the selected trigger type.");
        }

        return ResolveShapeId(options.TriggerShapeName).ToString(CultureInfo.InvariantCulture);
    }

    private uint ResolveShapeId(string targetShapeName)
    {
        if (uint.TryParse(targetShapeName, out var directId))
        {
            return directId;
        }

        var match = Slide.Descendants<NonVisualDrawingProperties>()
            .FirstOrDefault(x => string.Equals(x.Name?.Value, targetShapeName, StringComparison.OrdinalIgnoreCase));

        if (match?.Id?.Value is uint id)
        {
            return id;
        }

        throw new InvalidOperationException($"Shape '{targetShapeName}' was not found on this slide.");
    }

    private uint GetLastDrawableShapeId()
    {
        var ids = Slide.Descendants<NonVisualDrawingProperties>()
            .Select(x => x.Id?.Value ?? 0U)
            .Where(x => x > 1U)
            .ToList();

        if (ids.Count == 0)
        {
            throw new InvalidOperationException("No drawable shapes found to animate.");
        }

        return ids.Max();
    }

    private uint NextTimeNodeId()
    {
        var max = Slide.Timing?
            .Descendants<CommonTimeNode>()
            .Select(x => x.Id?.Value ?? 0U)
            .DefaultIfEmpty(0U)
            .Max() ?? 0U;

        return max + 1U;
    }

    private static AnimateEffectTransitionValues MapTransition(PptxAnimationCategory category)
    {
        return category switch
        {
            PptxAnimationCategory.Entrance => AnimateEffectTransitionValues.In,
            PptxAnimationCategory.Exit => AnimateEffectTransitionValues.Out,
            _ => AnimateEffectTransitionValues.None
        };
    }

    private static TimeNodeValues MapNodeType(PptxAnimationTriggerType trigger)
    {
        return trigger switch
        {
            PptxAnimationTriggerType.WithPrevious => TimeNodeValues.WithEffect,
            PptxAnimationTriggerType.AfterPrevious => TimeNodeValues.AfterEffect,
            _ => TimeNodeValues.ClickEffect
        };
    }

    private static bool TryMapPresetName(string presetName, out PptxAnimationEffect effect)
    {
        return Enum.TryParse<PptxAnimationEffect>(presetName.Replace(" ", string.Empty), true, out effect);
    }

    private static PptxAnimationDescriptor GetDescriptor(PptxAnimationEffect effect, PptxAnimationOptions options)
    {
        var map = effect switch
        {
            PptxAnimationEffect.Appear => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "appear", null, TimeNodePresetClassValues.Entrance, 1),
            PptxAnimationEffect.Fade => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "fade", null, TimeNodePresetClassValues.Entrance, 10),
            PptxAnimationEffect.FlyIn => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "fly", null, TimeNodePresetClassValues.Entrance, 2),
            PptxAnimationEffect.FloatIn => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "float", null, TimeNodePresetClassValues.Entrance, 30),
            PptxAnimationEffect.Split => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "split", null, TimeNodePresetClassValues.Entrance, 15),
            PptxAnimationEffect.Wipe => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "wipe", null, TimeNodePresetClassValues.Entrance, 17),
            PptxAnimationEffect.Shape => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "diamond", null, TimeNodePresetClassValues.Entrance, 6),
            PptxAnimationEffect.Wheel => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "wheel", null, TimeNodePresetClassValues.Entrance, 18),
            PptxAnimationEffect.RandomBars => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "randombars", null, TimeNodePresetClassValues.Entrance, 3),
            PptxAnimationEffect.GrowAndTurn => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "zoom", null, TimeNodePresetClassValues.Entrance, 31),
            PptxAnimationEffect.Zoom => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "zoom", null, TimeNodePresetClassValues.Entrance, 23),
            PptxAnimationEffect.Swivel => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "swivel", null, TimeNodePresetClassValues.Entrance, 45),
            PptxAnimationEffect.Bounce => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "bounce", null, TimeNodePresetClassValues.Entrance, 46),
            PptxAnimationEffect.Pulse => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "pulse", null, TimeNodePresetClassValues.Emphasis, 26),
            PptxAnimationEffect.ColorPulse => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "colorpulse", null, TimeNodePresetClassValues.Emphasis, 27),
            PptxAnimationEffect.Teeter => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "teeter", null, TimeNodePresetClassValues.Emphasis, 34),
            PptxAnimationEffect.Spin => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "spin", null, TimeNodePresetClassValues.Emphasis, 8),
            PptxAnimationEffect.GrowShrink => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "grow", null, TimeNodePresetClassValues.Emphasis, 6),
            PptxAnimationEffect.Desaturate => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "desaturate", null, TimeNodePresetClassValues.Emphasis, 32),
            PptxAnimationEffect.Darken => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "darken", null, TimeNodePresetClassValues.Emphasis, 33),
            PptxAnimationEffect.Lighten => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "lighten", null, TimeNodePresetClassValues.Emphasis, 34),
            PptxAnimationEffect.Transparency => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "transparency", null, TimeNodePresetClassValues.Emphasis, 35),
            PptxAnimationEffect.ObjectColor => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "brushColor", null, TimeNodePresetClassValues.Emphasis, 36),
            PptxAnimationEffect.ComplementaryColor => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "complementaryColor", null, TimeNodePresetClassValues.Emphasis, 37),
            PptxAnimationEffect.LineColor => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "lineColor", null, TimeNodePresetClassValues.Emphasis, 38),
            PptxAnimationEffect.FillColor => new PptxAnimationDescriptor(PptxAnimationCategory.Emphasis, "fillColor", null, TimeNodePresetClassValues.Emphasis, 39),
            PptxAnimationEffect.Disappear => new PptxAnimationDescriptor(PptxAnimationCategory.Exit, "disappear", null, TimeNodePresetClassValues.Exit, 1),
            PptxAnimationEffect.FlyOut => new PptxAnimationDescriptor(PptxAnimationCategory.Exit, "fly", null, TimeNodePresetClassValues.Exit, 2),
            PptxAnimationEffect.FloatOut => new PptxAnimationDescriptor(PptxAnimationCategory.Exit, "float", null, TimeNodePresetClassValues.Exit, 30),
            PptxAnimationEffect.ShrinkAndTurn => new PptxAnimationDescriptor(PptxAnimationCategory.Exit, "zoom", null, TimeNodePresetClassValues.Exit, 31),
            PptxAnimationEffect.PathLine => new PptxAnimationDescriptor(PptxAnimationCategory.MotionPath, null, "M 0 0 L 0.25 0 E", TimeNodePresetClassValues.Path, 1),
            PptxAnimationEffect.PathArc => new PptxAnimationDescriptor(PptxAnimationCategory.MotionPath, null, "M 0 0 C 0.1 0.2 0.2 0.2 0.3 0 E", TimeNodePresetClassValues.Path, 2),
            PptxAnimationEffect.PathTurn => new PptxAnimationDescriptor(PptxAnimationCategory.MotionPath, null, "M 0 0 L 0.15 0 L 0.15 0.2 E", TimeNodePresetClassValues.Path, 3),
            PptxAnimationEffect.PathShape => new PptxAnimationDescriptor(PptxAnimationCategory.MotionPath, null, "M 0 0 L 0.2 0 L 0.2 0.2 L 0 0.2 Z E", TimeNodePresetClassValues.Path, 4),
            PptxAnimationEffect.PathLoop => new PptxAnimationDescriptor(PptxAnimationCategory.MotionPath, null, "M 0 0 C 0.2 -0.2 0.4 0.2 0.2 0.3 C 0 0.2 0.2 -0.2 0 0 E", TimeNodePresetClassValues.Path, 5),
            PptxAnimationEffect.CustomPath => new PptxAnimationDescriptor(PptxAnimationCategory.MotionPath, null, options.CustomPath ?? "M 0 0 L 0.2 0.2 E", TimeNodePresetClassValues.Path, 6),
            _ => new PptxAnimationDescriptor(PptxAnimationCategory.Entrance, "fade", null, TimeNodePresetClassValues.Entrance, 10)
        };

        return map;
    }

    private sealed record AnimationEntry(
        OpenXmlElement Container,
        uint GroupId,
        uint TargetShapeId,
        PptxAnimationEffect Effect,
        PptxAnimationTriggerType TriggerType,
        PptxAnimationOptions Options);
}
