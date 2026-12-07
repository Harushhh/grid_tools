"""guard - the family for a cluster the registry's own taxonomy says is not decided as data (a category whose resolver is 'skip': the converter must change, or the answer is a rule nobody has
written).  It never asks a model and proposes nothing: it writes the escalation that tells a person which logic topics of the insurer's profile the change belongs to."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import core

NAME = "guard"


def triage(cluster, ctx):
    category = cluster["category"]
    evidence = {"category": category, "bucket": cluster["bucket"], "resolver": ctx.resolver_of(category),
                "why": "the registry's taxonomy does not let this category be decided as data"}
    return core.escalation(cluster, [f"resolver_skip:{category}"], NAME, "taxonomy", evidence, profile=core._profile_of(ctx, cluster))
