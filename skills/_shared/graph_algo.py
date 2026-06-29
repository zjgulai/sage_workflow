"""
图谱与基础算法 (Graph Algorithms)

提供所有 Skill 共享的确定性算法:
- Levenshtein 编辑距离 (用于锚点模糊匹配)
- Union-Find 并查集 (用于语义分桶)
- Jaccard 相似度 (用于集合重叠度计算)
- 余弦相似度 (用于向量相似度)
- Top-K 选择 (带阈值过滤)

复杂度: O(n*m) Levenshtein / O(α(n)) Union-Find / O(n) Jaccard / O(n) Cosine

使用:
    from skills._shared.graph_algo import levenshtein_distance, UnionFind, jaccard_similarity
"""

from typing import TypeVar, Generic

T = TypeVar('T')


# ═══════════════════════════════════════════════════════
# Levenshtein Distance (编辑距离)
# ═══════════════════════════════════════════════════════

def levenshtein_distance(s1: str, s2: str) -> int:
    """
    Wagner-Fischer 算法计算编辑距离。
    时间复杂度 O(len(s1)*len(s2)), 空间优化为 O(min(m,n))。

    Args:
        s1: 第一个字符串
        s2: 第二个字符串

    Returns:
        int: 编辑距离 (插入/删除/替换的最小操作数)

    Examples:
        >>> levenshtein_distance("kitten", "sitting")
        3
        >>> levenshtein_distance("你好世界", "你好")
        2
    """
    if len(s1) < len(s2):
        s1, s2 = s2, s1
    m, n = len(s1), len(s2)

    # 单行 DP 数组, 空间 O(n)
    prev = list(range(n + 1))
    curr = [0] * (n + 1)

    for i in range(1, m + 1):
        curr[0] = i
        for j in range(1, n + 1):
            cost = 0 if s1[i - 1] == s2[j - 1] else 1
            curr[j] = min(
                prev[j] + 1,         # 删除
                curr[j - 1] + 1,     # 插入
                prev[j - 1] + cost   # 替换
            )
        prev, curr = curr, prev

    return prev[n]


def levenshtein_ratio(s1: str, s2: str) -> float:
    """
    归一化的编辑距离相似度 (0.0 = 完全不同, 1.0 = 完全相同)。

    Args:
        s1: 第一个字符串
        s2: 第二个字符串

    Returns:
        float: 相似度比值

    Examples:
        >>> levenshtein_ratio("hello", "hallo")
        0.8
    """
    max_len = max(len(s1), len(s2))
    if max_len == 0:
        return 1.0
    return 1.0 - levenshtein_distance(s1, s2) / max_len


def fuzzy_find(content: str, anchor: str, threshold: float = 0.33) -> int:
    """
    在原文中模糊匹配锚点位置。
    使用滑动窗口 + Levenshtein 距离, 对 OCR 错误容错。

    算法:
    1. 取 anchor 长度 ±20% 的滑动窗口
    2. 计算每个窗口与 anchor 的编辑距离比
    3. 返回第一个满足阈值的窗口起始位置

    Args:
        content: 原始文本
        anchor: 锚点文本 (可能含 OCR 错误)
        threshold: 最大可接受的编辑距离比 (默认 0.33, 即允许 33% 差异)

    Returns:
        int: 匹配到的起始位置, 未匹配返回 -1

    Examples:
        >>> fuzzy_find("Hello World, this is a test.", "Helo World", 0.3)
        0
    """
    anchor_len = len(anchor)
    min_window = max(1, int(anchor_len * 0.8))
    max_window = min(len(content), int(anchor_len * 1.2) + 1)

    for start in range(len(content) - min_window + 1):
        for window_size in range(min_window, min(max_window, len(content) - start + 1)):
            window = content[start:start + window_size]
            ratio = levenshtein_ratio(window, anchor)
            if ratio >= (1.0 - threshold):
                return start

    return -1


# ═══════════════════════════════════════════════════════
# Union-Find (并查集 / Disjoint Set Union)
# ═══════════════════════════════════════════════════════

class UnionFind:
    """
    带路径压缩 + 按秩合并的并查集。
    用于语义分桶: 将有标签重叠的 SKU 分入同一桶。

    时间复杂度: 单次操作 O(α(n)) ≈ O(1)
    空间复杂度: O(n)

    Examples:
        >>> uf = UnionFind(5)
        >>> uf.union(0, 1)
        >>> uf.union(1, 2)
        >>> uf.find(0) == uf.find(2)
        True
        >>> uf.get_buckets()
        {0: [0, 1, 2], 3: [3], 4: [4]}
    """

    def __init__(self, n: int):
        """
        Args:
            n: 元素数量
        """
        self._parent = list(range(n))
        self._rank = [0] * n
        self._size = [1] * n

    def find(self, x: int) -> int:
        """查找 x 所属集合的根, 带路径压缩。"""
        if self._parent[x] != x:
            self._parent[x] = self.find(self._parent[x])
        return self._parent[x]

    def union(self, x: int, y: int) -> bool:
        """
        合并 x 和 y 所在的集合。
        返回 True 表示合并成功, False 表示已在同一集合。
        """
        rx, ry = self.find(x), self.find(y)
        if rx == ry:
            return False

        # 按秩合并
        if self._rank[rx] < self._rank[ry]:
            rx, ry = ry, rx
        self._parent[ry] = rx
        self._size[rx] += self._size[ry]
        if self._rank[rx] == self._rank[ry]:
            self._rank[rx] += 1
        return True

    def get_size(self, x: int) -> int:
        """获取 x 所在集合的大小。"""
        return self._size[self.find(x)]

    def get_buckets(self) -> dict[int, list[int]]:
        """
        获取所有桶 (集合) 的映射。

        Returns:
            dict: {根节点ID: [成员ID列表]}
        """
        buckets: dict[int, list[int]] = {}
        for i in range(len(self._parent)):
            root = self.find(i)
            buckets.setdefault(root, []).append(i)
        return buckets

    def get_bucket_sizes(self) -> dict[int, int]:
        """获取每个桶的大小。"""
        return {root: self._size[root] for root in self.get_buckets()}


# ═══════════════════════════════════════════════════════
# Jaccard Similarity (杰卡德相似度)
# ═══════════════════════════════════════════════════════

def jaccard_similarity(set1: set, set2: set) -> float:
    """
    计算两个集合的 Jaccard 相似度: |A ∩ B| / |A ∪ B|。

    Args:
        set1: 第一个集合
        set2: 第二个集合

    Returns:
        float: 相似度 (0.0~1.0), 空集交返回 0.0

    Examples:
        >>> jaccard_similarity({'a','b','c'}, {'b','c','d'})
        0.5
    """
    if not set1 and not set2:
        return 1.0
    if not set1 or not set2:
        return 0.0
    intersection = len(set1 & set2)
    union = len(set1 | set2)
    return intersection / union if union > 0 else 0.0


def jaccard_overlap(set1: set, set2: set) -> float:
    """
    计算两个集合的标签重叠度: |A ∩ B| / min(|A|, |B|)。
    比 Jaccard 更适合大小悬殊的集合比较。

    Args:
        set1: 第一个集合
        set2: 第二个集合

    Returns:
        float: 重叠度 (0.0~1.0)

    Examples:
        >>> jaccard_overlap({'a','b'}, {'a','b','c','d'})
        1.0  # 小集合完全被包含
    """
    if not set1 or not set2:
        return 0.0
    intersection = len(set1 & set2)
    return intersection / min(len(set1), len(set2))


# ═══════════════════════════════════════════════════════
# Cosine Similarity (余弦相似度)
# ═══════════════════════════════════════════════════════

def cosine_similarity(vec1: list[float], vec2: list[float]) -> float:
    """
    计算两个向量的余弦相似度。

    Args:
        vec1: 第一个向量
        vec2: 第二个向量

    Returns:
        float: 相似度 (-1.0~1.0), 零向量返回 0.0

    Raises:
        ValueError: 向量长度不一致

    Examples:
        >>> cosine_similarity([1, 0], [0, 1])
        0.0
        >>> cosine_similarity([1, 2, 3], [1, 2, 3])
        1.0
    """
    if len(vec1) != len(vec2):
        raise ValueError(f"向量长度不一致: {len(vec1)} vs {len(vec2)}")

    dot = sum(a * b for a, b in zip(vec1, vec2))
    norm1 = sum(a * a for a in vec1) ** 0.5
    norm2 = sum(b * b for b in vec2) ** 0.5

    if norm1 == 0 or norm2 == 0:
        return 0.0
    return dot / (norm1 * norm2)


# ═══════════════════════════════════════════════════════
# Top-K 选择
# ═══════════════════════════════════════════════════════

def top_k(
    items: list[dict],
    score_key: str,
    k: int = 10,
    threshold: float = 0.0,
    reverse: bool = True
) -> list[dict]:
    """
    从列表中按指定字段选出 top-K 项。

    Args:
        items: 输入列表, 每项为包含 score_key 的字典
        score_key: 用于排序的字段名
        k: 返回数量
        threshold: 最低分数阈值
        reverse: True=降序 (取最高), False=升序 (取最低)

    Returns:
        list[dict]: 排序后的 top-K 项
    """
    scored = [item for item in items if item.get(score_key, 0) >= threshold]
    scored.sort(key=lambda x: x.get(score_key, 0), reverse=reverse)
    return scored[:k]
