(() => {
  const form = document.querySelector('.site-search');
  const input = document.querySelector('#site-search');
  const results = document.querySelector('#search-results');

  if (!(form instanceof HTMLFormElement) || !(input instanceof HTMLInputElement) || !(results instanceof HTMLElement)) {
    return;
  }

  const entries = [
    { theorist: 'Rudolf Dreikurs', theory: 'Social Discipline Model', caseStudy: 'The student who opts out', personHref: 'theorists.html#dreikurs', theoryHref: 'theories.html#dreikurs-theory', caseHref: 'case-studies.html#dreikurs-case', terms: 'belonging mistaken goals attention power revenge inadequacy contribution' },
    { theorist: 'Haim Ginott', theory: 'Congruent Communication', caseStudy: 'The side conversation', personHref: 'theorists.html#ginott', theoryHref: 'theories.html#ginott-theory', caseHref: 'case-studies.html#ginott-case', terms: 'respect dignity communication feelings boundaries interruption' },
    { theorist: 'William Glasser', theory: 'Choice Theory', caseStudy: 'The assignment that feels out of reach', personHref: 'theorists.html#glasser', theoryHref: 'theories.html#glasser-theory', caseHref: 'case-studies.html#glasser-case', terms: 'choice needs belonging freedom power fun engagement' },
    { theorist: 'Thomas Gordon', theory: 'Teacher Effectiveness Training', caseStudy: 'The disagreement over a shared project', personHref: 'theorists.html#gordon', theoryHref: 'theories.html#gordon-theory', caseHref: 'case-studies.html#gordon-case', terms: 'active listening I-messages no-lose conflict solving' },
    { theorist: 'Fred Jones', theory: 'Positive Classroom Management', caseStudy: 'The noisy start to independent work', personHref: 'theorists.html#jones', theoryHref: 'theories.html#jones-theory', caseHref: 'case-studies.html#jones-case', terms: 'routines organization encouragement preferred activity time materials' },
    { theorist: 'Alfie Kohn', theory: 'Intrinsic Motivation', caseStudy: 'The class that works only for points', personHref: 'theorists.html#kohn', theoryHref: 'theories.html#kohn-theory', caseHref: 'case-studies.html#kohn-case', terms: 'curiosity cooperation rewards punishment points reading' },
    { theorist: 'Jacob Kounin', theory: 'Instructional Management', caseStudy: 'The transition that drifts', personHref: 'theorists.html#kounin', theoryHref: 'theories.html#kounin-theory', caseHref: 'case-studies.html#kounin-case', terms: 'withitness overlapping momentum smoothness group focus prevention transition' },
    { theorist: 'B. F. Skinner', theory: 'Operant Conditioning', caseStudy: 'The materials never arrive', personHref: 'theorists.html#skinner', theoryHref: 'theories.html#skinner-theory', caseHref: 'case-studies.html#skinner-case', terms: 'reinforcement consequences behavior feedback routine' }
  ];

  const closeResults = () => {
    results.hidden = true;
    input.setAttribute('aria-expanded', 'false');
  };

  const showResults = (query) => {
    const normalized = query.trim().toLocaleLowerCase();
    results.replaceChildren();

    if (!normalized) {
      closeResults();
      return;
    }

    const matches = entries.filter((entry) =>
      `${entry.theorist} ${entry.theory} ${entry.caseStudy} ${entry.terms}`.toLocaleLowerCase().includes(normalized)
    ).slice(0, 8);

    if (matches.length === 0) {
      const empty = document.createElement('p');
      empty.className = 'search-empty';
      empty.textContent = 'No matches. Try a theorist, theory, or classroom topic.';
      results.append(empty);
    } else {
      matches.forEach((entry) => {
        const card = document.createElement('article');
        card.className = 'search-result-card';
        card.tabIndex = 0;
        card.setAttribute('role', 'group');
        card.setAttribute('aria-label', `${entry.theorist}, ${entry.theory}, and ${entry.caseStudy}. Select the background to open the theory.`);
        card.dataset.theoryHref = entry.theoryHref;

        const personHeading = document.createElement('h3');
        const personLink = document.createElement('a');
        personLink.className = 'search-person-link';
        personLink.href = entry.personHref;
        personLink.textContent = entry.theorist;
        personHeading.append(personLink);

        const theoryLink = document.createElement('a');
        theoryLink.className = 'search-theory-link';
        theoryLink.href = entry.theoryHref;
        theoryLink.textContent = entry.theory;

        const caseLink = document.createElement('a');
        caseLink.className = 'search-case-link';
        caseLink.href = entry.caseHref;
        caseLink.textContent = entry.caseStudy;

        card.append(personHeading, theoryLink, caseLink);
        results.append(card);
      });
    }

    results.hidden = false;
    input.setAttribute('aria-expanded', 'true');
  };

  form.addEventListener('submit', (event) => {
    event.preventDefault();
    showResults(input.value);
  });

  input.addEventListener('input', () => showResults(input.value));
  input.addEventListener('keydown', (event) => {
    if (event.key === 'Escape') {
      closeResults();
      input.blur();
    }
  });

  results.addEventListener('click', (event) => {
    const target = event.target;
    if (!(target instanceof Element) || target.closest('a')) {
      return;
    }

    const card = target.closest('.search-result-card');
    if (card instanceof HTMLElement && card.dataset.theoryHref) {
      window.location.href = card.dataset.theoryHref;
    }
  });

  results.addEventListener('keydown', (event) => {
    const card = event.target;
    if (card instanceof HTMLElement && card.classList.contains('search-result-card') && (event.key === 'Enter' || event.key === ' ')) {
      event.preventDefault();
      window.location.href = card.dataset.theoryHref;
    }
  });

  document.addEventListener('pointerdown', (event) => {
    if (!form.contains(event.target)) {
      closeResults();
    }
  });

  const initialQuery = new URLSearchParams(window.location.search).get('q');
  if (initialQuery) {
    input.value = initialQuery;
    showResults(initialQuery);
  }
})();
