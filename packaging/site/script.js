(function (data) {
  document.documentElement.classList.add('js')

  // The big button follows the visitor's system.
  const ua = navigator.userAgent
  const phone = /Android|iPhone|iPad|Mobile/.test(ua) || (/Mac/.test(ua) && navigator.maxTouchPoints > 1)
  const system = phone ? 'any' : /Mac/.test(ua) ? 'mac' : /Linux|X11/.test(ua) ? 'linux' : 'windows'
  const get = document.getElementById('get')
  ;[get.textContent, get.href] = data.downloads[system] || data.downloads.any

  // A tool of the knife is a second handle for its switch, and the handle is a second Apply button.
  for (const tool of document.querySelectorAll('.tool[data-for]')) {
    tool.addEventListener('click', () => {
      if (!document.getElementById('d-apply').checked) document.getElementById(tool.dataset.for).click()
    })
  }

  document.querySelector('.handle').addEventListener('click', () => document.getElementById('d-apply').click())

  // Task search: every typed word must be in the name, the page or the app's search terms.
  const input = document.getElementById('q')
  if (!input) return
  const list = document.getElementById('hits')
  const tasks = data.tasks.map(([name, page, words]) => ({ name, page, title: name.toLowerCase(), all: `${name} ${page} ${words}`.toLowerCase() }))
  const search = () => {
    const words = input.value.toLowerCase().split(/\s+/).filter(Boolean)
    const inTitle = (task) => words.every((word) => task.title.includes(word))
    const hits = tasks.filter((task) => words.every((word) => task.all.includes(word)))
    const best = [...hits.filter(inTitle), ...hits.filter((task) => !inTitle(task))].slice(0, 5)
    list.replaceChildren(...best.map((task) => {
      const row = document.createElement('li')
      row.append(Object.assign(document.createElement('span'), { textContent: task.name }))
      row.append(Object.assign(document.createElement('small'), { textContent: task.page }))
      return row
    }))
    if (!best.length) list.append(Object.assign(document.createElement('li'), { className: 'none', textContent: list.dataset.empty }))
  }
  input.disabled = false
  input.addEventListener('input', search)
  document.addEventListener('keydown', (event) => {
    // The letter decides; the key's place only when the layout has no Latin letters (Russian).
    const isK = /^[a-z]$/i.test(event.key) ? event.key.toLowerCase() === 'k' : event.code === 'KeyK'
    if (isK && (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey) {
      event.preventDefault()
      input.focus()
    }
  })
  for (const idea of document.querySelectorAll('.ideas button')) {
    idea.addEventListener('click', () => {
      input.value = idea.textContent
      search()
    })
  }
})(DATA)
